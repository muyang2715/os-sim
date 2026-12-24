from __future__ import annotations

import base64
import importlib.util
import json
import mimetypes
import os
import socket
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, RedirectResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from kernel.disk import VirtualDisk
from webos.auth import (
    COOKIE_NAME,
    INTERNAL_TOKEN,
    SESSION_TTL,
    change_password,
    create_session_token,
    load_auth_store,
    verify_credentials,
    verify_session_token,
)

WEBOS_ROOT = Path(__file__).resolve().parent
PLUGINS_DIR = WEBOS_ROOT / "plugins"
STATIC_DIR = WEBOS_ROOT / "static"
LOCAL_DRIVE_DIR = WEBOS_ROOT / "data" / "drive"


class UploadBody(BaseModel):
    name: str
    data_b64: str


class WolRequest(BaseModel):
    mac: str
    broadcast: str = "255.255.255.255"


class LoginRequest(BaseModel):
    username: str
    password: str


class ChangePasswordRequest(BaseModel):
    old_password: str
    new_password: str


def send_magic_packet(mac: str, broadcast: str = "255.255.255.255", port: int = 9) -> None:
    clean = mac.replace(":", "").replace("-", "").replace(".", "").strip()
    if len(clean) != 12:
        raise ValueError(f"Invalid MAC address: {mac}")
    payload = b"\xff" * 6 + bytes.fromhex(clean) * 16
    with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sock:
        sock.setsockopt(socket.SOL_SOCKET, socket.SO_BROADCAST, 1)
        sock.sendto(payload, (broadcast, port))


def discover_plugins() -> List[Dict[str, Any]]:
    PLUGINS_DIR.mkdir(parents=True, exist_ok=True)
    items: List[Dict[str, Any]] = []
    for pdir in sorted(PLUGINS_DIR.iterdir()):
        if not pdir.is_dir():
            continue
        manifest_file = pdir / "manifest.json"
        if not manifest_file.is_file():
            continue
        try:
            meta = json.loads(manifest_file.read_text(encoding="utf-8"))
            pid = str(meta.get("id", pdir.name))
            items.append(
                {
                    "id": pid,
                    "name": str(meta.get("name", pid)),
                    "icon": str(meta.get("icon", "🧩")),
                    "description": str(meta.get("description", "")),
                    "entry": f"/plugins/{pdir.name}/{meta.get('entry', 'index.html')}",
                    "width": int(meta.get("width", 760)),
                    "height": int(meta.get("height", 520)),
                    "folder": str(meta.get("folder", "")),
                    "folder_name": str(meta.get("folder_name", "")),
                }
            )
        except Exception:
            continue
    return items


def create_webos_app(
    swap_host: Optional[str] = None,
    swap_port: int = 9002,
    router_host: Optional[str] = None,
    router_port: int = 9000,
) -> FastAPI:
    app = FastAPI(title="MyOS Personal WebOS", version="1.0.0")
    load_auth_store()

    PUBLIC_PATHS = {
        "/login",
        "/api/auth/login",
        "/api/auth/logout",
        "/api/auth/status",
        "/api/wallpaper",
        "/api/avatar",
        "/api/plugins/esp32_hub/ingest",
        "/api/plugins/esp32_hub/poll",
    }

    @app.middleware("http")
    async def auth_guard(request: Request, call_next):
        path = request.url.path
        if request.method == "OPTIONS" or path in PUBLIC_PATHS:
            return await call_next(request)
        if request.headers.get("X-Muyok-Internal") == INTERNAL_TOKEN:
            return await call_next(request)
        token = request.cookies.get(COOKIE_NAME)
        if verify_session_token(token):
            return await call_next(request)
        if path.startswith("/api/"):
            return JSONResponse({"detail": "未登录或会话已过期，请先登录 MuyokOS"}, status_code=401)
        return RedirectResponse(url="/login", status_code=302)

    app.add_middleware(
        CORSMiddleware,
        allow_origins=["*"],
        allow_credentials=True,
        allow_methods=["*"],
        allow_headers=["*"],
    )

    s_host = swap_host if swap_host is not None else (os.getenv("OS_SIM_SWAP_HOST") or None)
    s_port = int(os.getenv("OS_SIM_SWAP_PORT", str(swap_port)))
    r_host = router_host or os.getenv("OS_SIM_ROUTER_HOST", "192.168.1.150")
    r_port = int(os.getenv("OS_SIM_ROUTER_PORT", str(router_port)))

    disk = VirtualDisk(image_path=WEBOS_ROOT / "data" / "swap_fallback.img", remote_host=s_host, remote_port=s_port)
    LOCAL_DRIVE_DIR.mkdir(parents=True, exist_ok=True)
    PLUGINS_DIR.mkdir(parents=True, exist_ok=True)

    # Dynamically mount plugin backend routers & static folders
    for pdir in sorted(PLUGINS_DIR.iterdir()):
        if not pdir.is_dir():
            continue
        plugin_py = pdir / "plugin.py"
        if plugin_py.is_file():
            mod_name = f"webos_plugin_{pdir.name}"
            spec = importlib.util.spec_from_file_location(mod_name, plugin_py)
            if spec and spec.loader:
                mod = importlib.util.module_from_spec(spec)
                sys.modules[mod_name] = mod
                spec.loader.exec_module(mod)
                router = getattr(mod, "router", None)
                if router is not None:
                    app.include_router(router, prefix=f"/api/plugins/{pdir.name}", tags=[f"plugin:{pdir.name}"])

    app.mount("/plugins", StaticFiles(directory=str(PLUGINS_DIR), html=True), name="plugins")

    @app.get("/login")
    async def login_page(request: Request):
        if verify_session_token(request.cookies.get(COOKIE_NAME)):
            return RedirectResponse(url="/", status_code=302)
        return FileResponse(STATIC_DIR / "login.html")

    @app.get("/api/auth/status")
    async def auth_status(request: Request):
        user = verify_session_token(request.cookies.get(COOKIE_NAME))
        return {"authenticated": bool(user), "username": user or ""}

    @app.post("/api/auth/login")
    async def auth_login(req: LoginRequest, request: Request):
        cip = request.client.host if request.client else "127.0.0.1"
        ok, msg = verify_credentials(req.username, req.password, cip)
        if not ok:
            return JSONResponse({"ok": False, "detail": msg}, status_code=401)
        token = create_session_token(req.username.strip())
        resp = JSONResponse({"ok": True, "username": req.username.strip()})
        resp.set_cookie(
            key=COOKIE_NAME,
            value=token,
            httponly=True,
            samesite="lax",
            max_age=SESSION_TTL,
            path="/",
        )
        return resp

    @app.post("/api/auth/logout")
    async def auth_logout():
        resp = JSONResponse({"ok": True})
        resp.delete_cookie(COOKIE_NAME, path="/")
        return resp

    @app.post("/api/auth/password")
    async def auth_change_password(req: ChangePasswordRequest, request: Request):
        user = verify_session_token(request.cookies.get(COOKIE_NAME))
        if not user:
            raise HTTPException(status_code=401, detail="Unauthorized")
        ok, msg = change_password(req.old_password, req.new_password)
        if not ok:
            return JSONResponse({"ok": False, "detail": msg}, status_code=400)
        new_token = create_session_token(user)
        resp = JSONResponse({"ok": True, "detail": msg})
        resp.set_cookie(key=COOKIE_NAME, value=new_token, httponly=True, samesite="lax", max_age=SESSION_TTL, path="/")
        return resp

    @app.get("/api/avatar")
    async def get_avatar():
        av = STATIC_DIR / "avatar.jpg"
        if not av.is_file():
            raise HTTPException(status_code=404, detail="No avatar")
        return FileResponse(av, media_type="image/jpeg")

    @app.get("/")
    async def desktop_index():
        return FileResponse(STATIC_DIR / "index.html")

    # --- Custom Wallpaper API ---
    wallpaper_dir = WEBOS_ROOT / "data"

    def _find_wallpaper() -> Optional[Path]:
        for ext in ("jpg", "jpeg", "png", "webp", "gif"):
            p = wallpaper_dir / f"custom_wallpaper.{ext}"
            if p.is_file():
                return p
        return None

    @app.get("/api/wallpaper")
    async def get_wallpaper():
        wp = _find_wallpaper()
        if not wp:
            raise HTTPException(status_code=404, detail="No custom wallpaper")
        mime, _ = mimetypes.guess_type(wp.name)
        return FileResponse(wp, media_type=mime or "image/jpeg")

    @app.post("/api/wallpaper")
    async def upload_wallpaper(name: str, request: Request):
        ext = Path(name).suffix.lower().lstrip(".")
        if ext not in ("jpg", "jpeg", "png", "webp", "gif"):
            ext = "jpg"
        wallpaper_dir.mkdir(parents=True, exist_ok=True)
        for old_ext in ("jpg", "jpeg", "png", "webp", "gif"):
            old = wallpaper_dir / f"custom_wallpaper.{old_ext}"
            if old.is_file():
                old.unlink()
        raw = await request.body()
        target = wallpaper_dir / f"custom_wallpaper.{ext}"
        target.write_bytes(raw)
        return {"ok": True, "url": f"/api/wallpaper?t={int(os.path.getmtime(target))}"}

    @app.delete("/api/wallpaper")
    async def clear_wallpaper():
        for old_ext in ("jpg", "jpeg", "png", "webp", "gif"):
            old = wallpaper_dir / f"custom_wallpaper.{old_ext}"
            if old.is_file():
                old.unlink()
        return {"ok": True}

    # --- Plugins API ---
    @app.get("/api/plugins")
    async def list_plugins():
        return {"plugins": discover_plugins()}

    # --- Real Cloud Drive API ---
    @app.get("/api/drive/list")
    async def drive_list():
        if disk.remote_host:
            resp = disk._rpc({"op": "FS_LIST"}, timeout=3.0)
            if resp is not None:
                return {"backend": f"玩客云 128G ({disk.remote_host})", "files": resp.get("files", [])}
        items = [
            {"name": p.name, "size": p.stat().st_size, "mtime": "-"}
            for p in sorted(LOCAL_DRIVE_DIR.iterdir(), key=lambda x: x.stat().st_mtime, reverse=True)
            if p.is_file()
        ]
        return {"backend": "本地存储 (webos/data/drive)", "files": items}

    @app.post("/api/drive/upload")
    async def drive_upload(body: UploadBody):
        safe_name = Path(body.name).name
        if not safe_name:
            raise HTTPException(status_code=400, detail="Invalid filename")
        if disk.remote_host:
            resp = disk._rpc({"op": "FS_UPLOAD", "name": safe_name, "data": body.data_b64}, timeout=20.0)
            if resp is not None:
                return resp
        raw = base64.b64decode(body.data_b64)
        (LOCAL_DRIVE_DIR / safe_name).write_bytes(raw)
        return {"ok": True, "name": safe_name, "size": len(raw)}

    @app.post("/api/drive/upload-raw")
    async def drive_upload_raw(name: str, request: Request):
        safe_name = Path(name).name
        if not safe_name:
            raise HTTPException(status_code=400, detail="Invalid filename")
        raw = await request.body()
        if disk.remote_host:
            b64 = base64.b64encode(raw).decode("ascii")
            resp = disk._rpc({"op": "FS_UPLOAD", "name": safe_name, "data": b64}, timeout=20.0)
            if resp is not None:
                return resp
        (LOCAL_DRIVE_DIR / safe_name).write_bytes(raw)
        return {"ok": True, "name": safe_name, "size": len(raw)}

    @app.get("/api/drive/stream")
    async def drive_stream(name: str, download: bool = False):
        safe_name = Path(name).name
        mime, _ = mimetypes.guess_type(safe_name)
        media_type = mime or "application/octet-stream"
        headers = {"Content-Disposition": f'attachment; filename="{safe_name}"'} if download else {}

        if disk.remote_host:
            resp = disk._rpc({"op": "FS_DOWNLOAD", "name": safe_name}, timeout=20.0)
            if resp is not None and isinstance(resp.get("data"), str):
                raw = base64.b64decode(resp["data"])
                return Response(content=raw, media_type=media_type, headers=headers)

        target = LOCAL_DRIVE_DIR / safe_name
        if not target.is_file():
            raise HTTPException(status_code=404, detail="File not found")
        if download:
            return FileResponse(target, media_type=media_type, filename=safe_name)
        return FileResponse(target, media_type=media_type)

    @app.delete("/api/drive/file")
    async def drive_delete(name: str):
        safe_name = Path(name).name
        if disk.remote_host:
            resp = disk._rpc({"op": "FS_DELETE", "name": safe_name}, timeout=5.0)
            if resp is not None:
                return resp
        target = LOCAL_DRIVE_DIR / safe_name
        if not target.is_file():
            raise HTTPException(status_code=404, detail="File not found")
        target.unlink()
        return {"ok": True, "name": safe_name}

    # --- System & Router Tools API ---
    @app.get("/api/system/nodes")
    async def system_nodes():
        onecloud = disk._rpc({"op": "SYS_INFO"}, timeout=2.0) if disk.remote_host else None
        router_online = False
        try:
            with socket.create_connection((r_host, r_port), timeout=1.0):
                router_online = True
        except Exception:
            router_online = False
        return {
            "onecloud": onecloud or {"ok": False},
            "router": {"host": f"{r_host}:{r_port}", "online": router_online},
        }

    @app.get("/api/router/devices")
    async def router_devices():
        devices: List[Dict[str, str]] = []
        seen_ips: set[str] = set()
        known_hosts = {
            "192.168.1.1": "母路由器网关",
            "192.168.1.124": "Mac mini (OS-Sim 主机)",
            "192.168.1.150": "Cudy TR1200 (子路由)",
            "192.168.1.158": "玩客云 WS1608 (128G NAS)",
        }

        # 1. Query TR1200 child router DHCP leases + br-lan ARP via passwordless RSA key
        tr_key = Path.home() / ".ssh" / "id_rsa_tr1200"
        if r_host and tr_key.is_file():
            try:
                cmd = [
                    "ssh", "-i", str(tr_key),
                    "-o", "BatchMode=yes",
                    "-o", "ConnectTimeout=3",
                    "-o", "StrictHostKeyChecking=no",
                    f"root@{r_host}",
                    "cat /tmp/dhcp.leases 2>/dev/null; echo '---ARP---'; cat /proc/net/arp 2>/dev/null",
                ]
                out = subprocess.check_output(cmd, text=True, timeout=5)
                lease_part, _, arp_part = out.partition("---ARP---")
                lease_names: Dict[str, str] = {}
                for line in lease_part.splitlines():
                    parts = line.split()
                    if len(parts) >= 4:
                        mac, ip, host = parts[1].lower(), parts[2], parts[3]
                        if host and host != "*":
                            lease_names[ip] = host
                            lease_names[mac] = host
                for line in arp_part.splitlines()[1:]:
                    parts = line.split()
                    if len(parts) >= 6:
                        ip, flags, mac, dev = parts[0], parts[2], parts[3].lower(), parts[5]
                        if flags == "0x0" or mac == "00:00:00:00:00:00":
                            continue
                        if dev == "br-lan" or ip.startswith("192.168.50."):
                            if ip not in seen_ips:
                                seen_ips.add(ip)
                                host = lease_names.get(ip) or lease_names.get(mac) or "子路由终端"
                                devices.append({"host": host, "ip": ip, "mac": mac, "source": "TR1200 子路由"})
            except Exception:
                pass

        # 2. Fast local ARP scan (-an skips slow reverse DNS lookups!)
        try:
            arp_bin = "/usr/sbin/arp" if Path("/usr/sbin/arp").is_file() else "arp"
            out = subprocess.check_output([arp_bin, "-an"], text=True, timeout=3)
            for line in out.splitlines():
                if "(" in line and ")" in line and "incomplete" not in line:
                    ip = line.split("(")[1].split(")")[0]
                    parts = line.split(" at ")
                    mac = parts[1].split()[0].lower() if len(parts) > 1 else "?"
                    if ip.startswith("192.168.") and not ip.endswith(".255") and mac != "ff:ff:ff:ff:ff:ff":
                        if ip not in seen_ips:
                            seen_ips.add(ip)
                            host = known_hosts.get(ip, "局域网设备")
                            devices.append({"host": host, "ip": ip, "mac": mac, "source": "工作室主网"})
        except Exception:
            pass

        return {"devices": devices}

    @app.post("/api/router/wol")
    async def router_wol(req: WolRequest):
        try:
            send_magic_packet(req.mac, broadcast=req.broadcast)
            return {"ok": True, "mac": req.mac}
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @app.post("/api/router/led")
    async def router_led():
        packet = {"type": "IO_REQ", "pid": 0, "device": "webos_patrol", "op": "OUTPUT", "data": "LED_BLINK"}
        try:
            with socket.create_connection((r_host, r_port), timeout=2.0) as sock:
                sock.sendall((json.dumps(packet) + "\n").encode("utf-8"))
            return {"ok": True, "router": f"{r_host}:{r_port}"}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    # --- Built-in Reverse Proxy for OneCloud CasaOS (http://192.168.1.158:80) ---
    # Enables classroom access via http://10.44.95.85:8088/casaos without extra router port forwarding
    casaos_origin = f"http://{s_host or '192.168.1.158'}:80"
    _CASAOS_PREFIXES = ("v1/", "v2/", "v3/", "css/", "js/", "img/", "fonts/", "modules/", "socket.io/")
    _CASAOS_STATIC_EXT = (".js", ".css", ".png", ".jpg", ".svg", ".ico", ".woff", ".woff2", ".ttf", ".json", ".webmanifest")

    async def _proxy_to_casaos(request: Request, target_path: str) -> Response:
        import httpx
        url = f"{casaos_origin}/{target_path.lstrip('/')}"
        if request.url.query:
            url = f"{url}?{request.url.query}"
        skip_req = {"host", "content-length", "accept-encoding", "connection"}
        fwd_headers = {k: v for k, v in request.headers.items() if k.lower() not in skip_req}
        body = await request.body()
        try:
            async with httpx.AsyncClient(trust_env=False, timeout=15.0, follow_redirects=False) as client:
                upstream = await client.request(
                    method=request.method,
                    url=url,
                    headers=fwd_headers,
                    content=body if body else None,
                )
            skip_resp = {"content-encoding", "transfer-encoding", "content-length", "connection"}
            resp_headers = {k: v for k, v in upstream.headers.items() if k.lower() not in skip_resp}
            return Response(
                content=upstream.content,
                status_code=upstream.status_code,
                headers=resp_headers,
                media_type=upstream.headers.get("content-type", "").split(";")[0].strip() or None,
            )
        except Exception as exc:
            return JSONResponse({"detail": f"无法连接玩客云 CasaOS ({casaos_origin}): {exc}"}, status_code=502)

    @app.api_route("/casaos", methods=["GET", "POST", "PUT", "DELETE", "PATCH", "HEAD"])
    @app.api_route("/casaos/{subpath:path}", methods=["GET", "POST", "PUT", "DELETE", "PATCH", "HEAD"])
    async def casaos_entry(request: Request, subpath: str = ""):
        return await _proxy_to_casaos(request, subpath)

    @app.api_route("/{full_path:path}", methods=["GET", "POST", "PUT", "DELETE", "PATCH", "HEAD"])
    async def casaos_root_proxy(request: Request, full_path: str):
        if full_path.startswith(_CASAOS_PREFIXES) or full_path.endswith(_CASAOS_STATIC_EXT):
            return await _proxy_to_casaos(request, full_path)
        raise HTTPException(status_code=404, detail="Not Found")

    return app


app = create_webos_app()
