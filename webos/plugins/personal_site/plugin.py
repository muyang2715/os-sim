from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
import time
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any, Dict

from fastapi import APIRouter, Request
from fastapi.responses import Response

router = APIRouter()

ONECLOUD_HOST = os.getenv("OS_SIM_SWAP_HOST", "192.168.1.158")
NGINX_PORT = int(os.getenv("MUYOK_SITE_PORT", "8090"))
NGINX_BASE = f"http://{ONECLOUD_HOST}:{NGINX_PORT}"
GITHUB_REPO = "https://github.com/muyang2715/muyang2715.github.io.git"
REMOTE_WWW = "/mnt/data/www"

# Bypass local macOS system proxy when reaching LAN OneCloud
_NO_PROXY_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def _detect_proxy() -> str:
    """Return local HTTP proxy if listening on 127.0.0.1:7892 or env."""
    for k in ("https_proxy", "HTTPS_PROXY", "http_proxy", "HTTP_PROXY"):
        if os.getenv(k):
            return os.getenv(k, "")
    import socket

    try:
        with socket.create_connection(("127.0.0.1", 7892), timeout=0.4):
            return "http://127.0.0.1:7892"
    except OSError:
        return ""


@router.get("/status")
def site_status() -> Dict[str, Any]:
    t0 = time.perf_counter()
    try:
        req = urllib.request.Request(f"{NGINX_BASE}/", method="HEAD")
        with _NO_PROXY_OPENER.open(req, timeout=3) as resp:
            ms = round((time.perf_counter() - t0) * 1000, 1)
            return {
                "ok": resp.status < 400,
                "status_code": resp.status,
                "latency_ms": ms,
                "upstream": NGINX_BASE,
                "repo": "muyang2715/muyang2715.github.io",
            }
    except Exception as exc:
        return {
            "ok": False,
            "error": str(exc),
            "upstream": NGINX_BASE,
            "repo": "muyang2715/muyang2715.github.io",
        }


@router.post("/sync")
def sync_from_github() -> Dict[str, Any]:
    """Clone latest GitHub Pages repo and rsync static files to OneCloud /mnt/data/www."""
    proxy = _detect_proxy()
    tmp_dir = Path(tempfile.mkdtemp(prefix="muyok_site_sync_"))
    try:
        git_cmd = ["git"]
        if proxy:
            git_cmd += ["-c", f"http.proxy={proxy}", "-c", f"https.proxy={proxy}"]
        git_cmd += ["clone", "--depth", "1", GITHUB_REPO, str(tmp_dir)]

        r1 = subprocess.run(git_cmd, capture_output=True, text=True, timeout=60)
        if r1.returncode != 0:
            return {"ok": False, "error": f"Git 拉取失败：{r1.stderr.strip()[:260]}"}

        commit_r = subprocess.run(
            ["git", "-C", str(tmp_dir), "log", "-1", "--format=%h %s"],
            capture_output=True,
            text=True,
            timeout=5,
        )
        commit_info = commit_r.stdout.strip()

        rsync_cmd = [
            "rsync",
            "-az",
            "--delete",
            "--exclude",
            ".git",
            "--exclude",
            ".github",
            "--exclude",
            "software-engineering-final-sprint",
            "--exclude",
            "jinniuhu-3d",
            "--exclude",
            "se-flashcards",
            "-e",
            "ssh -o StrictHostKeyChecking=no -o ConnectTimeout=6",
            f"{tmp_dir}/",
            f"root@{ONECLOUD_HOST}:{REMOTE_WWW}/",
        ]
        r2 = subprocess.run(rsync_cmd, capture_output=True, text=True, timeout=45)
        if r2.returncode != 0:
            return {"ok": False, "error": f"同步至玩客云失败：{r2.stderr.strip()[:260]}"}

        return {
            "ok": True,
            "commit": commit_info,
            "target": f"{ONECLOUD_HOST}:{REMOTE_WWW}",
            "message": f"已同步最新版本 ({commit_info})",
        }
    except subprocess.TimeoutExpired:
        return {"ok": False, "error": "同步超时，请检查网络代理或玩客云 SSH 连通性"}
    except Exception as exc:
        return {"ok": False, "error": str(exc)}
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def _proxy_fetch(subpath: str, query: str) -> Response:
    clean = subpath.lstrip("/")
    target = f"{NGINX_BASE}/{clean}"
    if query:
        target = f"{target}?{query}"

    try:
        req = urllib.request.Request(target, headers={"User-Agent": "MuyokOS-Proxy/1.0"})
        with _NO_PROXY_OPENER.open(req, timeout=8) as resp:
            body = resp.read()
            ctype = resp.headers.get("Content-Type", "application/octet-stream")
            return Response(
                content=body,
                status_code=resp.status,
                media_type=ctype.split(";")[0].strip(),
                headers={"Cache-Control": "no-cache"},
            )
    except urllib.error.HTTPError as e:
        return Response(content=e.read(), status_code=e.code, media_type="text/html")
    except Exception as exc:
        html = (
            "<!doctype html><html><body style='background:#16171a;color:#e5e7eb;"
            "font-family:-apple-system,sans-serif;padding:32px;'>"
            f"<h3>无法连接玩客云 Nginx ({NGINX_BASE})</h3>"
            f"<p style='color:#9ca3af;font-size:13px;'>{exc}</p>"
            "</body></html>"
        )
        return Response(content=html, status_code=502, media_type="text/html")


@router.get("/proxy")
def proxy_root(request: Request) -> Response:
    return _proxy_fetch("", request.url.query)


@router.get("/proxy/{subpath:path}")
def proxy_subpath(subpath: str, request: Request) -> Response:
    return _proxy_fetch(subpath, request.url.query)
