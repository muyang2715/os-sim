#!/usr/bin/env python3
"""
Remote Swap + Real Mini-NAS & Telemetry Daemon for 玩客云 WS1608 (/mnt/data).
Zero third-party dependencies (pure Python stdlib).
"""

from __future__ import annotations

import argparse
import base64
import json
import os
import shutil
import socket
import threading
import time
from pathlib import Path
from typing import Any, Dict

PAGE_SIZE = 256
DEFAULT_SWAP_PAGES = 256


class RemoteSwapStorage:
    def __init__(self, image_path: str | Path, total_pages: int = DEFAULT_SWAP_PAGES, files_dir: str | Path = "") -> None:
        self.image_path = Path(image_path)
        self.files_dir = Path(files_dir) if files_dir else self.image_path.parent / "os_sim_files"
        self.total_pages = total_pages
        self.page_size = PAGE_SIZE
        self._lock = threading.Lock()
        self.init_image()
        self.files_dir.mkdir(parents=True, exist_ok=True)

    def init_image(self) -> None:
        with self._lock:
            self.image_path.parent.mkdir(parents=True, exist_ok=True)
            with open(self.image_path, "wb") as f:
                f.write(b"\x00" * (self.total_pages * self.page_size))
                f.flush()
                os.fsync(f.fileno())

    def read_page(self, addr: int) -> bytes:
        with self._lock:
            with open(self.image_path, "rb") as f:
                f.seek(addr)
                return f.read(self.page_size)

    def write_page(self, addr: int, data: bytes) -> None:
        payload = data.ljust(self.page_size, b"\x00")[: self.page_size]
        with self._lock:
            with open(self.image_path, "r+b") as f:
                f.seek(addr)
                f.write(payload)
                f.flush()
                os.fsync(f.fileno())

    def sys_info(self) -> Dict[str, Any]:
        usage = shutil.disk_usage(self.files_dir)
        temp_c = None
        for tp in ("/sys/class/thermal/thermal_zone0/temp", "/sys/class/hwmon/hwmon0/temp1_input"):
            try:
                raw = Path(tp).read_text(encoding="utf-8").strip()
                val = int(raw)
                temp_c = round(val / 1000.0 if val > 200 else float(val), 1)
                break
            except Exception:
                pass
        mem_total_mb = 0
        mem_avail_mb = 0
        try:
            for line in Path("/proc/meminfo").read_text(encoding="utf-8").splitlines():
                if line.startswith("MemTotal:"):
                    mem_total_mb = int(line.split()[1]) // 1024
                elif line.startswith("MemAvailable:"):
                    mem_avail_mb = int(line.split()[1]) // 1024
        except Exception:
            pass
        load = "0.00"
        try:
            load = Path("/proc/loadavg").read_text(encoding="utf-8").split()[0]
        except Exception:
            pass
        return {
            "ok": True,
            "disk_total_gb": round(usage.total / (1024**3), 2),
            "disk_used_gb": round(usage.used / (1024**3), 2),
            "disk_free_gb": round(usage.free / (1024**3), 2),
            "temp_c": temp_c,
            "mem_total_mb": mem_total_mb,
            "mem_avail_mb": mem_avail_mb,
            "load": load,
            "files_dir": str(self.files_dir),
        }

    def list_files(self) -> Dict[str, Any]:
        self.files_dir.mkdir(parents=True, exist_ok=True)
        items = []
        for p in sorted(self.files_dir.iterdir(), key=lambda x: x.stat().st_mtime, reverse=True):
            if p.is_file():
                st = p.stat()
                items.append(
                    {
                        "name": p.name,
                        "size": st.st_size,
                        "mtime": time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(st.st_mtime)),
                    }
                )
        return {"ok": True, "files": items}

    def upload_file(self, name: str, raw: bytes) -> Dict[str, Any]:
        safe_name = Path(name).name
        if not safe_name:
            return {"ok": False, "error": "invalid filename"}
        target = self.files_dir / safe_name
        with self._lock:
            target.write_bytes(raw)
        return {"ok": True, "name": safe_name, "size": len(raw)}

    def download_file(self, name: str) -> Dict[str, Any]:
        safe_name = Path(name).name
        target = self.files_dir / safe_name
        if not target.is_file():
            return {"ok": False, "error": "file not found"}
        return {"ok": True, "name": safe_name, "data": base64.b64encode(target.read_bytes()).decode("ascii")}

    def delete_file(self, name: str) -> Dict[str, Any]:
        safe_name = Path(name).name
        target = self.files_dir / safe_name
        if not target.is_file():
            return {"ok": False, "error": "file not found"}
        target.unlink()
        return {"ok": True, "name": safe_name}


def handle_client(conn: socket.socket, addr: tuple[str, int], storage: RemoteSwapStorage) -> None:
    with conn:
        buf = b""
        while True:
            chunk = conn.recv(65536)
            if not chunk:
                break
            buf += chunk
            while b"\n" in buf:
                line, buf = buf.split(b"\n", 1)
                text = line.decode("utf-8", errors="replace").strip()
                if not text:
                    continue
                try:
                    req = json.loads(text)
                    op = req.get("op")
                    if op == "RESET":
                        storage.init_image()
                        resp: Dict[str, Any] = {"ok": True}
                    elif op == "READ":
                        offset = int(req["addr"])
                        raw = storage.read_page(offset)
                        resp = {"ok": True, "data": base64.b64encode(raw).decode("ascii")}
                    elif op == "WRITE":
                        offset = int(req["addr"])
                        raw = base64.b64decode(req.get("data", ""))
                        storage.write_page(offset, raw)
                        resp = {"ok": True}
                    elif op == "SYS_INFO":
                        resp = storage.sys_info()
                    elif op == "FS_LIST":
                        resp = storage.list_files()
                    elif op == "FS_UPLOAD":
                        resp = storage.upload_file(str(req["name"]), base64.b64decode(req.get("data", "")))
                    elif op == "FS_DOWNLOAD":
                        resp = storage.download_file(str(req["name"]))
                    elif op == "FS_DELETE":
                        resp = storage.delete_file(str(req["name"]))
                    else:
                        resp = {"ok": False, "error": f"unknown op {op}"}
                except Exception as exc:
                    resp = {"ok": False, "error": str(exc)}
                conn.sendall((json.dumps(resp) + "\n").encode("utf-8"))


def run_server(
    host: str = "0.0.0.0",
    port: int = 9002,
    image_path: str = "/mnt/data/virtual_disk.img",
    files_dir: str = "",
) -> None:
    storage = RemoteSwapStorage(image_path=image_path, files_dir=files_dir)
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    srv.bind((host, port))
    srv.listen(32)
    print(f"OS-Sim Swap & Mini-NAS Server on {host}:{port} -> {image_path} (files: {storage.files_dir})")
    try:
        while True:
            conn, peer = srv.accept()
            threading.Thread(target=handle_client, args=(conn, peer, storage), daemon=True).start()
    except KeyboardInterrupt:
        print("\nShutting down Remote Swap & Mini-NAS Server.")
    finally:
        srv.close()


def main() -> None:
    parser = argparse.ArgumentParser(description="OS-Sim Remote Swap & Mini-NAS Server")
    parser.add_argument("--host", default="0.0.0.0")
    parser.add_argument("--port", type=int, default=9002)
    parser.add_argument("--image", default="/mnt/data/virtual_disk.img")
    parser.add_argument("--files-dir", default="")
    args = parser.parse_args()
    run_server(host=args.host, port=args.port, image_path=args.image, files_dir=args.files_dir)


if __name__ == "__main__":
    main()
