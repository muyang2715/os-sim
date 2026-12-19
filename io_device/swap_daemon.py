#!/usr/bin/env python3
"""
Remote Swap Block Device Server for 玩客云 WS1608 (128GB /mnt/data/virtual_disk.img).
Zero third-party dependencies (pure Python stdlib).
"""

from __future__ import annotations

import argparse
import base64
import json
import os
import socket
import threading
from pathlib import Path

PAGE_SIZE = 256
DEFAULT_SWAP_PAGES = 256


class RemoteSwapStorage:
    def __init__(self, image_path: str | Path, total_pages: int = DEFAULT_SWAP_PAGES) -> None:
        self.image_path = Path(image_path)
        self.total_pages = total_pages
        self.page_size = PAGE_SIZE
        self._lock = threading.Lock()
        self.init_image()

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


def handle_client(conn: socket.socket, addr: tuple[str, int], storage: RemoteSwapStorage) -> None:
    with conn:
        buf = b""
        while True:
            chunk = conn.recv(4096)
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
                        resp = {"ok": True}
                    elif op == "READ":
                        offset = int(req["addr"])
                        raw = storage.read_page(offset)
                        resp = {"ok": True, "data": base64.b64encode(raw).decode("ascii")}
                    elif op == "WRITE":
                        offset = int(req["addr"])
                        raw = base64.b64decode(req.get("data", ""))
                        storage.write_page(offset, raw)
                        resp = {"ok": True}
                        print(f"[SWAP WRITE] addr={offset} preview={raw[:32]!r}")
                    else:
                        resp = {"ok": False, "error": f"unknown op {op}"}
                except Exception as exc:
                    resp = {"ok": False, "error": str(exc)}
                conn.sendall((json.dumps(resp) + "\n").encode("utf-8"))


def run_server(host: str = "0.0.0.0", port: int = 9002, image_path: str = "/mnt/data/virtual_disk.img") -> None:
    storage = RemoteSwapStorage(image_path=image_path)
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    srv.bind((host, port))
    srv.listen(32)
    print(f"OS-Sim Remote Swap Server listening on {host}:{port} -> {image_path}")
    try:
        while True:
            conn, peer = srv.accept()
            threading.Thread(target=handle_client, args=(conn, peer, storage), daemon=True).start()
    except KeyboardInterrupt:
        print("\nShutting down Remote Swap Server.")
    finally:
        srv.close()


def main() -> None:
    parser = argparse.ArgumentParser(description="OS-Sim Remote Swap Block Server")
    parser.add_argument("--host", default="0.0.0.0")
    parser.add_argument("--port", type=int, default=9002)
    parser.add_argument("--image", default="/mnt/data/virtual_disk.img")
    args = parser.parse_args()
    run_server(host=args.host, port=args.port, image_path=args.image)


if __name__ == "__main__":
    main()
