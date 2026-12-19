from __future__ import annotations

import base64
import json
import os
import socket
from pathlib import Path
from typing import Dict, Optional, Tuple


PAGE_SIZE = 256
DEFAULT_SWAP_PAGES = 256


class VirtualDisk:
    """Manages virtual_disk.img locally or via Remote Swap TCP (e.g. 玩客云 128G /mnt/data)."""

    def __init__(
        self,
        image_path: str | Path = "virtual_disk.img",
        total_pages: int = DEFAULT_SWAP_PAGES,
        remote_host: Optional[str] = None,
        remote_port: int = 9002,
    ) -> None:
        self.image_path = Path(image_path)
        self.total_pages = total_pages
        self.page_size = PAGE_SIZE
        self.remote_host = remote_host or os.getenv("OS_SIM_SWAP_HOST") or None
        self.remote_port = int(os.getenv("OS_SIM_SWAP_PORT", str(remote_port)))
        self.storage_mode = "REMOTE_128G_TCP" if self.remote_host else "LOCAL_IMG"

        self._slot_map: Dict[Tuple[int, int], int] = {}
        self._next_slot = 0
        self.disk_reads = 0
        self.disk_writes = 0
        self._init_image()

    def _rpc(self, payload: Dict[str, object], timeout: float = 5.0) -> Optional[Dict[str, object]]:
        if not self.remote_host:
            return None
        try:
            with socket.create_connection((self.remote_host, self.remote_port), timeout=timeout) as sock:
                sock.settimeout(timeout)
                sock.sendall((json.dumps(payload) + "\n").encode("utf-8"))
                buf = b""
                while b"\n" not in buf:
                    chunk = sock.recv(65536)
                    if not chunk:
                        break
                    buf += chunk
                if not buf:
                    return None
                resp = json.loads(buf.split(b"\n", 1)[0].decode("utf-8"))
                if resp.get("ok"):
                    self.storage_mode = "REMOTE_128G_TCP"
                    return resp
        except Exception:
            self.storage_mode = "LOCAL_FALLBACK"
        return None

    def _init_image(self) -> None:
        if self.remote_host:
            resp = self._rpc({"op": "RESET"})
            if resp is not None:
                return
        else:
            self.storage_mode = "LOCAL_IMG"

        self.image_path.parent.mkdir(parents=True, exist_ok=True)
        total_bytes = self.total_pages * self.page_size
        with open(self.image_path, "wb") as f:
            f.write(b"\x00" * total_bytes)

    def reset(self) -> None:
        self._slot_map.clear()
        self._next_slot = 0
        self.disk_reads = 0
        self.disk_writes = 0
        self._init_image()

    def allocate_swap_slot(self, pid: int, vpn: int) -> int:
        key = (pid, vpn)
        if key in self._slot_map:
            return self._slot_map[key]
        if self._next_slot >= self.total_pages:
            raise RuntimeError("Virtual disk swap space exhausted")
        disk_addr = self._next_slot * self.page_size
        self._slot_map[key] = disk_addr
        self._next_slot += 1
        seed = f"PID={pid},VPN={vpn}".encode("utf-8")
        padded = seed.ljust(self.page_size, b"\x00")[: self.page_size]

        if self.remote_host:
            b64 = base64.b64encode(padded).decode("ascii")
            if self._rpc({"op": "WRITE", "addr": disk_addr, "data": b64}) is not None:
                return disk_addr

        with open(self.image_path, "r+b") as f:
            f.seek(disk_addr)
            f.write(padded)
            f.flush()
        return disk_addr

    def read_page(self, disk_addr: int) -> bytes:
        self.disk_reads += 1
        if self.remote_host:
            resp = self._rpc({"op": "READ", "addr": disk_addr})
            if resp is not None and isinstance(resp.get("data"), str):
                return base64.b64decode(resp["data"])

        with open(self.image_path, "rb") as f:
            f.seek(disk_addr)
            return f.read(self.page_size)

    def write_page(self, disk_addr: int, data: Optional[bytes] = None) -> None:
        payload = (data or b"").ljust(self.page_size, b"\x00")[: self.page_size]
        self.disk_writes += 1
        if self.remote_host:
            b64 = base64.b64encode(payload).decode("ascii")
            if self._rpc({"op": "WRITE", "addr": disk_addr, "data": b64}) is not None:
                return

        with open(self.image_path, "r+b") as f:
            f.seek(disk_addr)
            f.write(payload)
            f.flush()
            os.fsync(f.fileno())

    def stats(self) -> Dict[str, int | str]:
        return {
            "image_path": str(self.image_path),
            "storage_mode": self.storage_mode,
            "remote_target": f"{self.remote_host}:{self.remote_port}" if self.remote_host else "",
            "page_size": self.page_size,
            "allocated_slots": self._next_slot,
            "total_slots": self.total_pages,
            "disk_reads": self.disk_reads,
            "disk_writes": self.disk_writes,
        }
