from __future__ import annotations

import os
from pathlib import Path
from typing import Dict, Optional, Tuple


PAGE_SIZE = 256
DEFAULT_SWAP_PAGES = 256


class VirtualDisk:
    """Manages virtual_disk.img for Swap partition page reads and dirty write-backs."""

    def __init__(self, image_path: str | Path = "virtual_disk.img", total_pages: int = DEFAULT_SWAP_PAGES) -> None:
        self.image_path = Path(image_path)
        self.total_pages = total_pages
        self.page_size = PAGE_SIZE
        self._slot_map: Dict[Tuple[int, int], int] = {}
        self._next_slot = 0
        self.disk_reads = 0
        self.disk_writes = 0
        self._init_image()

    def _init_image(self) -> None:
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
        # Seed initial page content on disk so first page-in reads deterministic data
        seed = f"PID={pid},VPN={vpn}".encode("utf-8")
        padded = seed.ljust(self.page_size, b"\x00")[: self.page_size]
        with open(self.image_path, "r+b") as f:
            f.seek(disk_addr)
            f.write(padded)
            f.flush()
        return disk_addr

    def read_page(self, disk_addr: int) -> bytes:
        with open(self.image_path, "rb") as f:
            f.seek(disk_addr)
            data = f.read(self.page_size)
        self.disk_reads += 1
        return data

    def write_page(self, disk_addr: int, data: Optional[bytes] = None) -> None:
        payload = (data or b"").ljust(self.page_size, b"\x00")[: self.page_size]
        with open(self.image_path, "r+b") as f:
            f.seek(disk_addr)
            f.write(payload)
            f.flush()
            os.fsync(f.fileno())
        self.disk_writes += 1

    def stats(self) -> Dict[str, int | str]:
        return {
            "image_path": str(self.image_path),
            "page_size": self.page_size,
            "allocated_slots": self._next_slot,
            "total_slots": self.total_pages,
            "disk_reads": self.disk_reads,
            "disk_writes": self.disk_writes,
        }
