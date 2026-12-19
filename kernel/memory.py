from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

from kernel.disk import PAGE_SIZE, VirtualDisk
from kernel.models import PCB, PTE, ReplacementAlgorithm, TLBEntry


@dataclass
class Frame:
    frame_num: int
    pid: Optional[int] = None
    vpn: Optional[int] = None
    valid: bool = False
    dirty: bool = False
    referenced: bool = False
    loaded_tick: int = 0
    last_access_tick: int = 0
    data: bytes = field(default_factory=lambda: b"\x00" * PAGE_SIZE)

    def preview(self, length: int = 96) -> str:
        if not self.valid:
            return ""
        raw = self.data[:length].rstrip(b"\x00")
        text = raw.decode("utf-8", errors="replace")
        return "".join(ch if ch >= " " else "." for ch in text)

    def to_dict(self, is_clock_hand: bool = False) -> Dict[str, Any]:
        return {
            "frame_num": self.frame_num,
            "pid": self.pid,
            "vpn": self.vpn,
            "valid": self.valid,
            "dirty": self.dirty,
            "referenced": self.referenced,
            "loaded_tick": self.loaded_tick,
            "last_access_tick": self.last_access_tick,
            "clock_hand": is_clock_hand,
            "preview": self.preview(),
        }


@dataclass
class MemoryAccessResult:
    pid: int
    vaddr: int
    vpn: int
    offset: int
    is_write: bool
    frame_num: int
    tlb_hit: bool
    page_fault: bool
    evicted: Optional[Tuple[int, int, bool]] = None  # (pid, vpn, was_dirty)
    events: List[str] = field(default_factory=list)


class MMU:
    """Memory Management Unit with per-process Page Tables, Global LRU TLB, and FIFO/LRU/Enhanced Clock."""

    def __init__(
        self,
        num_frames: int = 6,
        tlb_capacity: int = 4,
        algorithm: ReplacementAlgorithm = ReplacementAlgorithm.LRU,
        disk: Optional[VirtualDisk] = None,
    ) -> None:
        self.num_frames = num_frames
        self.tlb_capacity = tlb_capacity
        self.algorithm = algorithm
        self.disk = disk or VirtualDisk()

        self.frames: List[Frame] = [Frame(frame_num=i) for i in range(num_frames)]
        self.tlb: List[TLBEntry] = []
        self.clock_hand: int = 0
        self._fifo_queue: List[int] = []

        # Global MMU counters
        self.total_accesses: int = 0
        self.tlb_hits: int = 0
        self.tlb_misses: int = 0
        self.page_faults: int = 0
        self.page_replacements: int = 0
        self.dirty_writebacks: int = 0

    def reset(self, algorithm: Optional[ReplacementAlgorithm] = None) -> None:
        if algorithm is not None:
            self.algorithm = algorithm
        self.frames = [Frame(frame_num=i) for i in range(self.num_frames)]
        self.tlb = []
        self.clock_hand = 0
        self._fifo_queue = []
        self.total_accesses = 0
        self.tlb_hits = 0
        self.tlb_misses = 0
        self.page_faults = 0
        self.page_replacements = 0
        self.dirty_writebacks = 0
        self.disk.reset()

    def flush_tlb(self, pid: Optional[int] = None) -> None:
        if pid is None:
            self.tlb.clear()
        else:
            self.tlb = [entry for entry in self.tlb if entry.pid != pid]

    def _lookup_tlb(self, pid: int, vpn: int, tick: int) -> Optional[int]:
        for entry in self.tlb:
            if entry.pid == pid and entry.vpn == vpn:
                entry.last_used_tick = tick
                return entry.frame_num
        return None

    def _update_tlb(self, pid: int, vpn: int, frame_num: int, tick: int) -> None:
        for entry in self.tlb:
            if entry.pid == pid and entry.vpn == vpn:
                entry.frame_num = frame_num
                entry.last_used_tick = tick
                return
        if len(self.tlb) >= self.tlb_capacity:
            # Evict LRU TLB entry
            lru_idx = min(range(len(self.tlb)), key=lambda i: self.tlb[i].last_used_tick)
            self.tlb.pop(lru_idx)
        self.tlb.append(TLBEntry(pid=pid, vpn=vpn, frame_num=frame_num, last_used_tick=tick))

    def _invalidate_tlb_entry(self, pid: int, vpn: int) -> None:
        self.tlb = [entry for entry in self.tlb if not (entry.pid == pid and entry.vpn == vpn)]

    def _select_victim_frame(self, processes: Dict[int, PCB]) -> int:
        if self.algorithm == ReplacementAlgorithm.FIFO:
            if self._fifo_queue:
                return self._fifo_queue.pop(0)
            return min(range(self.num_frames), key=lambda i: self.frames[i].loaded_tick)

        if self.algorithm == ReplacementAlgorithm.LRU:
            return min(range(self.num_frames), key=lambda i: self.frames[i].last_access_tick)

        # Enhanced Clock (4-pass algorithm checking (referenced, dirty))
        n = self.num_frames
        for pass_num in range(4):
            check_dirty = pass_num in (1, 3)
            clear_ref = pass_num in (1, 3)
            for _ in range(n):
                idx = self.clock_hand
                frame = self.frames[idx]
                self.clock_hand = (self.clock_hand + 1) % n
                if not frame.referenced and frame.dirty == check_dirty:
                    return idx
                if clear_ref and frame.referenced:
                    frame.referenced = False
                    if frame.pid is not None and frame.vpn is not None and frame.pid in processes:
                        owner_pte = processes[frame.pid].page_table.get(frame.vpn)
                        if owner_pte is not None:
                            owner_pte.referenced = False

        # Fallback (unreachable in 4-pass clock)
        idx = self.clock_hand
        self.clock_hand = (self.clock_hand + 1) % n
        return idx

    def access(
        self,
        pcb: PCB,
        vaddr: int,
        is_write: bool,
        tick: int,
        processes: Dict[int, PCB],
    ) -> MemoryAccessResult:
        vpn = (vaddr >> 8) & 0xFF
        offset = vaddr & 0xFF
        events: List[str] = []
        self.total_accesses += 1

        # Ensure PTE exists for this VPN
        if vpn not in pcb.page_table:
            disk_addr = self.disk.allocate_swap_slot(pcb.pid, vpn)
            pcb.page_table[vpn] = PTE(disk_addr=disk_addr)

        pte = pcb.page_table[vpn]

        # 1. Check TLB
        frame_num = self._lookup_tlb(pcb.pid, vpn, tick)
        if frame_num is not None:
            self.tlb_hits += 1
            pcb.metrics.tlb_hits += 1
            frame = self.frames[frame_num]
            frame.last_access_tick = tick
            frame.referenced = True
            pte.referenced = True
            if is_write:
                frame.dirty = True
                pte.dirty = True
            events.append(f"TLB HIT: P{pcb.pid} VPN={vpn} -> Frame {frame_num}")
            return MemoryAccessResult(
                pid=pcb.pid,
                vaddr=vaddr,
                vpn=vpn,
                offset=offset,
                is_write=is_write,
                frame_num=frame_num,
                tlb_hit=True,
                page_fault=False,
                events=events,
            )

        # 2. TLB Miss -> Check Page Table
        self.tlb_misses += 1
        pcb.metrics.tlb_misses += 1
        events.append(f"TLB MISS: P{pcb.pid} VPN={vpn}")

        if pte.valid and pte.frame_num is not None:
            frame_num = pte.frame_num
            frame = self.frames[frame_num]
            frame.last_access_tick = tick
            frame.referenced = True
            pte.referenced = True
            if is_write:
                frame.dirty = True
                pte.dirty = True
            self._update_tlb(pcb.pid, vpn, frame_num, tick)
            events.append(f"PAGE TABLE HIT: P{pcb.pid} VPN={vpn} -> Frame {frame_num} (TLB updated)")
            return MemoryAccessResult(
                pid=pcb.pid,
                vaddr=vaddr,
                vpn=vpn,
                offset=offset,
                is_write=is_write,
                frame_num=frame_num,
                tlb_hit=False,
                page_fault=False,
                events=events,
            )

        # 3. Page Fault!
        self.page_faults += 1
        pcb.metrics.page_faults += 1
        events.append(f"PAGE FAULT: P{pcb.pid} VPN={vpn} (addr=0x{vaddr:04X})")

        free_frames = [f.frame_num for f in self.frames if not f.valid]
        evicted_info: Optional[Tuple[int, int, bool]] = None

        if free_frames:
            frame_num = free_frames[0]
            if self.algorithm == ReplacementAlgorithm.CLOCK and self.clock_hand == frame_num:
                self.clock_hand = (self.clock_hand + 1) % self.num_frames
        else:
            # Page Replacement required
            self.page_replacements += 1
            frame_num = self._select_victim_frame(processes)
            victim_frame = self.frames[frame_num]
            v_pid = victim_frame.pid
            v_vpn = victim_frame.vpn
            was_dirty = victim_frame.dirty

            if v_pid is not None and v_vpn is not None:
                evicted_info = (v_pid, v_vpn, was_dirty)
                self._invalidate_tlb_entry(v_pid, v_vpn)
                if v_pid in processes and v_vpn in processes[v_pid].page_table:
                    victim_pte = processes[v_pid].page_table[v_vpn]
                    if was_dirty:
                        self.disk.write_page(victim_pte.disk_addr, victim_frame.data)
                        self.dirty_writebacks += 1
                        events.append(
                            f"SWAP WRITE-BACK: Dirty page P{v_pid} VPN={v_vpn} written to virtual_disk.img@{victim_pte.disk_addr}"
                        )
                    victim_pte.valid = False
                    victim_pte.frame_num = None
                    victim_pte.dirty = False
                    victim_pte.referenced = False
                events.append(
                    f"PAGE EVICT ({self.algorithm.value}): Frame {frame_num} (P{v_pid} VPN={v_vpn}, dirty={was_dirty})"
                )

        # Load requested page from virtual disk
        page_bytes = self.disk.read_page(pte.disk_addr)
        target_frame = self.frames[frame_num]
        target_frame.pid = pcb.pid
        target_frame.vpn = vpn
        target_frame.valid = True
        target_frame.dirty = is_write
        target_frame.referenced = True
        target_frame.loaded_tick = tick
        target_frame.last_access_tick = tick
        target_frame.data = page_bytes

        if is_write:
            # Mutate simulated page bytes to reflect write
            marker = f"[{pcb.name}|t={tick}]".encode("utf-8")
            buf = bytearray(target_frame.data)
            end = min(PAGE_SIZE, offset + len(marker))
            buf[offset:end] = marker[: end - offset]
            target_frame.data = bytes(buf)

        pte.valid = True
        pte.frame_num = frame_num
        pte.dirty = is_write
        pte.referenced = True

        if frame_num in self._fifo_queue:
            self._fifo_queue.remove(frame_num)
        self._fifo_queue.append(frame_num)

        self._update_tlb(pcb.pid, vpn, frame_num, tick)
        events.append(f"PAGE IN: P{pcb.pid} VPN={vpn} loaded into Frame {frame_num}")

        return MemoryAccessResult(
            pid=pcb.pid,
            vaddr=vaddr,
            vpn=vpn,
            offset=offset,
            is_write=is_write,
            frame_num=frame_num,
            tlb_hit=False,
            page_fault=True,
            evicted=evicted_info,
            events=events,
        )

    def snapshot(self) -> Dict[str, Any]:
        tlb_hit_rate = (self.tlb_hits / self.total_accesses * 100.0) if self.total_accesses else 0.0
        page_fault_rate = (self.page_faults / self.total_accesses * 100.0) if self.total_accesses else 0.0
        return {
            "algorithm": self.algorithm.value,
            "num_frames": self.num_frames,
            "tlb_capacity": self.tlb_capacity,
            "clock_hand": self.clock_hand,
            "frames": [
                f.to_dict(is_clock_hand=(self.algorithm == ReplacementAlgorithm.CLOCK and f.frame_num == self.clock_hand))
                for f in self.frames
            ],
            "tlb": [e.to_dict() for e in self.tlb],
            "stats": {
                "total_accesses": self.total_accesses,
                "tlb_hits": self.tlb_hits,
                "tlb_misses": self.tlb_misses,
                "tlb_hit_rate": round(tlb_hit_rate, 2),
                "page_faults": self.page_faults,
                "page_fault_rate": round(page_fault_rate, 2),
                "page_replacements": self.page_replacements,
                "dirty_writebacks": self.dirty_writebacks,
            },
            "disk": self.disk.stats(),
        }
