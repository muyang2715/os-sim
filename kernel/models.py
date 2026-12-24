from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import Any, Dict, List, Optional


class ProcessState(str, Enum):
    READY = "READY"
    RUNNING = "RUNNING"
    BLOCKED = "BLOCKED"
    TERMINATED = "TERMINATED"


class InstructionOp(str, Enum):
    READ = "READ"
    WRITE = "WRITE"
    INPUT = "INPUT"
    OUTPUT = "OUTPUT"


class ReplacementAlgorithm(str, Enum):
    LRU = "LRU"
    FIFO = "FIFO"
    CLOCK = "CLOCK"


class SchedulerPolicy(str, Enum):
    MLFQ = "MLFQ"
    DYNAMIC_PRIORITY = "DYNAMIC_PRIORITY"
    FCFS = "FCFS"
    RR = "RR"
    SJF = "SJF"
    SRTF = "SRTF"
    HRRN = "HRRN"


@dataclass
class Instruction:
    op: InstructionOp
    arg: Any
    data: Optional[str] = None
    desc: Optional[str] = None

    @classmethod
    def from_raw(cls, raw: Any) -> "Instruction":
        if isinstance(raw, Instruction):
            return raw
        if isinstance(raw, dict):
            op = InstructionOp(str(raw["op"]).upper())
            arg = raw.get("arg", raw.get("addr", raw.get("device", "")))
            data = raw.get("data")
            desc = raw.get("desc")
            return cls(op=op, arg=arg, data=data, desc=desc)
        if isinstance(raw, (list, tuple)) and len(raw) >= 2:
            op = InstructionOp(str(raw[0]).upper())
            arg = raw[1]
            data = raw[2] if len(raw) > 2 else None
            return cls(op=op, arg=arg, data=data)
        raise ValueError(f"Invalid instruction format: {raw!r}")

    def parse_address(self) -> int:
        if isinstance(self.arg, int):
            return self.arg
        if isinstance(self.arg, str):
            return int(self.arg, 0)
        raise ValueError(f"Invalid memory address: {self.arg!r}")

    def to_dict(self) -> Dict[str, Any]:
        return {
            "op": self.op.value,
            "arg": self.arg,
            "data": self.data,
            "desc": self.desc,
        }


@dataclass
class PTE:
    frame_num: Optional[int] = None
    valid: bool = False
    dirty: bool = False
    referenced: bool = False
    disk_addr: int = 0

    def to_dict(self) -> Dict[str, Any]:
        return {
            "frame_num": self.frame_num,
            "valid": self.valid,
            "dirty": self.dirty,
            "referenced": self.referenced,
            "disk_addr": self.disk_addr,
        }


@dataclass
class TLBEntry:
    pid: int
    vpn: int
    frame_num: int
    last_used_tick: int = 0

    def to_dict(self) -> Dict[str, Any]:
        return {
            "pid": self.pid,
            "vpn": self.vpn,
            "frame_num": self.frame_num,
            "last_used_tick": self.last_used_tick,
        }


@dataclass
class ProcessMetrics:
    arrival_tick: int = 0
    start_tick: Optional[int] = None
    finish_tick: Optional[int] = None
    wait_ticks: int = 0
    blocked_ticks: int = 0
    cpu_ticks: int = 0
    page_faults: int = 0
    tlb_hits: int = 0
    tlb_misses: int = 0

    def turnaround_time(self, current_tick: int) -> int:
        end = self.finish_tick if self.finish_tick is not None else current_tick
        return max(0, end - self.arrival_tick)

    def to_dict(self, current_tick: int) -> Dict[str, Any]:
        return {
            "arrival_tick": self.arrival_tick,
            "start_tick": self.start_tick,
            "finish_tick": self.finish_tick,
            "wait_ticks": self.wait_ticks,
            "blocked_ticks": self.blocked_ticks,
            "cpu_ticks": self.cpu_ticks,
            "turnaround_time": self.turnaround_time(current_tick),
            "page_faults": self.page_faults,
            "tlb_hits": self.tlb_hits,
            "tlb_misses": self.tlb_misses,
        }


@dataclass
class PCB:
    pid: int
    name: str
    instructions: List[Instruction]
    state: ProcessState = ProcessState.READY
    priority: int = 5
    queue_level: int = 0
    time_slice_remaining: int = 2
    pc: int = 0
    page_table: Dict[int, PTE] = field(default_factory=dict)
    metrics: ProcessMetrics = field(default_factory=ProcessMetrics)
    blocked_reason: Optional[str] = None
    wait_age: int = 0

    @property
    def total_instructions(self) -> int:
        return len(self.instructions)

    def current_instruction(self) -> Optional[Instruction]:
        if 0 <= self.pc < len(self.instructions):
            return self.instructions[self.pc]
        return None

    def to_dict(self, current_tick: int) -> Dict[str, Any]:
        cur = self.current_instruction()
        return {
            "pid": self.pid,
            "name": self.name,
            "state": self.state.value,
            "priority": self.priority,
            "queue_level": self.queue_level,
            "time_slice_remaining": self.time_slice_remaining,
            "pc": self.pc,
            "total_instructions": self.total_instructions,
            "current_instruction": cur.to_dict() if cur else None,
            "blocked_reason": self.blocked_reason,
            "page_table": {str(vpn): pte.to_dict() for vpn, pte in sorted(self.page_table.items())},
            "metrics": self.metrics.to_dict(current_tick),
        }
