from __future__ import annotations

import asyncio
import json
import tempfile
from pathlib import Path
from typing import Any, Callable, Coroutine, Dict, List, Optional

from kernel.disk import VirtualDisk
from kernel.interrupt import InterruptController, IRQEvent
from kernel.memory import MMU, MemoryAccessResult
from kernel.models import (
    PCB,
    Instruction,
    InstructionOp,
    ProcessMetrics,
    ProcessState,
    ReplacementAlgorithm,
    SchedulerPolicy,
)
from kernel.scheduler import Scheduler

WORKLOADS_DIR = Path(__file__).parent / "workloads"
DEFAULT_WORKLOAD_PATH = WORKLOADS_DIR / "default_workload.json"


def list_workloads() -> List[Dict[str, str]]:
    items: List[Dict[str, str]] = []
    for p in sorted(WORKLOADS_DIR.glob("*.json")):
        try:
            meta = json.loads(p.read_text(encoding="utf-8"))
            items.append(
                {
                    "id": p.stem,
                    "filename": p.name,
                    "name": str(meta.get("name", p.stem)),
                    "description": str(meta.get("description", "")),
                }
            )
        except Exception:
            continue
    return items


def resolve_workload_path(workload_name: str) -> Path:
    candidate = WORKLOADS_DIR / (workload_name if workload_name.endswith(".json") else f"{workload_name}.json")
    if candidate.exists():
        return candidate
    raise FileNotFoundError(f"Workload not found: {workload_name}")


class KernelEngine:
    """Core OS-Sim Kernel orchestrating Scheduler, MMU, VirtualDisk, and InterruptController."""

    def __init__(
        self,
        workload_path: str | Path = DEFAULT_WORKLOAD_PATH,
        disk_path: str | Path = "virtual_disk.img",
        interrupt_controller: Optional[InterruptController] = None,
        fallback_io_ticks: int = 2,
        enable_external_io: bool = True,
    ) -> None:
        self.workload_path = Path(workload_path)
        self.disk = VirtualDisk(image_path=disk_path)
        self.mmu = MMU(num_frames=6, tlb_capacity=4, algorithm=ReplacementAlgorithm.LRU, disk=self.disk)
        self.scheduler = Scheduler(policy=SchedulerPolicy.MLFQ)
        self.interrupt_controller = interrupt_controller
        self.fallback_io_ticks = fallback_io_ticks
        self.enable_external_io = enable_external_io

        self.tick: int = 0
        self.running: bool = False
        self.tick_interval_ms: int = 500
        self.processes: Dict[int, PCB] = {}
        self.gantt_history: List[Dict[str, Any]] = []
        self.event_logs: List[Dict[str, Any]] = []
        self.last_mmu_event: Optional[Dict[str, Any]] = None
        self.last_io_payload: Optional[str] = None
        self._fallback_wakeups: Dict[int, int] = {}
        self._state_listeners: List[Callable[[Dict[str, Any]], Coroutine[Any, Any, None]]] = []
        self._lock = asyncio.Lock()

        self.load_workload(self.workload_path)

    def add_listener(self, cb: Callable[[Dict[str, Any]], Coroutine[Any, Any, None]]) -> None:
        if cb not in self._state_listeners:
            self._state_listeners.append(cb)

    def remove_listener(self, cb: Callable[[Dict[str, Any]], Coroutine[Any, Any, None]]) -> None:
        if cb in self._state_listeners:
            self._state_listeners.remove(cb)

    async def broadcast(self) -> None:
        snap = self.snapshot()
        for cb in list(self._state_listeners):
            try:
                await cb(snap)
            except Exception:
                self.remove_listener(cb)

    def _log(self, level: str, message: str) -> None:
        self.event_logs.append(
            {
                "tick": self.tick,
                "level": level,
                "message": message,
            }
        )
        if len(self.event_logs) > 200:
            self.event_logs = self.event_logs[-200:]

    def load_workload(
        self,
        workload_path: Optional[str | Path] = None,
        algorithm: Optional[ReplacementAlgorithm] = None,
        policy: Optional[SchedulerPolicy] = None,
    ) -> None:
        if workload_path is not None:
            self.workload_path = Path(workload_path)

        data = json.loads(self.workload_path.read_text(encoding="utf-8"))
        num_frames = int(data.get("num_frames", 6))
        tlb_capacity = int(data.get("tlb_capacity", 4))

        self.tick = 0
        self.running = False
        self.processes.clear()
        self.gantt_history.clear()
        self.event_logs.clear()
        self.last_mmu_event = None
        self._fallback_wakeups.clear()

        self.mmu.num_frames = num_frames
        self.mmu.tlb_capacity = tlb_capacity
        self.mmu.reset(algorithm=algorithm)
        self.scheduler.reset(policy=policy)

        for p_raw in data["processes"]:
            pid = int(p_raw["pid"])
            instrs = [Instruction.from_raw(i) for i in p_raw["instructions"]]
            arrival = int(p_raw.get("arrival_tick", 0))
            pcb = PCB(
                pid=pid,
                name=str(p_raw.get("name", f"Proc-{pid}")),
                instructions=instrs,
                priority=int(p_raw.get("priority", 5)),
                metrics=ProcessMetrics(arrival_tick=arrival),
            )
            self.processes[pid] = pcb
            self.scheduler.enqueue_ready(pcb, reset_to_top=True)

        self._log(
            "INFO",
            f"Loaded workload '{data.get('name', self.workload_path.name)}' "
            f"({len(self.processes)} processes, {num_frames} frames, "
            f"MMU={self.mmu.algorithm.value}, Sched={self.scheduler.policy.value})",
        )

    def spawn_process(
        self,
        name: str,
        instructions: List[Any],
        priority: int = 6,
    ) -> PCB:
        next_pid = max(self.processes.keys(), default=0) + 1
        parsed_instrs = [Instruction.from_raw(i) for i in instructions]
        pcb = PCB(
            pid=next_pid,
            name=name or f"Dynamic-{next_pid}",
            instructions=parsed_instrs,
            priority=priority,
            metrics=ProcessMetrics(arrival_tick=self.tick),
        )
        self.processes[next_pid] = pcb
        self.scheduler.enqueue_ready(pcb, reset_to_top=True)
        self._log("PROC", f"SPAWNED: P{next_pid} ({pcb.name}, {len(parsed_instrs)} instrs, prio={priority})")
        return pcb

    def all_terminated(self) -> bool:
        return bool(self.processes) and all(
            p.state == ProcessState.TERMINATED for p in self.processes.values()
        )

    async def handle_irq(self, event: IRQEvent) -> None:
        async with self._lock:
            if event.payload:
                self.last_io_payload = event.payload
            self._handle_irq_unlocked(event.pid, event.device, event.status, event.payload)
        await self.broadcast()

    def _handle_irq_unlocked(
        self,
        pid: int,
        device: str,
        status: str = "OK",
        payload: Optional[str] = None,
    ) -> None:
        pcb = self.processes.get(pid)
        if pcb is None or pcb.state != ProcessState.BLOCKED:
            if pid == 0 and payload:
                self._log("IRQ", f"TR1200 真实巡检回执 ({device}): {payload}")
            return
        self._fallback_wakeups.pop(pid, None)
        extra = f" [{payload}]" if payload else ""
        if pcb.pc >= pcb.total_instructions:
            self.scheduler.move_to_terminated(pcb, self.tick)
            self._log("IRQ", f"IRQ_DONE ({device}, {status}): P{pid} completed & TERMINATED{extra}")
        else:
            self.scheduler.enqueue_ready(pcb, reset_to_top=True)
            self._log("IRQ", f"IRQ_DONE ({device}, {status}): P{pid} unblocked -> READY (L0){extra}")

    async def step(self) -> Dict[str, Any]:
        async with self._lock:
            return await self._step_unlocked()

    async def _step_unlocked(self) -> Dict[str, Any]:
        if self.all_terminated():
            self.running = False
            return self.snapshot()

        self.tick += 1
        self.last_mmu_event = None

        # 1. Process any deterministic fallback wakeups
        for pid in list(self._fallback_wakeups.keys()):
            if self._fallback_wakeups[pid] <= self.tick:
                dev = self.processes[pid].blocked_reason or "local_io"
                self._handle_irq_unlocked(pid, dev, "OK (local)")

        # 2. Aging & queue wait/blocked accounting
        for msg in self.scheduler.age_waiting_processes(self.processes):
            self._log("SCHED", msg)

        for pcb in self.processes.values():
            if pcb.state == ProcessState.READY:
                pcb.metrics.wait_ticks += 1
            elif pcb.state == ProcessState.BLOCKED:
                pcb.metrics.blocked_ticks += 1

        # 3. Schedule next process
        pcb = self.scheduler.select_next(self.processes, self.tick)
        if pcb is None:
            self.gantt_history.append({"tick": self.tick, "pid": None, "name": "IDLE", "op": "IDLE"})
            self._log("IDLE", "CPU IDLE: waiting for external I/O IRQ")
            return self.snapshot()

        instr = pcb.current_instruction()
        if instr is None:
            self.scheduler.move_to_terminated(pcb, self.tick)
            self.gantt_history.append({"tick": self.tick, "pid": pcb.pid, "name": pcb.name, "op": "EXIT"})
            self._log("PROC", f"PROCESS TERMINATED: P{pcb.pid} ({pcb.name})")
            return self.snapshot()

        # 4. Execute instruction
        pcb.metrics.cpu_ticks += 1
        pcb.pc += 1
        pcb.time_slice_remaining -= 1
        self.gantt_history.append(
            {
                "tick": self.tick,
                "pid": pcb.pid,
                "name": pcb.name,
                "op": instr.op.value,
                "arg": str(instr.arg),
                "desc": instr.desc,
            }
        )

        if instr.op in (InstructionOp.READ, InstructionOp.WRITE):
            vaddr = instr.parse_address()
            is_write = instr.op == InstructionOp.WRITE
            res: MemoryAccessResult = self.mmu.access(pcb, vaddr, is_write, self.tick, self.processes)
            self.last_mmu_event = {
                "pid": res.pid,
                "name": pcb.name,
                "desc": instr.desc,
                "vaddr": f"0x{res.vaddr:04X}",
                "vpn": res.vpn,
                "frame_num": res.frame_num,
                "is_write": res.is_write,
                "tlb_hit": res.tlb_hit,
                "page_fault": res.page_fault,
                "evicted": (
                    {"pid": res.evicted[0], "vpn": res.evicted[1], "dirty": res.evicted[2]}
                    if res.evicted
                    else None
                ),
            }
            for ev in res.events:
                lvl = "FAULT" if ("PAGE FAULT" in ev or "EVICT" in ev or "WRITE-BACK" in ev) else "MMU"
                self._log(lvl, ev)

            if pcb.pc >= pcb.total_instructions:
                self.scheduler.move_to_terminated(pcb, self.tick)
                self._log("PROC", f"PROCESS TERMINATED: P{pcb.pid} ({pcb.name})")
            elif pcb.time_slice_remaining <= 0:
                self.scheduler.on_time_slice_expired(pcb)
                self._log("SCHED", f"QUANTUM EXPIRED: P{pcb.pid} -> L{pcb.queue_level}")

        else:
            # INPUT / OUTPUT -> Block process & dispatch IO_REQ
            device = str(instr.arg)
            self.scheduler.move_to_blocked(pcb, f"{instr.op.value}:{device}")
            self._log("IO", f"IO_REQ: P{pcb.pid} blocked on {device} ({instr.op.value}: {instr.data or ''})")

            sent_external = False
            if self.enable_external_io and self.interrupt_controller is not None:
                sent_external = await self.interrupt_controller.send_io_request(
                    pid=pcb.pid,
                    device=device,
                    op=instr.op.value,
                    data=instr.data,
                )

            if not sent_external:
                self._fallback_wakeups[pcb.pid] = self.tick + self.fallback_io_ticks
                self._log(
                    "IO",
                    f"IO_FALLBACK: Router offline, scheduling local IRQ for P{pcb.pid} at tick {self.tick + self.fallback_io_ticks}",
                )

        if self.all_terminated():
            self.running = False
            self._log("INFO", f"All processes terminated at tick {self.tick}")

        return self.snapshot()

    def snapshot(self) -> Dict[str, Any]:
        procs_sorted = [self.processes[pid].to_dict(self.tick) for pid in sorted(self.processes)]
        finished = [p for p in self.processes.values() if p.state == ProcessState.TERMINATED]
        avg_wait = (
            sum(p.metrics.wait_ticks for p in self.processes.values()) / len(self.processes)
            if self.processes
            else 0.0
        )
        avg_turnaround = (
            sum(p.metrics.turnaround_time(self.tick) for p in finished) / len(finished)
            if finished
            else 0.0
        )
        cpu_busy_ticks = sum(1 for g in self.gantt_history if g.get("pid") is not None)
        cpu_util = round((cpu_busy_ticks / len(self.gantt_history) * 100.0), 1) if self.gantt_history else 0.0
        return {
            "tick": self.tick,
            "running": self.running,
            "all_terminated": self.all_terminated(),
            "tick_interval_ms": self.tick_interval_ms,
            "workload_id": self.workload_path.stem,
            "io_mode": self.interrupt_controller.last_io_mode if self.interrupt_controller else "LOCAL_FALLBACK",
            "scheduler": self.scheduler.snapshot(),
            "mmu": self.mmu.snapshot(),
            "last_mmu_event": self.last_mmu_event,
            "last_io_payload": self.last_io_payload,
            "processes": procs_sorted,
            "gantt": self.gantt_history[-60:],
            "logs": self.event_logs[-60:],
            "summary": {
                "total_processes": len(self.processes),
                "terminated_processes": len(finished),
                "avg_wait_time": round(avg_wait, 2),
                "avg_turnaround_time": round(avg_turnaround, 2),
                "cpu_utilization": cpu_util,
            },
        }


async def run_algorithm_comparison(
    workload_path: str | Path = DEFAULT_WORKLOAD_PATH,
    policy: SchedulerPolicy = SchedulerPolicy.MLFQ,
    max_ticks: int = 500,
) -> List[Dict[str, Any]]:
    """Run the same workload across FIFO, LRU, and Enhanced Clock for side-by-side comparison."""
    results: List[Dict[str, Any]] = []
    with tempfile.TemporaryDirectory() as tmpdir:
        for algo in (ReplacementAlgorithm.FIFO, ReplacementAlgorithm.LRU, ReplacementAlgorithm.CLOCK):
            disk_img = Path(tmpdir) / f"swap_{algo.value}.img"
            engine = KernelEngine(
                workload_path=workload_path,
                disk_path=disk_img,
                interrupt_controller=None,
                fallback_io_ticks=2,
                enable_external_io=False,
            )
            engine.load_workload(workload_path=workload_path, algorithm=algo, policy=policy)
            while not engine.all_terminated() and engine.tick < max_ticks:
                await engine.step()
            snap = engine.snapshot()
            mmu_stats = snap["mmu"]["stats"]
            results.append(
                {
                    "algorithm": algo.value,
                    "policy": policy.value,
                    "total_ticks": snap["tick"],
                    "total_accesses": mmu_stats["total_accesses"],
                    "tlb_hits": mmu_stats["tlb_hits"],
                    "tlb_misses": mmu_stats["tlb_misses"],
                    "tlb_hit_rate": mmu_stats["tlb_hit_rate"],
                    "page_faults": mmu_stats["page_faults"],
                    "page_fault_rate": mmu_stats["page_fault_rate"],
                    "page_replacements": mmu_stats["page_replacements"],
                    "dirty_writebacks": mmu_stats["dirty_writebacks"],
                    "disk_reads": snap["mmu"]["disk"]["disk_reads"],
                    "disk_writes": snap["mmu"]["disk"]["disk_writes"],
                    "avg_wait_time": snap["summary"]["avg_wait_time"],
                    "avg_turnaround_time": snap["summary"]["avg_turnaround_time"],
                }
            )
    return results
