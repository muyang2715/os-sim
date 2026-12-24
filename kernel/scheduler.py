from __future__ import annotations

from typing import Dict, List, Optional

from kernel.models import PCB, ProcessState, SchedulerPolicy


class Scheduler:
    """Supports MLFQ, Dynamic Priority, FCFS, RR, SJF, SRTF, and HRRN scheduling."""

    # MLFQ time slices per queue level: L0=2, L1=4, L2=8
    DEFAULT_QUANTA = (2, 4, 8)
    AGING_THRESHOLD = 8
    NON_PREEMPTIVE = {SchedulerPolicy.FCFS, SchedulerPolicy.SJF, SchedulerPolicy.HRRN}

    def __init__(
        self,
        policy: SchedulerPolicy = SchedulerPolicy.MLFQ,
        quanta: tuple[int, int, int] = DEFAULT_QUANTA,
    ) -> None:
        self.policy = policy
        self.quanta = quanta
        self.mlfq_queues: List[List[int]] = [[], [], []]
        self.ready_queue: List[int] = []
        self.blocked_queue: List[int] = []
        self.terminated_queue: List[int] = []
        self.running_pid: Optional[int] = None

    def reset(self, policy: Optional[SchedulerPolicy] = None) -> None:
        if policy is not None:
            self.policy = policy
        self.mlfq_queues = [[], [], []]
        self.ready_queue = []
        self.blocked_queue = []
        self.terminated_queue = []
        self.running_pid = None

    def enqueue_ready(self, pcb: PCB, reset_to_top: bool = False) -> None:
        pcb.state = ProcessState.READY
        pcb.blocked_reason = None
        if reset_to_top:
            pcb.queue_level = 0
        pcb.queue_level = max(0, min(pcb.queue_level, len(self.quanta) - 1))
        pcb.time_slice_remaining = self.quanta[pcb.queue_level]

        if pcb.pid in self.blocked_queue:
            self.blocked_queue.remove(pcb.pid)

        if self.policy == SchedulerPolicy.MLFQ:
            if pcb.pid not in self.mlfq_queues[pcb.queue_level]:
                self.mlfq_queues[pcb.queue_level].append(pcb.pid)
        else:
            if pcb.pid not in self.ready_queue:
                self.ready_queue.append(pcb.pid)

    def move_to_blocked(self, pcb: PCB, reason: str) -> None:
        pcb.state = ProcessState.BLOCKED
        pcb.blocked_reason = reason
        if self.running_pid == pcb.pid:
            self.running_pid = None
        if pcb.pid not in self.blocked_queue:
            self.blocked_queue.append(pcb.pid)

    def move_to_terminated(self, pcb: PCB, tick: int) -> None:
        pcb.state = ProcessState.TERMINATED
        pcb.metrics.finish_tick = tick
        if self.running_pid == pcb.pid:
            self.running_pid = None
        if pcb.pid not in self.terminated_queue:
            self.terminated_queue.append(pcb.pid)

    def on_time_slice_expired(self, pcb: PCB) -> None:
        if self.policy == SchedulerPolicy.MLFQ:
            if pcb.queue_level < len(self.quanta) - 1:
                pcb.queue_level += 1
            pcb.time_slice_remaining = self.quanta[pcb.queue_level]
        elif self.policy == SchedulerPolicy.RR:
            pcb.time_slice_remaining = self.quanta[0]
        elif self.policy in self.NON_PREEMPTIVE:
            # Non-preemptive policies keep running until completion or I/O block
            pcb.time_slice_remaining = 9999
            return
        elif self.policy == SchedulerPolicy.SRTF:
            pcb.time_slice_remaining = self.quanta[0]
        else:
            # Dynamic priority: slightly lower priority after using full quantum (min 1)
            pcb.priority = max(1, pcb.priority - 1)
            pcb.time_slice_remaining = self.quanta[0]
        self.running_pid = None
        self.enqueue_ready(pcb, reset_to_top=False)

    def age_waiting_processes(self, processes: Dict[int, PCB]) -> List[str]:
        """Prevent starvation by boosting aged processes."""
        events: List[str] = []
        if self.policy == SchedulerPolicy.MLFQ:
            for level in (1, 2):
                for pid in list(self.mlfq_queues[level]):
                    pcb = processes[pid]
                    pcb.wait_age += 1
                    if pcb.wait_age >= self.AGING_THRESHOLD:
                        pcb.wait_age = 0
                        self.mlfq_queues[level].remove(pid)
                        pcb.queue_level = 0
                        pcb.time_slice_remaining = self.quanta[0]
                        self.mlfq_queues[0].append(pid)
                        events.append(f"AGING BOOST: P{pid} promoted L{level} -> L0")
        elif self.policy == SchedulerPolicy.DYNAMIC_PRIORITY:
            for pid in self.ready_queue:
                pcb = processes[pid]
                pcb.wait_age += 1
                if pcb.wait_age >= 4:
                    pcb.wait_age = 0
                    pcb.priority = min(10, pcb.priority + 1)
                    events.append(f"PRIORITY AGING: P{pid} priority -> {pcb.priority}")
        return events

    def select_next(self, processes: Dict[int, PCB], tick: int) -> Optional[PCB]:
        """Select or keep the running process across all supported policies."""
        if self.policy == SchedulerPolicy.MLFQ:
            if self.running_pid is not None:
                running = processes[self.running_pid]
                # Preempt if a higher-priority queue is non-empty
                for lvl in range(running.queue_level):
                    if self.mlfq_queues[lvl]:
                        self.running_pid = None
                        self.enqueue_ready(running, reset_to_top=False)
                        break
                else:
                    return running

            for lvl in range(len(self.mlfq_queues)):
                if self.mlfq_queues[lvl]:
                    pid = self.mlfq_queues[lvl].pop(0)
                    pcb = processes[pid]
                    pcb.state = ProcessState.RUNNING
                    pcb.wait_age = 0
                    if pcb.metrics.start_tick is None:
                        pcb.metrics.start_tick = tick
                    self.running_pid = pid
                    return pcb
            return None

        def _dispatch(pid: int) -> PCB:
            self.ready_queue.remove(pid)
            pcb = processes[pid]
            pcb.state = ProcessState.RUNNING
            pcb.wait_age = 0
            if self.policy in self.NON_PREEMPTIVE:
                pcb.time_slice_remaining = 9999
            elif self.policy == SchedulerPolicy.RR:
                pcb.time_slice_remaining = self.quanta[0]
            if pcb.metrics.start_tick is None:
                pcb.metrics.start_tick = tick
            self.running_pid = pid
            return pcb

        def _remaining(pcb: PCB) -> int:
            return max(1, pcb.total_instructions - pcb.pc)

        # Non-preemptive policies: keep current running process until completion or block
        if self.policy in self.NON_PREEMPTIVE:
            if self.running_pid is not None:
                return processes[self.running_pid]
            if not self.ready_queue:
                return None
            if self.policy == SchedulerPolicy.FCFS:
                best_pid = self.ready_queue[0]
            elif self.policy == SchedulerPolicy.SJF:
                best_pid = min(self.ready_queue, key=lambda p: (_remaining(processes[p]), processes[p].pid))
            else:  # HRRN: R = 1 + wait / service
                def _rr_ratio(p: int) -> float:
                    pcb = processes[p]
                    return 1.0 + pcb.metrics.wait_ticks / float(_remaining(pcb))
                best_pid = max(self.ready_queue, key=lambda p: (_rr_ratio(p), -processes[p].pid))
            return _dispatch(best_pid)

        # Round Robin (q=2)
        if self.policy == SchedulerPolicy.RR:
            if self.running_pid is not None:
                return processes[self.running_pid]
            if not self.ready_queue:
                return None
            return _dispatch(self.ready_queue[0])

        # Preemptive SRTF (Shortest Remaining Time First)
        if self.policy == SchedulerPolicy.SRTF:
            if self.ready_queue:
                best_pid = min(self.ready_queue, key=lambda p: (_remaining(processes[p]), processes[p].pid))
                if self.running_pid is not None:
                    running = processes[self.running_pid]
                    if _remaining(processes[best_pid]) < _remaining(running):
                        self.running_pid = None
                        self.enqueue_ready(running, reset_to_top=False)
                    else:
                        return running
                return _dispatch(best_pid)
            if self.running_pid is not None:
                return processes[self.running_pid]
            return None

        # Preemptive Dynamic Priority
        if self.ready_queue:
            best_pid = max(self.ready_queue, key=lambda p: (processes[p].priority, -processes[p].pid))
            if self.running_pid is not None:
                running = processes[self.running_pid]
                if processes[best_pid].priority > running.priority:
                    self.running_pid = None
                    self.enqueue_ready(running, reset_to_top=False)
                else:
                    return running
            return _dispatch(best_pid)

        if self.running_pid is not None:
            return processes[self.running_pid]
        return None

    def snapshot(self) -> Dict[str, object]:
        return {
            "policy": self.policy.value,
            "running_pid": self.running_pid,
            "mlfq_queues": [list(q) for q in self.mlfq_queues],
            "ready_queue": list(self.ready_queue),
            "blocked_queue": list(self.blocked_queue),
            "terminated_queue": list(self.terminated_queue),
        }
