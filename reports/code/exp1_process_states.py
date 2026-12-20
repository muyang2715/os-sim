"""
实验 1：进程的状态转换（含挂起状态的七状态模型）
南京信息工程大学 操作系统实验
"""
from __future__ import annotations

import sys
from dataclasses import dataclass, field
from enum import Enum
from typing import Dict, List


class ProcState(str, Enum):
    NEW = "创建(New)"
    READY_ACTIVE = "活动就绪(Ready-Active)"
    READY_SUSPEND = "静止就绪(Ready-Suspend)"
    RUNNING = "执行(Running)"
    BLOCKED_ACTIVE = "活动阻塞(Blocked-Active)"
    BLOCKED_SUSPEND = "静止阻塞(Blocked-Suspend)"
    TERMINATED = "终止(Terminated)"


VALID_TRANSITIONS = {
    (ProcState.NEW, ProcState.READY_ACTIVE): "许可(内存充足)",
    (ProcState.NEW, ProcState.READY_SUSPEND): "许可(内存紧张直接外存挂起)",
    (ProcState.READY_ACTIVE, ProcState.RUNNING): "调度分派(Dispatch)",
    (ProcState.RUNNING, ProcState.READY_ACTIVE): "时间片用完/被抢占",
    (ProcState.RUNNING, ProcState.BLOCKED_ACTIVE): "请求 I/O 或等待事件",
    (ProcState.RUNNING, ProcState.READY_SUSPEND): "运行态被直接挂起",
    (ProcState.RUNNING, ProcState.TERMINATED): "执行完毕/释放",
    (ProcState.BLOCKED_ACTIVE, ProcState.READY_ACTIVE): "I/O 完成/事件发生",
    (ProcState.READY_ACTIVE, ProcState.READY_SUSPEND): "内存紧张 -> 挂起(换出到外存)",
    (ProcState.READY_SUSPEND, ProcState.READY_ACTIVE): "内存充足 -> 激活(换入到内存)",
    (ProcState.BLOCKED_ACTIVE, ProcState.BLOCKED_SUSPEND): "内存紧张 -> 挂起阻塞进程",
    (ProcState.BLOCKED_SUSPEND, ProcState.BLOCKED_ACTIVE): "内存充足 -> 激活阻塞进程",
    (ProcState.BLOCKED_SUSPEND, ProcState.READY_SUSPEND): "静止阻塞中 I/O 完成 -> 静止就绪",
}


@dataclass
class PCB:
    pid: int
    name: str
    priority: int
    mem_mb: int
    state: ProcState = ProcState.NEW
    history: List[str] = field(default_factory=list)

    def __post_init__(self) -> None:
        self.history.append(self.state.value)


class ProcessStateManager:
    def __init__(self, mem_limit_mb: int = 512) -> None:
        self.mem_limit_mb = mem_limit_mb
        self.procs: Dict[int, PCB] = {}
        self.next_pid = 1
        self.logs: List[str] = []

    def used_mem_mb(self) -> int:
        in_mem = {ProcState.READY_ACTIVE, ProcState.RUNNING, ProcState.BLOCKED_ACTIVE}
        return sum(p.mem_mb for p in self.procs.values() if p.state in in_mem)

    def create_process(self, name: str, priority: int = 5, mem_mb: int = 128) -> PCB:
        pcb = PCB(pid=self.next_pid, name=name, priority=priority, mem_mb=mem_mb)
        self.procs[pcb.pid] = pcb
        self.next_pid += 1
        self._log(f"创建进程 P{pcb.pid}({pcb.name}), 优先级={priority}, 需内存={mem_mb}MB")
        if self.used_mem_mb() + mem_mb <= self.mem_limit_mb:
            self.transition(pcb.pid, ProcState.READY_ACTIVE)
        else:
            self.transition(pcb.pid, ProcState.READY_SUSPEND)
        return pcb

    def transition(self, pid: int, target: ProcState) -> bool:
        pcb = self.procs.get(pid)
        if not pcb:
            return False
        key = (pcb.state, target)
        if key not in VALID_TRANSITIONS:
            self._log(f"[拒绝] 非法转换: P{pid} {pcb.state.value} -> {target.value}")
            return False
        if target == ProcState.RUNNING:
            for other in self.procs.values():
                if other.state == ProcState.RUNNING and other.pid != pid:
                    other.state = ProcState.READY_ACTIVE
                    other.history.append(other.state.value)
                    self._log(f"抢占: P{other.pid}({other.name}) 执行 -> 活动就绪")
        reason = VALID_TRANSITIONS[key]
        old = pcb.state
        pcb.state = target
        pcb.history.append(target.value)
        self._log(f"P{pid}({pcb.name}): {old.value} -> {target.value}  [{reason}]")
        return True

    def simulate_memory_pressure(self) -> None:
        self._log(f"=== 触发内存紧张 (当前占用 {self.used_mem_mb()}/{self.mem_limit_mb}MB) ===")
        # 优先挂起活动阻塞进程，再挂起低优先级活动就绪进程
        for p in sorted(self.procs.values(), key=lambda x: (x.state != ProcState.BLOCKED_ACTIVE, x.priority)):
            if p.state == ProcState.BLOCKED_ACTIVE:
                self.transition(p.pid, ProcState.BLOCKED_SUSPEND)
            elif p.state == ProcState.READY_ACTIVE and self.used_mem_mb() > self.mem_limit_mb * 0.5:
                self.transition(p.pid, ProcState.READY_SUSPEND)

    def simulate_memory_recovery(self) -> None:
        self._log(f"=== 内存恢复充足 (当前占用 {self.used_mem_mb()}/{self.mem_limit_mb}MB) ===")
        for p in sorted(self.procs.values(), key=lambda x: -x.priority):
            if p.state == ProcState.READY_SUSPEND and self.used_mem_mb() + p.mem_mb <= self.mem_limit_mb:
                self.transition(p.pid, ProcState.READY_ACTIVE)
            elif p.state == ProcState.BLOCKED_SUSPEND and self.used_mem_mb() + p.mem_mb <= self.mem_limit_mb:
                self.transition(p.pid, ProcState.BLOCKED_ACTIVE)

    def display(self) -> str:
        lines = [f"当前内存占用: {self.used_mem_mb()}/{self.mem_limit_mb} MB"]
        lines.append(f"{'PID':<5}{'进程名':<14}{'优先级':<8}{'内存(MB)':<10}{'当前状态'}")
        lines.append("-" * 64)
        for p in self.procs.values():
            lines.append(f"P{p.pid:<4}{p.name:<14}{p.priority:<8}{p.mem_mb:<10}{p.state.value}")
        return "\n".join(lines)

    def _log(self, msg: str) -> None:
        self.logs.append(msg)
        print(msg)


def run_auto_demo() -> None:
    mgr = ProcessStateManager(mem_limit_mb=512)
    p1 = mgr.create_process("WebServer", priority=8, mem_mb=192)
    p2 = mgr.create_process("Compiler", priority=6, mem_mb=192)
    p3 = mgr.create_process("BackupJob", priority=3, mem_mb=192)  # 超出 512MB -> 直接静止就绪
    print("\n" + mgr.display() + "\n")

    mgr.transition(p1.pid, ProcState.RUNNING)
    mgr.transition(p1.pid, ProcState.BLOCKED_ACTIVE)  # P1 请求 I/O
    mgr.transition(p2.pid, ProcState.RUNNING)
    mgr.simulate_memory_pressure()  # P1(活动阻塞)->静止阻塞
    mgr.transition(p1.pid, ProcState.READY_SUSPEND)  # 静止阻塞中 I/O 完成 -> 静止就绪
    mgr.transition(p2.pid, ProcState.TERMINATED)  # P2 释放内存
    mgr.simulate_memory_recovery()  # 激活 P1、P3
    mgr.transition(p1.pid, ProcState.RUNNING)
    mgr.transition(p1.pid, ProcState.TERMINATED)
    print("\n" + mgr.display())


def interactive_cli() -> None:
    mgr = ProcessStateManager(mem_limit_mb=512)
    states = list(ProcState)
    while True:
        print("\n========== 进程七状态转换模拟系统 ==========")
        print("1. 创建新进程            2. 显示所有进程状态")
        print("3. 手动触发状态转换      4. 模拟内存紧张(挂起)")
        print("5. 模拟内存充足(激活)    6. 自动模拟状态转换序列")
        print("0. 退出程序")
        try:
            choice = input("请选择操作 [0-6]: ").strip()
        except EOFError:
            break
        if choice == "0":
            print("已退出进程状态模拟系统。")
            break
        elif choice == "1":
            name = input("输入进程名 (默认 Task): ").strip() or f"Task{mgr.next_pid}"
            prio = int(input("输入优先级 1~10 (默认 5): ").strip() or "5")
            mem = int(input("输入内存需求 MB (默认 128): ").strip() or "128")
            mgr.create_process(name, prio, mem)
        elif choice == "2":
            print("\n" + mgr.display())
        elif choice == "3":
            if not mgr.procs:
                print("当前无进程，请先创建进程。")
                continue
            print("\n" + mgr.display())
            pid = int(input("输入目标进程 PID (数字): ").strip())
            for idx, st in enumerate(states, 1):
                print(f"  {idx}. {st.value}")
            sel = int(input("选择目标状态编号 [1-7]: ").strip())
            if 1 <= sel <= len(states):
                mgr.transition(pid, states[sel - 1])
        elif choice == "4":
            mgr.simulate_memory_pressure()
        elif choice == "5":
            mgr.simulate_memory_recovery()
        elif choice == "6":
            run_auto_demo()
        else:
            print("无效选项，请输入 0~6。")


if __name__ == "__main__":
    if "--auto" in sys.argv:
        run_auto_demo()
    else:
        interactive_cli()
