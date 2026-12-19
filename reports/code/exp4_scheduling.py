"""
实验 4：进程调度（MLFQ / EDF / LLF）与优先级倒置及优先级继承解决方案
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, List


@dataclass
class Task:
    tid: str
    arrival: int
    burst: int
    deadline: int
    remaining: int = 0
    start: int = -1
    finish: int = -1

    def __post_init__(self) -> None:
        self.remaining = self.burst


def simulate_mlfq(tasks_in: List[Task]) -> Dict[str, float]:
    tasks = [Task(t.tid, t.arrival, t.burst, t.deadline) for t in tasks_in]
    quanta = [2, 4, 8]
    queues: List[List[Task]] = [[], [], []]
    t = 0
    done = 0
    n = len(tasks)
    added = set()
    cur: Task | None = None
    cur_lvl = 0
    used_q = 0

    while done < n:
        for x in tasks:
            if x.arrival <= t and x.tid not in added:
                queues[0].append(x)
                added.add(x.tid)
        if cur is None:
            for lvl in range(3):
                if queues[lvl]:
                    cur = queues[lvl].pop(0)
                    cur_lvl = lvl
                    used_q = 0
                    break
        if cur is None:
            t += 1
            continue
        if cur.start == -1:
            cur.start = t
        cur.remaining -= 1
        used_q += 1
        t += 1
        if cur.remaining == 0:
            cur.finish = t
            done += 1
            cur = None
        elif used_q >= quanta[cur_lvl]:
            queues[min(2, cur_lvl + 1)].append(cur)
            cur = None

    return _metrics("MLFQ", tasks)


def simulate_rt(tasks_in: List[Task], policy: str) -> Dict[str, float]:
    tasks = [Task(t.tid, t.arrival, t.burst, t.deadline) for t in tasks_in]
    t = 0
    done = 0
    n = len(tasks)
    while done < n:
        ready = [x for x in tasks if x.arrival <= t and x.remaining > 0]
        if not ready:
            t += 1
            continue
        if policy == "EDF":
            cur = min(ready, key=lambda x: (x.deadline, x.tid))
        else:  # LLF: laxity = deadline - t - remaining
            cur = min(ready, key=lambda x: (x.deadline - t - x.remaining, x.deadline, x.tid))
        if cur.start == -1:
            cur.start = t
        cur.remaining -= 1
        t += 1
        if cur.remaining == 0:
            cur.finish = t
            done += 1
    return _metrics(policy, tasks)


def _metrics(name: str, tasks: List[Task]) -> Dict[str, float]:
    n = len(tasks)
    avg_turn = sum(x.finish - x.arrival for x in tasks) / n
    avg_resp = sum(x.start - x.arrival for x in tasks) / n
    met = sum(1 for x in tasks if x.finish <= x.deadline) / n * 100.0
    print(f"[{name:4s}] 平均周转={avg_turn:.2f} | 平均响应={avg_resp:.2f} | 截止期满足率={met:.1f}%")
    return {"name": name, "avg_turn": avg_turn, "avg_resp": avg_resp, "met_rate": met}


def simulate_priority_inversion(use_inheritance: bool) -> int:
    """
    经典三任务场景：
    - L (低优先级=1) 在 t=0 获取互斥锁 M，需临界区执行 4 ticks
    - H (高优先级=10) 在 t=1 到达，需互斥锁 M，临界区 2 ticks
    - M (中优先级=5) 在 t=2 到达，无需锁，纯 CPU 计算 5 ticks
    """
    l_rem, h_rem, m_rem = 4, 2, 5
    l_prio = 1
    h_waiting_ticks = 0
    trace = []

    for t in range(12):
        # 检查 H 是否到达并等待 L 持有的锁
        h_arrived = t >= 1 and h_rem > 0
        m_arrived = t >= 2 and m_rem > 0
        if h_arrived and l_rem > 0:
            if use_inheritance:
                l_prio = 10  # 优先级继承：L 临时继承 H 的优先级 10
            h_waiting_ticks += 1

        # 决定本 tick 运行谁
        if l_rem > 0:
            if m_arrived and 5 > l_prio:
                m_rem -= 1
                trace.append("M")
            else:
                l_rem -= 1
                trace.append("L")
                if l_rem == 0:
                    l_prio = 1  # 释放锁，恢复原优先级
        elif h_arrived:
            h_rem -= 1
            trace.append("H")
        elif m_arrived:
            m_rem -= 1
            trace.append("M")

    mode = "优先级继承(PIP)" if use_inheritance else "无保护(优先级倒置)"
    print(f"[{mode}] 调度甘特图: {''.join(trace)} | 高优先级 H 总阻塞时长 = {h_waiting_ticks} ticks")
    return h_waiting_ticks


if __name__ == "__main__":
    print("=== 任务 1：MLFQ / EDF / LLF 调度算法对比 ===")
    workload = [
        Task("T1", arrival=0, burst=4, deadline=9),
        Task("T2", arrival=1, burst=3, deadline=6),
        Task("T3", arrival=2, burst=5, deadline=14),
        Task("T4", arrival=3, burst=2, deadline=8),
        Task("T5", arrival=4, burst=4, deadline=18),
    ]
    simulate_mlfq(workload)
    simulate_rt(workload, "EDF")
    simulate_rt(workload, "LLF")

    print("\n=== 任务 2：优先级倒置模拟与优先级继承解决 ===")
    w_bad = simulate_priority_inversion(use_inheritance=False)
    w_ok = simulate_priority_inversion(use_inheritance=True)
    print(f"结论：启用优先级继承后，H 的阻塞时间从 {w_bad} ticks 降至 {w_ok} ticks，彻底消除中优先级 M 的插队倒置！")
