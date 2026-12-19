"""
实验 2：进程同步（多进程互斥 + 9 进程前趋图同步）
前趋图严格遵循实验指导书：
P1->P2, P1->P3, P1->P4, P2->P5, P3->P5, P4->P6, P4->P7, P5->P8, P6->P8, P8->P9, P7->P9
"""
from __future__ import annotations

import threading
import time
from typing import Dict, List


def task1_mutex_demo() -> None:
    print("=== 任务 1：信号量实现多进程互斥 ===")
    shared_without_lock = 0
    shared_with_lock = 0
    mutex = threading.Semaphore(1)

    def worker_unsafe() -> None:
        nonlocal shared_without_lock
        for _ in range(200):
            tmp = shared_without_lock
            time.sleep(0.0001)  # 模拟临界区切换窗口
            shared_without_lock = tmp + 1

    def worker_safe() -> None:
        nonlocal shared_with_lock
        for _ in range(200):
            mutex.acquire()  # P(mutex)
            tmp = shared_with_lock
            time.sleep(0.0001)
            shared_with_lock = tmp + 1
            mutex.release()  # V(mutex)

    ts1 = [threading.Thread(target=worker_unsafe) for _ in range(5)]
    for t in ts1:
        t.start()
    for t in ts1:
        t.join()

    ts2 = [threading.Thread(target=worker_safe) for _ in range(5)]
    for t in ts2:
        t.start()
    for t in ts2:
        t.join()

    print(f"预期结果: 1000")
    print(f"无互斥保护结果: {shared_without_lock} (发生严重竞态丢写)")
    print(f"信号量 mutex=1 保护结果: {shared_with_lock} (严格一致)\n")


def task2_precedence_graph() -> None:
    print("=== 任务 2：9 节点前趋图信号量同步 ===")
    edges = [
        ("P1", "P2"), ("P1", "P3"), ("P1", "P4"),
        ("P2", "P5"), ("P3", "P5"),
        ("P4", "P6"), ("P4", "P7"),
        ("P5", "P8"), ("P6", "P8"),
        ("P8", "P9"), ("P7", "P9"),
    ]
    sems: Dict[str, threading.Semaphore] = {f"{u}_{v}": threading.Semaphore(0) for u, v in edges}
    preds: Dict[str, List[str]] = {f"P{i}": [] for i in range(1, 10)}
    succs: Dict[str, List[str]] = {f"P{i}": [] for i in range(1, 10)}
    for u, v in edges:
        preds[v].append(u)
        succs[u].append(v)

    order_lock = threading.Lock()
    exec_order: List[str] = []

    def run_node(name: str, work_ms: int) -> None:
        for p in preds[name]:
            sems[f"{p}_{name}"].acquire()  # P(S_p_name)
        time.sleep(work_ms / 1000.0)
        with order_lock:
            exec_order.append(name)
            p_str = ",".join(preds[name]) or "无"
            s_str = ",".join(succs[name]) or "无"
            print(f"[执行完成] {name} (已满足前驱: {p_str} -> 释放后继: {s_str})")
        for s in succs[name]:
            sems[f"{name}_{s}"].release()  # V(S_name_s)

    # 故意倒序启动线程，验证信号量严格强制拓扑偏序
    delays = {"P1": 30, "P2": 20, "P3": 40, "P4": 15, "P5": 20, "P6": 25, "P7": 35, "P8": 15, "P9": 10}
    threads = [threading.Thread(target=run_node, args=(f"P{i}", delays[f"P{i}"])) for i in range(9, 0, -1)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()

    pos = {name: idx for idx, name in enumerate(exec_order)}
    valid = all(pos[u] < pos[v] for u, v in edges)
    print(f"实际执行序列: {' -> '.join(exec_order)}")
    print(f"前趋约束校验 (共 {len(edges)} 条有向边): {'全部满足 ✓' if valid else '违反 ✗'}")


if __name__ == "__main__":
    task1_mutex_demo()
    task2_precedence_graph()
