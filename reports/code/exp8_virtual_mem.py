"""
实验 8：虚拟内存管理（请求分页 + OPT / FIFO / LRU / Clock 页面置换 + 帧数与页大小影响）
"""
from __future__ import annotations

from typing import Dict, List, Tuple


def sim_opt(seq: List[int], frames: int) -> Tuple[int, int]:
    mem: List[int] = []
    faults = repl = 0
    for idx, p in enumerate(seq):
        if p in mem:
            continue
        faults += 1
        if len(mem) < frames:
            mem.append(p)
        else:
            repl += 1
            future = seq[idx + 1 :]
            victim = max(mem, key=lambda x: future.index(x) if x in future else 10**9)
            mem[mem.index(victim)] = p
    return faults, repl


def sim_fifo(seq: List[int], frames: int) -> Tuple[int, int]:
    mem: List[int] = []
    faults = repl = ptr = 0
    for p in seq:
        if p in mem:
            continue
        faults += 1
        if len(mem) < frames:
            mem.append(p)
        else:
            repl += 1
            mem[ptr] = p
            ptr = (ptr + 1) % frames
    return faults, repl


def sim_lru(seq: List[int], frames: int) -> Tuple[int, int]:
    mem: List[int] = []
    last_used: Dict[int, int] = {}
    faults = repl = 0
    for t, p in enumerate(seq):
        if p in mem:
            last_used[p] = t
            continue
        faults += 1
        if len(mem) < frames:
            mem.append(p)
        else:
            repl += 1
            victim = min(mem, key=lambda x: last_used[x])
            mem[mem.index(victim)] = p
        last_used[p] = t
    return faults, repl


def sim_clock(seq: List[int], frames: int) -> Tuple[int, int]:
    mem: List[int] = []
    ref: List[int] = []
    faults = repl = hand = 0
    for p in seq:
        if p in mem:
            ref[mem.index(p)] = 1
            continue
        faults += 1
        if len(mem) < frames:
            mem.append(p)
            ref.append(1)
        else:
            repl += 1
            while ref[hand] == 1:
                ref[hand] = 0
                hand = (hand + 1) % frames
            mem[hand] = p
            ref[hand] = 1
            hand = (hand + 1) % frames
    return faults, repl


def run_experiments() -> None:
    # 20 次经典访问序列（含局部性与循环）
    seq = [7, 0, 1, 2, 0, 3, 0, 4, 2, 3, 0, 3, 2, 1, 2, 0, 1, 7, 0, 1]
    print("=== 1. 四大页面置换算法缺页率对比 (物理帧数=3, 序列长度=20) ===")
    for name, fn in [("OPT", sim_opt), ("FIFO", sim_fifo), ("LRU", sim_lru), ("Clock", sim_clock)]:
        f, r = fn(seq, 3)
        print(f"  {name:<6}: 缺页={f:2d} 次 | 置换={r:2d} 次 | 缺页率={f/len(seq)*100:5.1f}%")

    print("\n=== 2. 物理帧数 (3~6) 对各算法缺页次数的影响 ===")
    print(f"{'帧数':<6}{'OPT':<8}{'FIFO':<8}{'LRU':<8}{'Clock':<8}")
    for fr in (3, 4, 5, 6):
        print(
            f"{fr:<6}{sim_opt(seq, fr)[0]:<8}{sim_fifo(seq, fr)[0]:<8}"
            f"{sim_lru(seq, fr)[0]:<8}{sim_clock(seq, fr)[0]:<8}"
        )

    print("\n=== 3. FIFO Belady 异常验证 (序列 1,2,3,4,1,2,5,1,2,3,4,5) ===")
    belady = [1, 2, 3, 4, 1, 2, 5, 1, 2, 3, 4, 5]
    print(f"  FIFO 3 帧缺页: {sim_fifo(belady, 3)[0]} 次 | FIFO 4 帧缺页: {sim_fifo(belady, 4)[0]} 次 (帧数增加反而缺页增多！)")
    print(f"  LRU  3 帧缺页: {sim_lru(belady, 3)[0]} 次 | LRU  4 帧缺页: {sim_lru(belady, 4)[0]} 次 (堆栈算法无 Belady 异常)")


if __name__ == "__main__":
    run_experiments()
