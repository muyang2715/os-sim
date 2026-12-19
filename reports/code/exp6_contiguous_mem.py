"""
实验 6：连续内存空间管理（FF / NF / BF / WF 分配策略 + 内存回收合并 + 碎片分析）
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import List, Optional


@dataclass
class Partition:
    start: int
    size: int
    job: Optional[str] = None  # None 表示空闲分区


class ContiguousMemoryManager:
    def __init__(self, total_kb: int = 512, policy: str = "FF") -> None:
        self.total_kb = total_kb
        self.policy = policy
        self.parts: List[Partition] = [Partition(0, total_kb, None)]
        self.nf_cursor = 0

    def allocate(self, job: str, req_kb: int) -> bool:
        free_indices = [i for i, p in enumerate(self.parts) if p.job is None and p.size >= req_kb]
        if not free_indices:
            return False

        if self.policy == "FF":
            idx = free_indices[0]
        elif self.policy == "NF":
            after = [i for i in free_indices if i >= self.nf_cursor]
            idx = after[0] if after else free_indices[0]
            self.nf_cursor = idx
        elif self.policy == "BF":
            idx = min(free_indices, key=lambda i: self.parts[i].size)
        elif self.policy == "WF":
            idx = max(free_indices, key=lambda i: self.parts[i].size)
        else:
            raise ValueError(self.policy)

        p = self.parts[idx]
        alloc_part = Partition(p.start, req_kb, job)
        if p.size == req_kb:
            self.parts[idx] = alloc_part
        else:
            rem = Partition(p.start + req_kb, p.size - req_kb, None)
            self.parts[idx : idx + 1] = [alloc_part, rem]
        return True

    def free(self, job: str) -> bool:
        found = False
        for p in self.parts:
            if p.job == job:
                p.job = None
                found = True
        if not found:
            return False
        # 合并相邻空闲分区（四种邻接情况统一归并）
        merged: List[Partition] = []
        for cur in self.parts:
            if merged and merged[-1].job is None and cur.job is None:
                merged[-1].size += cur.size
            else:
                merged.append(cur)
        self.parts = merged
        self.nf_cursor = min(self.nf_cursor, len(self.parts) - 1)
        return True

    def stats(self) -> dict:
        free_list = [p.size for p in self.parts if p.job is None]
        total_free = sum(free_list)
        max_free = max(free_list) if free_list else 0
        tiny = sum(1 for s in free_list if s < 32)
        ext_frag_ratio = (1.0 - max_free / total_free) * 100.0 if total_free > 0 else 0.0
        return {
            "policy": self.policy,
            "free_blocks": len(free_list),
            "total_free_kb": total_free,
            "max_free_kb": max_free,
            "tiny_holes": tiny,
            "ext_frag_pct": round(ext_frag_ratio, 1),
        }


def run_benchmark() -> None:
    ops = [
        ("alloc", "J1", 96), ("alloc", "J2", 64), ("alloc", "J3", 128), ("alloc", "J4", 80),
        ("free", "J2", 0), ("free", "J4", 0),
        ("alloc", "J5", 48), ("alloc", "J6", 70), ("alloc", "J7", 36),
        ("free", "J1", 0), ("alloc", "J8", 52), ("alloc", "J9", 40),
    ]
    print(f"{'算法':<6}{'成功数':<8}{'空闲块数':<10}{'总空闲(KB)':<12}{'最大连续块':<12}{'微小碎片(<32K)':<14}{'外部碎片率(%)'}")
    print("-" * 74)
    for policy in ("FF", "NF", "BF", "WF"):
        mgr = ContiguousMemoryManager(512, policy)
        ok_cnt = 0
        for kind, job, sz in ops:
            if kind == "alloc":
                ok_cnt += int(mgr.allocate(job, sz))
            else:
                mgr.free(job)
        st = mgr.stats()
        print(
            f"{policy:<6}{ok_cnt:<8}{st['free_blocks']:<10}{st['total_free_kb']:<12}"
            f"{st['max_free_kb']:<12}{st['tiny_holes']:<14}{st['ext_frag_pct']:.1f}%"
        )


if __name__ == "__main__":
    run_benchmark()
