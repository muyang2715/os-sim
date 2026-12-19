"""
实验 7：离散内存空间管理（分页地址转换 + 快表 TLB + 有效访问时间 EAT 分析）
"""
from __future__ import annotations

from collections import OrderedDict
from typing import Dict, List, Tuple


class PagingMMU:
    def __init__(self, page_size: int = 4096, tlb_capacity: int = 4, tlb_ns: float = 10.0, mem_ns: float = 100.0) -> None:
        self.page_size = page_size
        self.tlb_capacity = tlb_capacity
        self.tlb_ns = tlb_ns
        self.mem_ns = mem_ns
        self.page_table: Dict[int, int] = {}
        self.tlb: OrderedDict[int, int] = OrderedDict()
        self.accesses = 0
        self.tlb_hits = 0

    def map_page(self, vpn: int, pfn: int) -> None:
        self.page_table[vpn] = pfn

    def translate(self, vaddr: int) -> Tuple[int, bool]:
        self.accesses += 1
        vpn = vaddr // self.page_size
        offset = vaddr % self.page_size

        if self.tlb_capacity > 0 and vpn in self.tlb:
            self.tlb_hits += 1
            self.tlb.move_to_end(vpn)
            pfn = self.tlb[vpn]
            return pfn * self.page_size + offset, True

        pfn = self.page_table[vpn]
        if self.tlb_capacity > 0:
            if len(self.tlb) >= self.tlb_capacity:
                self.tlb.popitem(last=False)
            self.tlb[vpn] = pfn
        return pfn * self.page_size + offset, False

    def metrics(self) -> dict:
        hit_rate = self.tlb_hits / self.accesses if self.accesses else 0.0
        # EAT = h*(t_tlb + t_mem) + (1-h)*(t_tlb + 2*t_mem) (无TLB时为 2*t_mem)
        if self.tlb_capacity == 0:
            eat = 2.0 * self.mem_ns
        else:
            eat = hit_rate * (self.tlb_ns + self.mem_ns) + (1.0 - hit_rate) * (self.tlb_ns + 2.0 * self.mem_ns)
        return {
            "tlb_cap": self.tlb_capacity,
            "hit_rate_pct": round(hit_rate * 100.0, 2),
            "eat_ns": round(eat, 2),
        }


def run_demo() -> None:
    # 具有时间局部性的 32 次虚拟地址访问序列（覆盖 10 个不同页号）
    vpns = [0, 1, 2, 0, 1, 3, 0, 1, 2, 4, 5, 4, 5, 0, 1, 6, 7, 6, 7, 0, 1, 2, 3, 2, 3, 8, 9, 8, 0, 1, 2, 0]
    addrs = [v * 4096 + (i * 37) % 4096 for i, v in enumerate(vpns)]

    print("=== 地址转换示例 (TLB=4, 页大小=4KB) ===")
    demo_mmu = PagingMMU(page_size=4096, tlb_capacity=4)
    for v in range(10):
        demo_mmu.map_page(v, (v * 3 + 5) % 64)
    for va in addrs[:6]:
        pa, hit = demo_mmu.translate(va)
        print(f"  VA=0x{va:05X} (VPN={va//4096}, Off=0x{va%4096:03X}) -> PA=0x{pa:05X} | TLB={'命中' if hit else '未命中'}")

    print("\n=== 快表长度与命中率 / 有效访问时间 (EAT) 对比 ===")
    print(f"{'TLB容量':<10}{'TLB命中率(%)':<16}{'有效访问时间 EAT(ns)':<22}{'相对无TLB加速比'}")
    print("-" * 64)
    base_eat = 200.0
    for cap in (0, 2, 4, 8, 16):
        mmu = PagingMMU(page_size=4096, tlb_capacity=cap)
        for v in range(10):
            mmu.map_page(v, v + 10)
        for va in addrs:
            mmu.translate(va)
        m = mmu.metrics()
        speedup = base_eat / m["eat_ns"]
        print(f"{cap:<10}{m['hit_rate_pct']:<16.2f}{m['eat_ns']:<22.2f}{speedup:.2f}x")


if __name__ == "__main__":
    run_demo()
