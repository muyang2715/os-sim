"""
实验 5：银行家算法（安全请求允许、不安全请求拒绝、资源回收影响）
"""
from __future__ import annotations

import copy
from typing import List, Tuple


class BankerSystem:
    def __init__(self, avail: List[int], max_m: List[List[int]], alloc: List[List[int]]) -> None:
        self.avail = list(avail)
        self.max_m = copy.deepcopy(max_m)
        self.alloc = copy.deepcopy(alloc)
        self.n = len(max_m)
        self.m = len(avail)

    def need(self, i: int) -> List[int]:
        return [self.max_m[i][j] - self.alloc[i][j] for j in range(self.m)]

    def safety_check(self) -> Tuple[bool, List[int]]:
        work = list(self.avail)
        finish = [False] * self.n
        seq: List[int] = []
        for _ in range(self.n):
            found = -1
            for i in range(self.n):
                if not finish[i] and all(self.need(i)[j] <= work[j] for j in range(self.m)):
                    found = i
                    break
            if found == -1:
                return False, seq
            for j in range(self.m):
                work[j] += self.alloc[found][j]
            finish[found] = True
            seq.append(found)
        return True, seq

    def request(self, pid: int, req: List[int]) -> bool:
        need = self.need(pid)
        print(f"\n-> 进程 P{pid} 发起请求 Request={req} (Need={need}, Available={self.avail})")
        if any(req[j] > need[j] for j in range(self.m)):
            print("   [拒绝] 请求超过进程声明的最大需求 Need！")
            return False
        if any(req[j] > self.avail[j] for j in range(self.m)):
            print("   [阻塞] 系统可用资源 Available 不足，进程需等待。")
            return False

        # 试探分配
        for j in range(self.m):
            self.avail[j] -= req[j]
            self.alloc[pid][j] += req[j]

        safe, seq = self.safety_check()
        if safe:
            print(f"   [允许] 存在安全序列 <{', '.join('P'+str(x) for x in seq)}>，正式分配！新 Available={self.avail}")
            return True
        else:
            # 回滚
            for j in range(self.m):
                self.avail[j] += req[j]
                self.alloc[pid][j] -= req[j]
            print(f"   [拒绝并回滚] 试探分配后进入不安全状态！已撤销分配，恢复 Available={self.avail}")
            return False

    def release_process(self, pid: int) -> None:
        rel = list(self.alloc[pid])
        for j in range(self.m):
            self.avail[j] += rel[j]
            self.alloc[pid][j] = 0
            self.max_m[pid][j] = 0
        safe, seq = self.safety_check()
        print(f"\n-> 进程 P{pid} 执行完毕并回收资源 {rel} -> 新 Available={self.avail}")
        print(f"   当前系统安全={safe}, 安全序列=<{', '.join('P'+str(x) for x in seq)}>")


if __name__ == "__main__":
    bank = BankerSystem(
        avail=[3, 3, 2],
        max_m=[[7, 5, 3], [3, 2, 2], [9, 0, 2], [2, 2, 2], [4, 3, 3]],
        alloc=[[0, 1, 0], [2, 0, 0], [3, 0, 2], [2, 1, 1], [0, 0, 2]],
    )
    ok0, seq0 = bank.safety_check()
    print(f"初始安全性检查: safe={ok0}, 安全序列=<{', '.join('P'+str(x) for x in seq0)}>")

    # 1. 安全请求：P1 请求 (1, 0, 2) -> 允许
    bank.request(1, [1, 0, 2])
    # 2. 不安全请求：P0 请求 (0, 2, 0) -> 试探后 Available=(2,1,0) 无进程满足 Need<=Work -> 拒绝并回滚
    bank.request(0, [0, 2, 0])
    # 3. 资源回收：P1 完成并释放全部资源后，再次检查 P0 请求 (0, 2, 0) -> 允许！
    bank.release_process(1)
    bank.request(0, [0, 2, 0])
