#!/usr/bin/env python3
"""
MuyokOS / OS-Sim 纯命令行 ANSI 动画演示器（零第三方依赖）
支持实验 1 ~ 实验 8 的终端实时动态可视化，适用于 macOS / Linux / Windows 及 MuyokOS Web 终端。

用法：
  python3 os_cli_demo.py            # 打开交互菜单选择实验
  python3 os_cli_demo.py --exp 1    # 直接播放实验 1 动画（1~8）
  python3 os_cli_demo.py --exp 8 --speed 1.5
"""

from __future__ import annotations

import argparse
import sys
import time
from typing import Dict, List, Optional, Tuple

# ANSI 转义码
RST = "\033[0m"
BOLD = "\033[1m"
DIM = "\033[2m"
RED = "\033[31m"
GRN = "\033[32m"
YLW = "\033[33m"
BLU = "\033[34m"
MAG = "\033[35m"
CYN = "\033[36m"
WHT = "\033[97m"
BG_BLU = "\033[44m"
BG_GRN = "\033[42m"
BG_RED = "\033[41m"
BG_YLW = "\033[43m"

HIDE_CURSOR = "\033[?25l"
SHOW_CURSOR = "\033[?25h"
CLEAR_ALL = "\033[2J\033[H"
HOME = "\033[H"


def draw_frame(lines: List[str], delay: float, speed: float = 1.0, first: bool = False) -> None:
    """无闪烁刷帧：首帧清屏，后续仅光标归位并清除行尾残留。"""
    prefix = CLEAR_ALL if first else HOME
    out = prefix + "\n".join(line + "\033[K" for line in lines) + "\n\033[J"
    sys.stdout.write(out)
    sys.stdout.flush()
    if delay > 0:
        time.sleep(max(0.02, delay / max(0.2, speed)))


def bar(ratio: float, width: int = 30, color: str = CYN) -> str:
    r = max(0.0, min(1.0, ratio))
    filled = int(round(r * width))
    return f"{color}{'█' * filled}{DIM}{'░' * (width - filled)}{RST}"


def header(title: str, subtitle: str) -> List[str]:
    return [
        f"{BOLD}{CYN}╭──────────────────────────────────────────────────────────────────────╮{RST}",
        f"{BOLD}{CYN}│{RST} {BOLD}{WHT}{title}{RST}",
        f"{BOLD}{CYN}│{RST} {DIM}{subtitle}{RST}",
        f"{BOLD}{CYN}╰──────────────────────────────────────────────────────────────────────╯{RST}",
    ]


# ============================================================================
# 实验 1：进程七状态与挂起（512MB 物理内存水位）
# ============================================================================
def demo_exp1(speed: float) -> None:
    procs: Dict[str, Dict[str, object]] = {}
    steps = [
        ("创建 P1 (160MB)", "P1", "活动就绪", 160, "内存充足 → 直接进入活动就绪"),
        ("创建 P2 (180MB)", "P2", "活动就绪", 180, "内存充足 → 进入活动就绪"),
        ("调度 P1 上 CPU", "P1", "执行", 160, "活动就绪 ──[调度]──► 执行"),
        ("创建 P3 (160MB)", "P3", "活动就绪", 160, "累计 500MB/512MB，内存接近上限"),
        ("创建 P4 (120MB)", "P4", "静止就绪", 120, "物理内存不足 → 创建直接转入静止就绪(外存)"),
        ("P1 发起磁盘 I/O", "P1", "活动阻塞", 160, "执行 ──[请求I/O]──► 活动阻塞"),
        ("调度 P2 上 CPU", "P2", "执行", 180, "活动就绪 ──[调度]──► 执行"),
        ("触发内存紧张：挂起 P1", "P1", "静止阻塞", 160, "活动阻塞 ──[挂起换出]──► 静止阻塞，释放 160MB"),
        ("内存恢复：激活 P4", "P4", "活动就绪", 120, "静止就绪 ──[激活换入]──► 活动就绪，占 120MB"),
        ("P1 I/O 完成（仍在外存）", "P1", "静止就绪", 160, "静止阻塞 ──[事件出现]──► 静止就绪"),
        ("P2 运行完毕释放", "P2", "终止", 0, "执行 ──[释放]──► 终止，归还 180MB 内存"),
        ("激活 P1 回内存", "P1", "活动就绪", 160, "静止就绪 ──[激活换入]──► 活动就绪"),
    ]
    state_order = ["创建", "活动就绪", "静止就绪", "执行", "活动阻塞", "静止阻塞", "终止"]
    state_color = {
        "创建": CYN, "活动就绪": BLU, "静止就绪": YLW,
        "执行": GRN, "活动阻塞": MAG, "静止阻塞": RED, "终止": DIM,
    }

    for idx, (action, pid, new_st, mem, note) in enumerate(steps):
        procs[pid] = {"state": new_st, "mem": mem}
        used_mem = sum(
            int(p["mem"]) for p in procs.values()
            if p["state"] in ("活动就绪", "执行", "活动阻塞")
        )
        m_ratio = used_mem / 512.0
        m_col = RED if m_ratio > 0.85 else (YLW if m_ratio > 0.65 else GRN)

        buckets: Dict[str, List[str]] = {s: [] for s in state_order}
        for k, v in procs.items():
            buckets[str(v["state"])].append(k)

        def box(st: str) -> str:
            items = ",".join(buckets[st]) or "--"
            col = state_color[st]
            hl = BOLD if st == new_st else ""
            return f"{hl}{col}[{st}: {items:<8}]{RST}"

        lines = header(
            "实验 1 · 进程七状态模型与挂起/激活实时动画",
            f"步骤 {idx + 1}/{len(steps)} · 物理内存上限 512 MB · 当前动作：{action}",
        )
        lines += [
            "",
            f"  物理内存水位：{bar(m_ratio, 36, m_col)}  {BOLD}{used_mem:>3} / 512 MB{RST} ({int(m_ratio*100)}%)",
            "",
            f"  {box('创建')} ──► {box('活动就绪')} ◄──► {box('执行')} ──► {box('终止')}",
            f"                        │ ▲              │",
            f"                   挂起 │ │ 激活         │ 请求I/O",
            f"                        ▼ │              ▼",
            f"                  {box('静止就绪')} ◄──── {box('活动阻塞')}",
            f"                        ▲                │ ▲",
            f"                  事件  │           挂起 │ │ 激活",
            f"                        └────────── {box('静止阻塞')}",
            "",
            f"  {BOLD}触发转换：{RST}{CYN}{note}{RST}",
            "",
            f"  {DIM}PID   状态        占用内存   所在介质{RST}",
            f"  {DIM}──────────────────────────────────────────────{RST}",
        ]
        for k, v in sorted(procs.items()):
            st = str(v["state"])
            loc = "外存 Swap" if "静止" in st else ("已释放" if st == "终止" else "物理内存")
            mark = f"{CYN}◀{RST}" if k == pid else " "
            lines.append(f"  {k:<5} {state_color[st]}{st:<10}{RST}  {int(v['mem']):>4} MB    {loc} {mark}")

        draw_frame(lines, 1.05, speed, first=(idx == 0))


# ============================================================================
# 实验 2：进程同步（无锁竞态 vs Mutex + 生产者-消费者环形缓冲）
# ============================================================================
def demo_exp2(speed: float) -> None:
    buf: List[str] = ["·"] * 8
    in_p, out_p = 0, 0
    empty, full = 8, 0
    unsafe_cnt, safe_cnt = 0, 0
    ops = [
        ("P", "D1", 100, 82), ("P", "D2", 200, 165), ("P", "D3", 300, 241),
        ("C", "",   400, 319), ("P", "D4", 500, 398), ("P", "D5", 600, 472),
        ("C", "",   700, 540), ("C", "",   800, 615), ("P", "D6", 900, 691),
        ("C", "",  1000, 768),
    ]
    for idx, (op, val, s_val, u_val) in enumerate(ops):
        safe_cnt, unsafe_cnt = s_val, u_val
        if op == "P":
            buf[in_p] = val
            in_p = (in_p + 1) % 8
            empty -= 1
            full += 1
            ev = f"{GRN}生产者 P(empty), P(mutex) → 写入 {val} → V(mutex), V(full){RST}"
        else:
            got = buf[out_p]
            buf[out_p] = "·"
            out_p = (out_p + 1) % 8
            full -= 1
            empty += 1
            ev = f"{CYN}消费者 P(full), P(mutex) → 取出 {got} → V(mutex), V(empty){RST}"

        slots = " ".join(
            f"{BG_GRN}{WHT} {c} {RST}" if c != "·" else f"{DIM}[  ]{RST}"
            for c in buf
        )
        lines = header(
            "实验 2 · 进程同步（无锁竞态 vs Mutex & 环形缓冲区 PV 操作）",
            f"帧 {idx + 1}/{len(ops)} · 5 线程并发累加对比 + 8 槽位生产者-消费者模型",
        )
        lines += [
            "",
            f"  {BOLD}[1] 并发计数器竞态对比（目标 1000）{RST}",
            f"  无锁竞态：{bar(unsafe_cnt/1000, 32, RED)} {RED}{unsafe_cnt:>4}/1000{RST} (丢写 {safe_cnt-unsafe_cnt} 次)",
            f"  Mutex 锁：{bar(safe_cnt/1000, 32, GRN)} {GRN}{safe_cnt:>4}/1000{RST} (零丢失)",
            "",
            f"  {BOLD}[2] 生产者-消费者环形缓冲区（N=8）{RST}",
            f"  槽位：{slots}",
            f"  指针：in={in_p}  out={out_p}   |   信号量：empty={YLW}{empty}{RST}  full={GRN}{full}{RST}  mutex={CYN}1{RST}",
            "",
            f"  当前原语：{ev}",
        ]
        draw_frame(lines, 0.9, speed, first=(idx == 0))


# ============================================================================
# 实验 3：哲学家就餐问题（防死锁奇偶拿筷策略）
# ============================================================================
def demo_exp3(speed: float) -> None:
    meals = [0] * 5
    frames = [
        (["思考", "思考", "思考", "思考", "思考"], [0, 0, 0, 0, 0], "初始状态：5 位哲学家思考，5 根筷子全部空闲"),
        (["就餐", "思考", "就餐", "思考", "饥饿"], [1, 1, 1, 1, 0], "P0(偶:先左后右) 与 P2 同时拿双筷就餐，P4 等待 C0"),
        (["思考", "就餐", "思考", "就餐", "思考"], [0, 1, 1, 1, 1], "P0、P2 放下筷子；P1(奇:先右后左) 与 P3 并发就餐"),
        (["思考", "思考", "就餐", "思考", "就餐"], [1, 0, 1, 1, 1], "P4 顺利拿到 C4+C0 就餐，打破环路等待，无死锁"),
        (["就餐", "思考", "思考", "就餐", "思考"], [1, 1, 0, 1, 1], "P0 与 P3 并发就餐，所有哲学家均获得 CPU/资源机会"),
        (["思考", "就餐", "思考", "思考", "就餐"], [1, 1, 1, 0, 1], "P1 与 P4 并发就餐，系统持续推进无饥饿"),
    ]
    col_map = {"思考": DIM, "饥饿": YLW, "就餐": GRN}
    for idx, (st, forks, note) in enumerate(frames):
        for i, s in enumerate(st):
            if s == "就餐":
                meals[i] += 1
        f_txt = [f"{RED}●{RST}" if x else f"{DIM}○{RST}" for x in forks]
        p_txt = [f"{col_map[st[i]]}P{i}:{st[i]}{RST}" for i in range(5)]
        lines = header(
            "实验 3 · 经典同步问题：哲学家就餐（奇偶顺序拿筷防死锁）",
            f"轮次 {idx + 1}/{len(frames)} · ● 筷子占用  ○ 筷子空闲",
        )
        lines += [
            "",
            f"                       {p_txt[0]}",
            f"                  {f_txt[4]} C4         C0 {f_txt[0]}",
            f"            {p_txt[4]}               {p_txt[1]}",
            f"                  {f_txt[3]} C3         C1 {f_txt[1]}",
            f"               {p_txt[3]}     {f_txt[2]} C2     {p_txt[2]}",
            "",
            f"  {BOLD}累计就餐次数：{RST}" + "   ".join(f"P{i}={GRN}{meals[i]}{RST}" for i in range(5)),
            f"  {BOLD}调度说明：{RST}{CYN}{note}{RST}",
        ]
        draw_frame(lines, 1.1, speed, first=(idx == 0))


# ============================================================================
# 实验 4：实时调度与优先级倒置（无保护 vs PIP 优先级继承）
# ============================================================================
def demo_exp4(speed: float) -> None:
    # 无保护：L(0..2) -> H等锁, M抢占(2..7) -> L释放(7..8) -> H运行(8..10)  (H阻塞8 ticks)
    no_pip = ["L", "L", "M", "M", "M", "M", "M", "L", "H", "H"]
    # 开启 PIP：L(0..2) -> H请求锁, L继承H优先级防M抢占(2..3) -> H运行(3..5) -> M(5..10) (H阻塞仅3 ticks)
    with_pip = ["L", "L", "L*", "H", "H", "M", "M", "M", "M", "M"]

    def color_cell(c: str) -> str:
        if c == "H":
            return f"{BG_RED}{WHT} H {RST}"
        if c == "M":
            return f"{BG_YLW}{WHT} M {RST}"
        if c == "L*":
            return f"{BG_GRN}{WHT}L↑H{RST}"
        return f"{BG_BLU}{WHT} L {RST}"

    for t in range(1, len(no_pip) + 1):
        row1 = " ".join(color_cell(c) for c in no_pip[:t])
        row2 = " ".join(color_cell(c) for c in with_pip[:t])
        tick_hdr = " ".join(f"T{i:<2}" for i in range(t))
        note = (
            "t=2: 高优先级 H 请求 L 持有的互斥锁，无保护时被 M 抢占！" if t == 3
            else ("PIP 中 L 临时继承 H 优先级 (L↑H)，t=3 立即释放锁让 H 运行！" if t == 4
            else ("结果对比：无保护 H 阻塞 8 ticks vs 开启 PIP 仅阻塞 3 ticks（改善 62.5%）" if t == 10
            else f"正在推进仿真时钟至 Tick {t - 1} ..."))
        )
        lines = header(
            "实验 4 · 实时调度：优先级倒置与优先级继承协议 (PIP)",
            f"Tick 0 ~ {t - 1} · 任务优先级 H(高) > M(中) > L(低)，H 与 L 共享互斥锁",
        )
        lines += [
            "",
            f"  时间轴：  {DIM}{tick_hdr}{RST}",
            f"  无保护：  {row1}",
            f"  开启PIP： {row2}",
            "",
            f"  图例：{BG_RED}{WHT} H {RST} 高优先级  {BG_YLW}{WHT} M {RST} 中优先级  {BG_BLU}{WHT} L {RST} 低优先级  {BG_GRN}{WHT}L↑H{RST} L临时继承H",
            f"  {BOLD}实时解说：{RST}{CYN}{note}{RST}",
        ]
        draw_frame(lines, 0.7, speed, first=(t == 1))


# ============================================================================
# 实验 5：银行家算法安全序列动态推演
# ============================================================================
def demo_exp5(speed: float) -> None:
    alloc = [[0, 1, 0], [2, 0, 0], [3, 0, 2], [2, 1, 1], [0, 0, 2]]
    need  = [[7, 4, 3], [1, 2, 2], [6, 0, 0], [0, 1, 1], [4, 3, 1]]
    work  = [3, 3, 2]
    finish = [False] * 5
    seq: List[str] = []
    check_order = [0, 1, 2, 3, 4, 0, 2]

    for step, pid in enumerate(check_order):
        if finish[pid]:
            continue
        ok = all(need[pid][j] <= work[j] for j in range(3))
        if ok:
            finish[pid] = True
            for j in range(3):
                work[j] += alloc[pid][j]
            seq.append(f"P{pid}")
            msg = f"{GRN}P{pid} 满足 Need {need[pid]} ≤ Work → 分配并回收，新 Work = {work}{RST}"
        else:
            msg = f"{YLW}P{pid} 不满足 Need {need[pid]} > Work {work} → 跳过继续扫描{RST}"

        lines = header(
            "实验 5 · 银行家算法安全性检查动态推演",
            f"扫描步骤 {step + 1} · 当前可用资源向量 Work = {work}",
        )
        lines += [
            "",
            f"  {DIM}进程    Allocation     Need           Finish{RST}",
            f"  {DIM}──────────────────────────────────────────────{RST}",
        ]
        for i in range(5):
            cur = f"{CYN}▶{RST}" if i == pid else " "
            fst = f"{GRN}True ✓{RST}" if finish[i] else f"{DIM}False{RST}"
            lines.append(f"  {cur} P{i}    {str(alloc[i]):<14} {str(need[i]):<14} {fst}")
        lines += [
            "",
            f"  {BOLD}判定：{RST}{msg}",
            f"  {BOLD}当前安全序列：{RST}{GRN}<{' → '.join(seq) or '...'}>{RST}",
        ]
        draw_frame(lines, 1.0, speed, first=(step == 0))


# ============================================================================
# 实验 6：连续内存动态分区（首次适应 FF + 外部碎片紧凑）
# ============================================================================
def demo_exp6(speed: float) -> None:
    # 用 32 格表示 512KB（每格 16KB）
    stages = [
        (["·"] * 32, "初始状态：512KB 连续空闲分区"),
        (["A"]*8 + ["·"]*24, "分配作业 A (128KB) → 命中首块空闲区 [0..128K]"),
        (["A"]*8 + ["B"]*6 + ["·"]*18, "分配作业 B (96KB) → 紧随 A 后 [128K..224K]"),
        (["A"]*8 + ["B"]*6 + ["C"]*10 + ["·"]*8, "分配作业 C (160KB) → [224K..384K]"),
        (["A"]*8 + ["·"]*6 + ["C"]*10 + ["·"]*8, "回收作业 B (96KB) → 产生 96KB + 128KB 两块不连续外部碎片"),
        (["A"]*8 + ["·"]*6 + ["C"]*10 + ["·"]*8, "作业 D 申请 192KB → 总空闲 224KB 但单块不足，FF 分配失败！"),
        (["A"]*8 + ["C"]*10 + ["·"]*14, "执行内存紧凑 (Compaction) → 合并为 224KB 连续空闲区"),
        (["A"]*8 + ["C"]*10 + ["D"]*12 + ["·"]*2, "再次分配作业 D (192KB) → 分配成功！剩余 32KB"),
    ]
    cmap = {"A": BG_BLU, "B": BG_YLW, "C": BG_GRN, "D": BG_RED}
    for idx, (mem, note) in enumerate(stages):
        vis = "".join(f"{cmap[c]}{WHT}{c}{RST}" if c in cmap else f"{DIM}░{RST}" for c in mem)
        used = sum(1 for c in mem if c != "·") * 16
        lines = header(
            "实验 6 · 连续内存动态分区分配与紧凑 (Compaction)",
            f"步骤 {idx + 1}/{len(stages)} · 总容量 512KB（每格 16KB）· 已用 {used}KB",
        )
        lines += [
            "",
            f"  内存条：[{vis}]",
            f"          {DIM}0KB             128KB           256KB           384KB           512KB{RST}",
            "",
            f"  图例：{BG_BLU}{WHT} A {RST} 128K  {BG_YLW}{WHT} B {RST} 96K  {BG_GRN}{WHT} C {RST} 160K  {BG_RED}{WHT} D {RST} 192K  {DIM}░ 空闲{RST}",
            f"  {BOLD}事件：{RST}{CYN}{note}{RST}",
        ]
        draw_frame(lines, 1.0, speed, first=(idx == 0))


# ============================================================================
# 实验 7：分页地址翻译与 TLB 快表访存动画
# ============================================================================
def demo_exp7(speed: float) -> None:
    reqs = [2, 5, 2, 7, 2, 5, 9, 2, 5, 7]
    tlb: List[int] = []
    hits = 0
    for idx, page in enumerate(reqs):
        hit = page in tlb
        if hit:
            hits += 1
            path = f"{GRN}TLB 命中！快速路径：10ns(TLB) + 100ns(物理内存) = 110ns{RST}"
        else:
            if len(tlb) >= 3:
                tlb.pop(0)
            tlb.append(page)
            path = f"{YLW}TLB 未命中 → 查页表(100ns) + 访物理内存(100ns) + 回填TLB = 210ns{RST}"
        hr = hits / (idx + 1)
        eat = hr * 110 + (1 - hr) * 210
        tlb_str = "  ".join(f"{BG_GRN if p==page and hit else BG_BLU}{WHT} P{p}→F{p+10} {RST}" for p in tlb)
        lines = header(
            "实验 7 · 离散分页管理与 TLB 快表地址翻译流水线",
            f"访存 {idx + 1}/{len(reqs)} · TLB 容量 = 3 项 · 内存访存 100ns / TLB 10ns",
        )
        lines += [
            "",
            f"  当前逻辑地址：页号 {BOLD}{CYN}P{page}{RST} + 页内偏移 {DIM}0x1A4{RST}",
            f"  TLB 快表槽位：{tlb_str}",
            f"  翻译路径：    {path}",
            "",
            f"  TLB 命中率：  {bar(hr, 30, GRN)}  {BOLD}{hr*100:5.1f}%{RST} ({hits}/{idx+1})",
            f"  有效访问时间：{BOLD}{CYN}{eat:.1f} ns{RST}  (无 TLB 基准为 200.0 ns)",
        ]
        draw_frame(lines, 0.9, speed, first=(idx == 0))


# ============================================================================
# 实验 8：页面置换与 FIFO Belady 异常实时同屏对比
# ============================================================================
def demo_exp8(speed: float) -> None:
    seq = [1, 2, 3, 4, 1, 2, 5, 1, 2, 3, 4, 5]

    def step_fifo(frames: List[int], cap: int, p: int) -> bool:
        if p in frames:
            return False
        if len(frames) >= cap:
            frames.pop(0)
        frames.append(p)
        return True

    def step_lru(frames: List[int], cap: int, p: int) -> bool:
        if p in frames:
            frames.remove(p)
            frames.append(p)
            return False
        if len(frames) >= cap:
            frames.pop(0)
        frames.append(p)
        return True

    f3: List[int] = []
    f4: List[int] = []
    l4: List[int] = []
    pf3 = pf4 = pl4 = 0

    for idx, p in enumerate(seq):
        m3 = step_fifo(f3, 3, p)
        m4 = step_fifo(f4, 4, p)
        ml = step_lru(l4, 4, p)
        pf3 += int(m3)
        pf4 += int(m4)
        pl4 += int(ml)

        seq_vis = " ".join(
            f"{BG_BLU}{WHT} {x} {RST}" if i == idx else (f"{DIM}{x}{RST}" if i < idx else str(x))
            for i, x in enumerate(seq)
        )

        def fmt_frames(fr: List[int], cap: int, fault: bool) -> str:
            slots = [f"[{fr[i]}]" if i < len(fr) else "[·]" for i in range(cap)]
            tag = f"{RED}FAULT{RST}" if fault else f"{GRN}HIT  {RST}"
            return f"{' '.join(slots):<18} {tag}"

        lines = header(
            "实验 8 · 虚拟内存页面置换与 FIFO Belady 异常实证",
            f"访问进度 {idx + 1}/{len(seq)} · 经典 Belady 序列：1,2,3,4,1,2,5,1,2,3,4,5",
        )
        lines += [
            "",
            f"  访问序列：{seq_vis}",
            "",
            f"  FIFO (3 物理帧)：{fmt_frames(f3, 3, m3)}  累计缺页：{BOLD}{YLW}{pf3:>2}{RST}",
            f"  FIFO (4 物理帧)：{fmt_frames(f4, 4, m4)}  累计缺页：{BOLD}{RED}{pf4:>2}{RST}",
            f"  LRU  (4 物理帧)：{fmt_frames(l4, 4, ml)}  累计缺页：{BOLD}{GRN}{pl4:>2}{RST}",
            "",
            (
                f"  {BOLD}{RED}★ Belady 异常复现成功！FIFO 帧数 3→4 缺页反而 9→10 次，LRU 则降至 8 次！{RST}"
                if idx == len(seq) - 1
                else f"  {DIM}实时观察：给 FIFO 增加物理帧后，缺页次数是否反而上升？{RST}"
            ),
        ]
        draw_frame(lines, 0.75, speed, first=(idx == 0))


EXPERIMENTS = {
    1: ("进程七状态与挂起/激活", demo_exp1),
    2: ("进程同步：竞态对比与环形缓冲区 PV", demo_exp2),
    3: ("哲学家就餐防死锁圆桌动画", demo_exp3),
    4: ("实时调度：优先级倒置与 PIP 继承", demo_exp4),
    5: ("银行家算法安全序列动态推演", demo_exp5),
    6: ("连续内存动态分区与紧凑", demo_exp6),
    7: ("离散分页与 TLB 快表流水线", demo_exp7),
    8: ("页面置换与 FIFO Belady 异常", demo_exp8),
}


def run_exp(num: int, speed: float) -> None:
    _, fn = EXPERIMENTS[num]
    sys.stdout.write(HIDE_CURSOR)
    try:
        fn(speed)
    finally:
        sys.stdout.write(SHOW_CURSOR + RST + "\n")
        sys.stdout.flush()


def interactive_menu(speed: float) -> None:
    while True:
        sys.stdout.write(CLEAR_ALL)
        for line in header(
            "MuyokOS · 操作系统实验纯命令行 ANSI 动画演示器",
            "零外部依赖 · 支持 Mac/Windows/SSH 及 MuyokOS 运维终端直接运行",
        ):
            print(line)
        print()
        for k, (name, _) in EXPERIMENTS.items():
            print(f"  {BOLD}{CYN}[{k}]{RST} 实验 {k}：{name}")
        print(f"  {BOLD}{DIM}[0]{RST} 退出\n")
        try:
            choice = input(f"{BOLD}请输入要演示的实验编号 (1-8，0退出): {RST}").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            break
        if choice == "0" or choice.lower() in ("q", "quit", "exit"):
            break
        if choice.isdigit() and int(choice) in EXPERIMENTS:
            run_exp(int(choice), speed)
            try:
                input(f"{DIM}演示完毕，按回车返回菜单...{RST}")
            except (EOFError, KeyboardInterrupt):
                break


def main() -> None:
    parser = argparse.ArgumentParser(description="操作系统实验 1-8 纯命令行 ANSI 动画演示")
    parser.add_argument("--exp", type=int, choices=range(1, 9), help="直接播放指定实验编号 (1-8)")
    parser.add_argument("--speed", type=float, default=1.0, help="播放倍速（默认 1.0，如 2.0 加速）")
    args = parser.parse_args()

    if args.exp:
        run_exp(args.exp, args.speed)
    else:
        interactive_menu(args.speed)


if __name__ == "__main__":
    main()
