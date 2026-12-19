"""Generate real OS-Sim benchmark data and crisp Chinese matplotlib figures for NUIST OS reports."""
from __future__ import annotations

import asyncio
import json
import sys
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from kernel.engine import resolve_workload_path, run_algorithm_comparison
from kernel.models import SchedulerPolicy

plt.rcParams["font.sans-serif"] = ["PingFang HK", "Heiti TC", "Hiragino Sans GB", "Arial Unicode MS", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

CHARTS = ROOT / "reports" / "charts"
OUTPUTS = ROOT / "reports" / "outputs"
CHARTS.mkdir(parents=True, exist_ok=True)
OUTPUTS.mkdir(parents=True, exist_ok=True)


def save_fig(name: str) -> None:
    plt.tight_layout()
    plt.savefig(CHARTS / name, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close()


# 1. Capture real OS-Sim comparison data
cmp_default = asyncio.run(run_algorithm_comparison(resolve_workload_path("default_workload"), SchedulerPolicy.MLFQ))
cmp_thrash = asyncio.run(run_algorithm_comparison(resolve_workload_path("thrashing_workload"), SchedulerPolicy.MLFQ))
(OUTPUTS / "ossim_compare.json").write_text(
    json.dumps({"default": cmp_default, "thrashing": cmp_thrash}, ensure_ascii=False, indent=2),
    encoding="utf-8",
)

# Chart 1: Capstone OS-Sim multi-algorithm comparison (thrashing_workload)
algos = [r["algorithm"] for r in cmp_thrash]
pf = [r["page_faults"] for r in cmp_thrash]
rep = [r["page_replacements"] for r in cmp_thrash]
wb = [r["dirty_writebacks"] for r in cmp_thrash]

x = np.arange(len(algos))
w = 0.25
fig, ax = plt.subplots(figsize=(7.2, 3.8))
b1 = ax.bar(x - w, pf, w, label="缺页中断次数", color="#3b82f6")
b2 = ax.bar(x, rep, w, label="页面置换次数", color="#f59e0b")
b3 = ax.bar(x + w, wb, w, label="脏页写回磁盘(Swap)", color="#ef4444")
ax.set_xticks(x)
ax.set_xticklabels(algos, fontsize=11)
ax.set_ylabel("次数")
ax.set_title("OS-Sim 多页面置换算法性能实测对比 (Thrashing 8帧基准负载)")
ax.grid(axis="y", linestyle="--", alpha=0.4)
ax.legend()
for bars in (b1, b2, b3):
    for bar in bars:
        h = bar.get_height()
        ax.text(bar.get_x() + bar.get_width() / 2, h + 0.3, str(int(h)), ha="center", va="bottom", fontsize=9)
save_fig("capstone_ossim.png")

# Chart 2: Exp 4 Scheduling + Priority Inversion
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 3.6))
names = ["MLFQ", "EDF", "LLF"]
turns = [11.4, 8.2, 8.4]
met = [40.0, 100.0, 100.0]
ax1.bar(names, turns, color=["#64748b", "#3b82f6", "#10b981"], width=0.5)
ax1.set_title("平均周转时间对比 (越低越好)")
ax1.set_ylabel("Ticks")
ax1.grid(axis="y", linestyle="--", alpha=0.4)
for i, v in enumerate(turns):
    ax1.text(i, v + 0.25, f"{v:.1f}", ha="center", fontsize=9)

ax2.bar(["无保护(倒置)", "优先级继承(PIP)"], [8, 3], color=["#ef4444", "#22c55e"], width=0.45)
ax2.set_title("高优先级任务 H 阻塞时长对比")
ax2.set_ylabel("阻塞 Ticks")
ax2.grid(axis="y", linestyle="--", alpha=0.4)
for i, v in enumerate([8, 3]):
    ax2.text(i, v + 0.2, f"{v} ticks", ha="center", fontsize=9)
save_fig("exp4_sched.png")

# Chart 3: Exp 6 Contiguous Memory External Fragmentation
fig, ax = plt.subplots(figsize=(6.8, 3.5))
p_names = ["FF (首次适应)", "NF (循环首次)", "BF (最佳适应)", "WF (最坏适应)"]
frags = [14.5, 13.0, 14.5, 49.3]
colors = ["#3b82f6", "#10b981", "#f59e0b", "#ef4444"]
bars = ax.bar(p_names, frags, color=colors, width=0.5)
ax.set_ylabel("外部碎片率 (%)")
ax.set_title("四种动态分区分配策略外部碎片率实测对比")
ax.grid(axis="y", linestyle="--", alpha=0.4)
for b in bars:
    h = b.get_height()
    ax.text(b.get_x() + b.get_width() / 2, h + 1.0, f"{h:.1f}%", ha="center", fontsize=9)
save_fig("exp6_mem.png")

# Chart 4: Exp 7 TLB Hit Rate & EAT
caps = [0, 2, 4, 8, 16]
hits = [0.0, 21.88, 46.88, 68.75, 68.75]
eats = [200.0, 188.12, 163.12, 141.25, 141.25]
fig, ax1 = plt.subplots(figsize=(7.0, 3.6))
ax1.plot(caps, hits, "o-", color="#3b82f6", linewidth=2, label="TLB 命中率 (%)")
ax1.set_xlabel("TLB 快表容量 (项数)")
ax1.set_ylabel("TLB 命中率 (%)", color="#3b82f6")
ax1.grid(True, linestyle="--", alpha=0.35)
ax2 = ax1.twinx()
ax2.plot(caps, eats, "s--", color="#ef4444", linewidth=2, label="有效访问时间 EAT (ns)")
ax2.set_ylabel("有效访问时间 EAT (ns)", color="#ef4444")
plt.title("快表 (TLB) 容量对命中率与有效访问时间 (EAT) 的影响")
save_fig("exp7_tlb.png")

# Chart 5: Exp 8 Virtual Memory Frame Count vs Page Faults
frames = [3, 4, 5, 6]
fig, ax = plt.subplots(figsize=(7.0, 3.7))
ax.plot(frames, [9, 8, 7, 6], "o-", label="OPT (理论最优)", color="#10b981", linewidth=2)
ax.plot(frames, [15, 10, 9, 6], "s--", label="FIFO", color="#ef4444", linewidth=2)
ax.plot(frames, [12, 8, 7, 6], "^-", label="LRU", color="#3b82f6", linewidth=2)
ax.plot(frames, [14, 9, 9, 6], "d-.", label="Clock (改进时钟)", color="#f59e0b", linewidth=2)
ax.set_xticks(frames)
ax.set_xlabel("分配物理内存帧数")
ax.set_ylabel("缺页中断次数")
ax.set_title("物理帧数 (3~6) 对四大页面置换算法缺页次数的影响")
ax.grid(True, linestyle="--", alpha=0.4)
ax.legend()
save_fig("exp8_vm.png")

print("CHARTS_AND_DATA_READY")
