"""
Generate publication-grade 300 DPI academic diagrams for Report 0 (OS-Sim & MuyokOS):
  1. capstone_arch.png     - 3-tier 4-device architecture (restrained academic palette)
  2. capstone_mmu_flow.png - MMU pipeline (fixed top arc curvature + opaque white bboxes, zero overlap)
  3. capstone_irq_seq.png  - Sequence diagram (opaque white bboxes on all message labels, zero lifeline overlap)
  4. capstone_ossim.png    - Dual-panel chart (integer Y-axis ticks, muted academic palette + hatches)
"""
from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.patches as patches
import matplotlib.pyplot as plt
from matplotlib.ticker import MaxNLocator
import numpy as np

# Prefer Times New Roman for ASCII/digits and Songti/Hiragino for Chinese
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Songti SC", "STSong", "PingFang HK", "Hiragino Sans GB", "Arial Unicode MS", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

ROOT = Path(__file__).resolve().parent.parent
CHARTS = ROOT / "reports" / "charts"
OUTPUTS = ROOT / "reports" / "outputs"
CHARTS.mkdir(parents=True, exist_ok=True)


def save300(name: str) -> None:
    plt.tight_layout(pad=0.6)
    plt.savefig(CHARTS / name, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close()


def card(ax, x, y, w, h, title, lines, accent="#3B5998", bg="#FFFFFF"):
    box = patches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.04,rounding_size=0.10",
                                 facecolor=bg, edgecolor=accent, linewidth=1.3, zorder=2)
    ax.add_patch(box)
    bar_h = 0.34
    bar = patches.FancyBboxPatch((x, y + h - bar_h), w, bar_h, boxstyle="round,pad=0.04,rounding_size=0.08",
                                 facecolor=accent, edgecolor="none", zorder=3)
    ax.add_patch(bar)
    ax.text(x + w / 2, y + h - bar_h / 2, title, ha="center", va="center",
            fontsize=8.8, fontweight="bold", color="white", zorder=4)
    body_y = y + (h - bar_h) / 2 - 0.02
    ax.text(x + w / 2, body_y, "\n".join(lines), ha="center", va="center",
            fontsize=7.8, color="#111827", linespacing=1.42, zorder=4)


# ==============================================================================
# 1. 3-Tier 4-Device Distributed Architecture Diagram (capstone_arch.png)
# ==============================================================================
fig, ax = plt.subplots(figsize=(9.2, 5.4))
ax.set_xlim(0, 10.6)
ax.set_ylim(0, 6.4)
ax.axis("off")

for by, bh, lbl in [
    (4.55, 1.55, "教室现场演示层\n（校园网终端）"),
    (2.35, 1.90, "核心内核与桌面层\n（工作室主机）"),
    (0.15, 1.90, "异构外设与存储层\n（真实硬件执行）"),
]:
    band = patches.FancyBboxPatch((0.1, by), 10.4, bh, boxstyle="round,pad=0.02,rounding_size=0.10",
                                  facecolor="#F8FAFC", edgecolor="#CBD5E1", linewidth=0.9, linestyle="--", zorder=0)
    ax.add_patch(band)
    ax.text(0.28, by + bh / 2, lbl, ha="left", va="center", fontsize=8.0, fontweight="bold", color="#334155")

card(ax, 2.0, 4.72, 3.6, 1.22, "教室 Windows 笔记本（校园网）",
     ["浏览器直连 http://10.44.95.85:8088", "运行 esp32/win_bridge.py 无代理直连"],
     accent="#3B5998")
card(ax, 6.5, 4.72, 3.6, 1.22, "ESP32-S3-WROOM-1（讲台手持）",
     ["MicroPython v1.24 · 16MB/8MB", "BOOT 键注入进程 · WS2812 RGB 映射"],
     accent="#4A7C7E")

card(ax, 2.0, 2.52, 8.1, 1.56, "Mac mini 主机 (192.168.1.124) · 经母路由器 OpenWrt DNAT 暴露 8088 / 8000",
     ["OS-Sim 异步内核 (:8000 / IRQ :9001)：MLFQ & 动态优先级 · 请求分页 MMU & 4 项 LRU TLB · FIFO / LRU / Clock",
      "MuyokOS 个人桌面 (:8088)：热插拔插件引擎 · 128G 云盘 · 玩客云 Docker 市场 · 真实 PTY 终端 · 408 全套实验"],
     accent="#2C4257")

card(ax, 2.0, 0.32, 3.85, 1.54, "玩客云 WS1608 (192.168.1.158)",
     ["Armbian Debian 12 + 外接 128G 硬盘", "systemd 常驻 swap_daemon (:9002)", "virtual_disk.img 脏页落盘 + Docker 宿主机"],
     accent="#4A7C7E")
card(ax, 6.25, 0.32, 3.85, 1.54, "Cudy TR1200 (192.168.1.150)",
     ["OpenWrt 24.10.8 (16MB NOR 闪存)", "socat + Ash 轻量守护 (:9000)", "收 IO_REQ 闪 LED · 回传负载/ARP 中断"],
     accent="#6B7280")

ak = dict(arrowstyle="<|-|>", color="#1F2937", lw=1.4, mutation_scale=11)
ax.annotate("", xy=(6.46, 5.33), xytext=(5.64, 5.33), arrowprops=ak)
ax.text(6.05, 5.56, "USB 串口\n115200", ha="center", va="center", fontsize=7.2, fontweight="bold", color="#111827",
        bbox=dict(facecolor="white", edgecolor="none", pad=1.2))

ax.annotate("", xy=(3.8, 4.14), xytext=(3.8, 4.68), arrowprops=ak)
ax.text(5.25, 4.41, "校园网 DNAT (HTTP/WS :8088 & :8000)", ha="center", va="center", fontsize=7.5,
        fontweight="bold", color="#1F2937", bbox=dict(facecolor="white", edgecolor="#CBD5E1", lw=0.7, pad=2.0))

ax.annotate("", xy=(3.9, 1.92), xytext=(3.9, 2.48), arrowprops=ak)
ax.text(3.9, 2.20, "TCP :9002 Swap/NAS · SSH Docker", ha="center", va="center", fontsize=7.3,
        fontweight="bold", color="#1F2937", bbox=dict(facecolor="white", edgecolor="#CBD5E1", lw=0.7, pad=1.8))

ax.annotate("", xy=(8.15, 1.92), xytext=(8.15, 2.48), arrowprops=ak)
ax.text(8.15, 2.20, "TCP :9000/:9001 IO_REQ / IRQ_DONE", ha="center", va="center", fontsize=7.3,
        fontweight="bold", color="#1F2937", bbox=dict(facecolor="white", edgecolor="#CBD5E1", lw=0.7, pad=1.8))

ax.set_title("OS-Sim & MuyokOS 四设备异构分布式操作系统三层总体架构", fontsize=11.5, fontweight="bold", color="#000000", pad=6)
save300("capstone_arch.png")


# ==============================================================================
# 2. MMU Address Translation & Remote Swap Pipeline (capstone_mmu_flow.png)
#    Fixed: larger top arc curvature + text cleanly above arc + white bboxes, zero border overlap
# ==============================================================================
fig, ax = plt.subplots(figsize=(9.4, 4.8))
ax.set_xlim(0, 10.6)
ax.set_ylim(0, 5.4)
ax.axis("off")

def fbox(x, y, w, h, text, fc="#F8FAFC", ec="#3B5998", tc="#000000", fs=8.2):
    b = patches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.04,rounding_size=0.10",
                               facecolor=fc, edgecolor=ec, linewidth=1.35, zorder=2)
    ax.add_patch(b)
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center", fontsize=fs,
            fontweight="bold", color=tc, linespacing=1.38, zorder=3)

# Upper row (y = 2.85 .. 4.00)
fbox(0.20, 2.85, 1.85, 1.15, "① 虚拟地址拆分\nVA = 0x0550\nVPN=5 | Off=0x50", "#F8FAFC", "#3B5998")
fbox(2.55, 2.85, 2.00, 1.15, "② 查 4 项 LRU 快表\nTLB[(pid, vpn)]\n命中直接得 PFN?", "#F8FAFC", "#3B5998")
fbox(5.20, 2.85, 2.00, 1.15, "③ 查进程私有页表\nPageTable[vpn]\n有效位 Valid == 1?", "#F8FAFC", "#4A7C7E")
fbox(7.85, 2.85, 2.50, 1.15, "⑥ 合成物理地址访存\nPA = PFN<<8 | Off\nWRITE 则置 Dirty=1", "#F8FAFC", "#2C4257")

# Lower row (y = 0.40 .. 1.65)
fbox(2.55, 0.40, 2.25, 1.25, "④ 缺页中断 Page Fault\n空闲帧已满?\nFIFO / LRU / 改进Clock\n选定牺牲帧 Victim", "#FDF2F2", "#991B1B")
fbox(5.40, 0.40, 2.25, 1.25, "⑤ 脏页远程写回\n若 Dirty == 1\nTCP :9002 写入玩客云\nvirtual_disk.img", "#FFFBEB", "#92400E")
fbox(8.25, 0.40, 2.10, 1.25, "换入目标页\n更新页表 Valid=1\n回填 LRU TLB\n重新执行访存", "#F8FAFC", "#3B5998")

a1 = dict(arrowstyle="-|>", color="#1F2937", lw=1.45, mutation_scale=11)
ax.annotate("", xy=(2.50, 3.42), xytext=(2.09, 3.42), arrowprops=a1)
ax.annotate("", xy=(5.16, 3.42), xytext=(4.59, 3.42), arrowprops=a1)
ax.text(4.87, 3.66, "未命中", ha="center", va="center", fontsize=7.5, color="#991B1B", fontweight="bold",
        bbox=dict(facecolor="white", edgecolor="none", pad=1.5), zorder=5)

ax.annotate("", xy=(7.81, 3.42), xytext=(7.24, 3.42), arrowprops=a1)
ax.text(7.52, 3.66, "Valid=1", ha="center", va="center", fontsize=7.5, color="#1F2937", fontweight="bold",
        bbox=dict(facecolor="white", edgecolor="none", pad=1.5), zorder=5)

# Top fast-path arc: higher curvature (rad=-0.22) and label cleanly ABOVE arc with opaque white bbox
ax.annotate("", xy=(9.10, 4.06), xytext=(3.55, 4.06),
            arrowprops=dict(arrowstyle="-|>", color="#2E7D32", lw=1.6, connectionstyle="arc3,rad=-0.22", mutation_scale=12), zorder=4)
ax.text(6.32, 4.92, "TLB 命中（快速路径：省去页表访存）", ha="center", va="center", fontsize=8.3,
        fontweight="bold", color="#1B5E20", bbox=dict(facecolor="white", edgecolor="none", pad=2.2), zorder=6)

# Red page-fault arrow: clean diagonal from bottom of Box ③ to top of Box ④, label centered in clear gap
ax.annotate("", xy=(3.75, 1.71), xytext=(6.15, 2.80),
            arrowprops=dict(arrowstyle="-|>", color="#991B1B", lw=1.5, mutation_scale=12), zorder=4)
ax.text(4.95, 2.26, "Valid=0 触发缺页中断", ha="center", va="center", fontsize=7.8, fontweight="bold", color="#991B1B",
        bbox=dict(facecolor="white", edgecolor="none", pad=2.0), zorder=6)

ax.annotate("", xy=(5.36, 1.02), xytext=(4.84, 1.02), arrowprops=a1)
ax.annotate("", xy=(8.21, 1.02), xytext=(7.69, 1.02), arrowprops=a1)
ax.annotate("", xy=(9.30, 2.80), xytext=(9.30, 1.70), arrowprops=a1)

ax.set_title("OS-Sim 请求分页 MMU 地址翻译、LRU 快表与远程 128G Swap 脏页写回流水线", fontsize=11.2, fontweight="bold", color="#000000", pad=6)
save300("capstone_mmu_flow.png")


# ==============================================================================
# 3. Cross-Device Async IRQ & ESP32 Sequence Diagram (capstone_irq_seq.png)
#    Fixed: opaque pure-white bbox on ALL message labels so vertical lifelines never pierce text
# ==============================================================================
fig, ax = plt.subplots(figsize=(9.4, 5.0))
ax.set_xlim(0, 10.6)
ax.set_ylim(0, 5.8)
ax.axis("off")

actors = [
    (1.30, "OS-Sim 内核\n(Mac mini :8000)", "#2C4257"),
    (4.00, "Cudy TR1200\n(OpenWrt :9000)", "#4B5563"),
    (6.70, "玩客云 128G\n(Swap :9002)", "#3B5998"),
    (9.30, "ESP32-S3\n(教室物理外设)", "#4A7C7E"),
]
for x, lbl, col in actors:
    b = patches.FancyBboxPatch((x - 1.02, 4.92), 2.04, 0.66, boxstyle="round,pad=0.04,rounding_size=0.10",
                               facecolor=col, edgecolor="none", zorder=3)
    ax.add_patch(b)
    ax.text(x, 5.25, lbl, ha="center", va="center", fontsize=8.3, fontweight="bold", color="white", zorder=4)
    ax.plot([x, x], [0.22, 4.88], color="#94A3B8", linestyle="--", lw=1.2, zorder=1)

def seq_msg(x1, x2, y, txt, col="#111827"):
    ax.annotate("", xy=(x2, y), xytext=(x1, y),
                arrowprops=dict(arrowstyle="-|>", color=col, lw=1.5, mutation_scale=11), zorder=4)
    ax.text((x1 + x2) / 2, y + 0.14, txt, ha="center", va="bottom", fontsize=7.9, fontweight="bold", color=col,
            bbox=dict(facecolor="white", edgecolor="none", pad=1.8), zorder=6)

seq_msg(1.30, 4.00, 4.32, "① 进程执行 INPUT/OUTPUT → TCP IO_REQ（进程转 BLOCKED）", "#1F2937")
seq_msg(4.00, 1.30, 3.60, "② 路由器 LED 物理闪烁 + 采集 load/rx/ARP → 回传 IRQ_DONE (:9001)", "#374151")
seq_msg(1.30, 6.70, 2.88, "③ 缺页置换 Dirty=1 → TCP WRITE_PAGE 真实写入 128G virtual_disk.img", "#1F2937")
seq_msg(6.70, 1.30, 2.16, "④ fsync 落盘完成 → 返回 OK（更新脏页写回统计）", "#374151")
seq_msg(9.30, 1.30, 1.44, "⑤ 教室按下物理 BOOT 键 → 串口桥接 POST /api/process/spawn（注入 PID #6）", "#1F2937")
seq_msg(1.30, 9.30, 0.70, "⑥ 内核状态实时同步 → 驱动 WS2812 RGB 灯（蓝=运行 / 黄=阻塞 / 红=缺页）", "#374151")

ax.set_title("四设备异构硬件真实异步中断、远程 Swap 落盘与 ESP32-S3 双向联动时序图", fontsize=11.2, fontweight="bold", color="#000000", pad=6)
save300("capstone_irq_seq.png")


# ==============================================================================
# 4. Dual-Panel Benchmark Chart (capstone_ossim.png)
#    Fixed: Integer Y-axis ticks on left subplot + muted academic palette + subtle hatches
# ==============================================================================
cmp_data = json.loads((OUTPUTS / "ossim_compare.json").read_text(encoding="utf-8"))
thr = cmp_data["thrashing"]
algos = [r["algorithm"] for r in thr]
pf = [r["page_faults"] for r in thr]
rep = [r["page_replacements"] for r in thr]
wb = [r["dirty_writebacks"] for r in thr]
tlb = [r["tlb_hit_rate"] for r in thr]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 3.85), gridspec_kw={"width_ratios": [1.35, 1]})
x = np.arange(len(algos))
w = 0.25

b1 = ax1.bar(x - w, pf,  w, label="缺页中断次数", color="#3B5998", edgecolor="#1F2937", linewidth=0.7)
b2 = ax1.bar(x,     rep, w, label="页面置换次数", color="#7A9CC6", edgecolor="#1F2937", linewidth=0.7, hatch="//")
b3 = ax1.bar(x + w, wb,  w, label="脏页写回磁盘", color="#B0B8C1", edgecolor="#1F2937", linewidth=0.7, hatch="..")
ax1.set_xticks(x)
ax1.set_xticklabels(algos, fontsize=9.8, fontweight="bold", color="#000000")
ax1.set_ylabel("次数", fontsize=9.5, color="#000000")
ax1.set_ylim(0, max(pf) + 5)
ax1.yaxis.set_major_locator(MaxNLocator(integer=True))
ax1.set_title("Thrashing 8 帧基准：缺页 / 置换 / 脏页写回", fontsize=10.2, fontweight="bold", color="#000000")
ax1.grid(axis="y", linestyle="--", alpha=0.35, color="#94A3B8")
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)
ax1.legend(frameon=False, fontsize=8.3, loc="upper center", ncol=3)
for bars in (b1, b2, b3):
    for bar in bars:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.35, f"{int(h)}", ha="center", va="bottom",
                 fontsize=8.6, fontweight="bold", color="#000000")

b4 = ax2.bar(algos, tlb, width=0.46, color=["#B0B8C1", "#7A9CC6", "#3B5998"], edgecolor="#1F2937", linewidth=0.7)
ax2.set_ylabel("TLB 命中率 (%)", fontsize=9.5, color="#000000")
ax2.set_ylim(0, max(tlb) + 6)
ax2.set_title("同负载 TLB 快表命中率对比", fontsize=10.2, fontweight="bold", color="#000000")
ax2.grid(axis="y", linestyle="--", alpha=0.35, color="#94A3B8")
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)
for bar in b4:
    h = bar.get_height()
    ax2.text(bar.get_x() + bar.get_width() / 2, h + 0.55, f"{h:.2f}%", ha="center", va="bottom",
             fontsize=8.8, fontweight="bold", color="#000000")

save300("capstone_ossim.png")
print("ACADEMIC_300DPI_CHARTS_READY")
