"""
Generate 4 publication-grade 300 DPI diagrams for Report 0 (OS-Sim & MuyokOS):
  1. capstone_arch.png     - 3-tier 4-device heterogeneous distributed architecture
  2. capstone_mmu_flow.png - Request-paging MMU, 4-entry LRU TLB & Remote Swap pipeline
  3. capstone_irq_seq.png  - Cross-device Async TCP IRQ & ESP32-S3 bidirectional sequence diagram
  4. capstone_ossim.png    - Dual-panel polished multi-algorithm benchmark chart
"""
from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.patches as patches
import matplotlib.pyplot as plt
import numpy as np

plt.rcParams["font.sans-serif"] = ["PingFang HK", "Hiragino Sans GB", "Arial Unicode MS", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

ROOT = Path(__file__).resolve().parent.parent
CHARTS = ROOT / "reports" / "charts"
OUTPUTS = ROOT / "reports" / "outputs"
CHARTS.mkdir(parents=True, exist_ok=True)


def save300(name: str) -> None:
    plt.tight_layout(pad=0.6)
    plt.savefig(CHARTS / name, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close()


def card(ax, x, y, w, h, title, lines, accent="#2563EB", bg="#F8FAFC", title_bg=None):
    # Subtle soft shadow
    sh = patches.FancyBboxPatch((x + 0.05, y - 0.05), w, h, boxstyle="round,pad=0.04,rounding_size=0.14",
                                facecolor="#CBD5E1", edgecolor="none", alpha=0.45, zorder=1)
    ax.add_patch(sh)
    # Main card
    box = patches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.04,rounding_size=0.14",
                                 facecolor=bg, edgecolor=accent, linewidth=1.4, zorder=2)
    ax.add_patch(box)
    # Top accent bar
    bar_h = 0.36
    bar = patches.FancyBboxPatch((x, y + h - bar_h), w, bar_h, boxstyle="round,pad=0.04,rounding_size=0.10",
                                 facecolor=title_bg or accent, edgecolor="none", zorder=3)
    ax.add_patch(bar)
    ax.text(x + w / 2, y + h - bar_h / 2, title, ha="center", va="center",
            fontsize=9.2, fontweight="bold", color="white", zorder=4)
    body_y = y + (h - bar_h) / 2 - 0.02
    ax.text(x + w / 2, body_y, "\n".join(lines), ha="center", va="center",
            fontsize=7.9, color="#1E293B", linespacing=1.42, zorder=4)


# ==============================================================================
# 1. 3-Tier 4-Device Distributed Architecture Diagram (capstone_arch.png)
# ==============================================================================
fig, ax = plt.subplots(figsize=(9.2, 5.4))
ax.set_xlim(0, 10.6)
ax.set_ylim(0, 6.4)
ax.axis("off")

# Layer background bands
for by, bh, lbl, col in [
    (4.55, 1.55, "教室现场演示层\n(校园网终端)", "#F0F9FF"),
    (2.35, 1.90, "核心内核与桌面层\n(工作室主机)", "#EFF6FF"),
    (0.15, 1.90, "异构外设与存储层\n(真实硬件执行)", "#F0FDF4"),
]:
    band = patches.FancyBboxPatch((0.1, by), 10.4, bh, boxstyle="round,pad=0.02,rounding_size=0.12",
                                  facecolor=col, edgecolor="#CBD5E1", linewidth=0.9, linestyle="--", zorder=0)
    ax.add_patch(band)
    ax.text(0.32, by + bh / 2, lbl, ha="left", va="center", fontsize=8.0, fontweight="bold", color="#475569")

# Top Tier
card(ax, 2.0, 4.72, 3.6, 1.22, "教室 Windows 笔记本 (校园网)",
     ["浏览器直连 http://10.44.95.85:8088", "运行 esp32/win_bridge.py 无代理直连"],
     accent="#0284C7", bg="#FFFFFF")
card(ax, 6.5, 4.72, 3.6, 1.22, "ESP32-S3-WROOM-1 (讲台手持)",
     ["MicroPython v1.24 · 16MB/8MB", "BOOT 键注入进程 · WS2812 RGB 映射"],
     accent="#0D9488", bg="#FFFFFF")

# Middle Tier
card(ax, 2.0, 2.52, 8.1, 1.56, "Mac mini 主机 (192.168.1.124)  ·  经母路由器 OpenWrt DNAT 暴露 8088 / 8000",
     ["OS-Sim 异步内核 (:8000 / IRQ :9001)：MLFQ & 动态优先级 · 请求分页 MMU & 4 项 LRU TLB · FIFO / LRU / Clock",
      "MuyokOS 个人桌面 (:8088)：热插拔插件引擎 · 128G 云盘 · 玩客云 Docker 市场 · 真实 PTY 终端 · 408 全套实验"],
     accent="#1D4ED8", bg="#FFFFFF")

# Bottom Tier
card(ax, 2.0, 0.32, 3.85, 1.54, "玩客云 WS1608 (192.168.1.158)",
     ["Armbian Debian 12 + 外接 128G 硬盘", "systemd 常驻 swap_daemon (:9002)", "virtual_disk.img 脏页落盘 + Docker 宿主机"],
     accent="#059669", bg="#FFFFFF")
card(ax, 6.25, 0.32, 3.85, 1.54, "Cudy TR1200 (192.168.1.150)",
     ["OpenWrt 24.10.8 (16MB NOR 闪存)", "socat + Ash 轻量守护 (:9000)", "收 IO_REQ 闪 LED · 回传负载/ARP 中断"],
     accent="#D97706", bg="#FFFFFF")

# Connectors
ak = dict(arrowstyle="<|-|>", color="#334155", lw=1.6, mutation_scale=12)
ax.annotate("", xy=(6.46, 5.33), xytext=(5.64, 5.33), arrowprops=ak)
ax.text(6.05, 5.56, "USB 串口\n115200", ha="center", va="center", fontsize=7.2, fontweight="bold", color="#0F766E")

ax.annotate("", xy=(3.8, 4.14), xytext=(3.8, 4.68), arrowprops=ak)
ax.text(5.15, 4.41, "校园网 DNAT (HTTP/WS :8088 & :8000)", ha="center", va="center", fontsize=7.6,
        fontweight="bold", color="#1D4ED8", bbox=dict(boxstyle="round,pad=0.18", fc="#FFFFFF", ec="#93C5FD", lw=0.8))

ax.annotate("", xy=(3.9, 1.92), xytext=(3.9, 2.48), arrowprops=ak)
ax.text(3.9, 2.20, "TCP :9002 Swap/NAS · SSH Docker", ha="center", va="center", fontsize=7.3,
        fontweight="bold", color="#047857", bbox=dict(boxstyle="round,pad=0.16", fc="#FFFFFF", ec="#6EE7B7", lw=0.8))

ax.annotate("", xy=(8.15, 1.92), xytext=(8.15, 2.48), arrowprops=ak)
ax.text(8.15, 2.20, "TCP :9000/:9001 IO_REQ / IRQ_DONE", ha="center", va="center", fontsize=7.3,
        fontweight="bold", color="#B45309", bbox=dict(boxstyle="round,pad=0.16", fc="#FFFFFF", ec="#FCD34D", lw=0.8))

ax.set_title("OS-Sim & MuyokOS 四设备异构分布式操作系统三层总体架构", fontsize=12, fontweight="bold", color="#0F172A", pad=6)
save300("capstone_arch.png")


# ==============================================================================
# 2. MMU Address Translation & Remote Swap Pipeline (capstone_mmu_flow.png)
# ==============================================================================
fig, ax = plt.subplots(figsize=(9.2, 4.2))
ax.set_xlim(0, 10.6)
ax.set_ylim(0, 4.8)
ax.axis("off")

def fbox(x, y, w, h, text, fc="#EFF6FF", ec="#2563EB", tc="#0F172A", fs=8.3):
    b = patches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.04,rounding_size=0.12",
                               facecolor=fc, edgecolor=ec, linewidth=1.4, zorder=2)
    ax.add_patch(b)
    ax.text(x + w/2, y + h/2, text, ha="center", va="center", fontsize=fs, fontweight="bold", color=tc, linespacing=1.35, zorder=3)

fbox(0.2, 3.0, 1.85, 1.15, "① 虚拟地址拆分\nVA = 0x0550\nVPN=5 | Off=0x50", "#EFF6FF", "#2563EB")
fbox(2.55, 3.0, 2.0, 1.15, "② 查 4 项 LRU 快表\nTLB[(pid, vpn)]\n命中直接得 PFN?", "#F0F9FF", "#0284C7")
fbox(5.15, 3.0, 2.0, 1.15, "③ 查进程私有页表\nPageTable[vpn]\n有效位 Valid == 1?", "#FEFCE8", "#CA8A04")
fbox(7.8, 3.0, 2.5, 1.15, "⑥ 合成物理地址访存\nPA = PFN<<8 | Off\nWRITE 则置 Dirty=1", "#ECFDF5", "#059669")

fbox(2.55, 0.55, 2.2, 1.25, "④ 缺页中断 Page Fault\n空闲帧已满?\nFIFO / LRU / 改进Clock\n选定牺牲帧 Victim", "#FEF2F2", "#DC2626")
fbox(5.4, 0.55, 2.25, 1.25, "⑤ 脏页远程写回\n若 Dirty == 1\nTCP :9002 写入玩客云\nvirtual_disk.img", "#FFF7ED", "#EA580C")
fbox(8.25, 0.55, 2.05, 1.25, "换入目标页\n更新页表 Valid=1\n回填 LRU TLB\n重新执行访存", "#F5F3FF", "#7C3AED")

a1 = dict(arrowstyle="-|>", color="#334155", lw=1.5, mutation_scale=12)
ax.annotate("", xy=(2.5, 3.57), xytext=(2.08, 3.57), arrowprops=a1)
ax.annotate("", xy=(5.1, 3.57), xytext=(4.58, 3.57), arrowprops=a1)
ax.text(4.84, 3.80, "未命中", ha="center", fontsize=7.4, color="#DC2626", fontweight="bold")
ax.annotate("", xy=(7.75, 3.57), xytext=(7.18, 3.57), arrowprops=a1)
ax.text(7.46, 3.80, "Valid=1", ha="center", fontsize=7.4, color="#059669", fontweight="bold")

# TLB Hit bypass arc
ax.annotate("", xy=(9.05, 4.18), xytext=(3.55, 4.18),
            arrowprops=dict(arrowstyle="-|>", color="#059669", lw=1.6, connectionstyle="arc3,rad=-0.16", mutation_scale=12))
ax.text(6.3, 4.55, "TLB 命中 (快速路径：省去页表访存)", ha="center", fontsize=8.0, fontweight="bold", color="#047857")

# Page fault downward
ax.annotate("", xy=(3.65, 1.85), xytext=(6.15, 2.96),
            arrowprops=dict(arrowstyle="-|>", color="#DC2626", lw=1.5, connectionstyle="arc3,rad=0.14", mutation_scale=12))
ax.text(4.75, 2.38, "Valid=0 触发缺页中断", ha="center", fontsize=7.6, fontweight="bold", color="#DC2626",
        bbox=dict(boxstyle="round,pad=0.14", fc="white", ec="#FCA5A5", lw=0.8))

ax.annotate("", xy=(5.36, 1.18), xytext=(4.78, 1.18), arrowprops=a1)
ax.annotate("", xy=(8.21, 1.18), xytext=(7.68, 1.18), arrowprops=a1)
ax.annotate("", xy=(9.25, 2.96), xytext=(9.25, 1.84), arrowprops=a1)

ax.set_title("OS-Sim 请求分页 MMU 地址翻译、LRU 快表与远程 128G Swap 脏页写回流水线", fontsize=11.5, fontweight="bold", color="#0F172A", pad=6)
save300("capstone_mmu_flow.png")


# ==============================================================================
# 3. Cross-Device Async IRQ & ESP32 Sequence Diagram (capstone_irq_seq.png)
# ==============================================================================
fig, ax = plt.subplots(figsize=(9.2, 4.8))
ax.set_xlim(0, 10.6)
ax.set_ylim(0, 5.6)
ax.axis("off")

actors = [
    (1.3, "OS-Sim 内核\n(Mac mini :8000)", "#1D4ED8"),
    (4.0, "Cudy TR1200\n(OpenWrt :9000)", "#D97706"),
    (6.7, "玩客云 128G\n(Swap :9002)", "#059669"),
    (9.3, "ESP32-S3\n(教室物理外设)", "#0D9488"),
]
for x, lbl, col in actors:
    b = patches.FancyBboxPatch((x - 1.0, 4.75), 2.0, 0.65, boxstyle="round,pad=0.04,rounding_size=0.12",
                               facecolor=col, edgecolor="none", zorder=3)
    ax.add_patch(b)
    ax.text(x, 5.07, lbl, ha="center", va="center", fontsize=8.3, fontweight="bold", color="white", zorder=4)
    ax.plot([x, x], [0.25, 4.72], color="#94A3B8", linestyle="--", lw=1.3, zorder=1)

def seq_msg(x1, x2, y, txt, col="#1E293B"):
    ax.annotate("", xy=(x2, y), xytext=(x1, y),
                arrowprops=dict(arrowstyle="-|>", color=col, lw=1.6, mutation_scale=12), zorder=4)
    ax.text((x1 + x2) / 2, y + 0.13, txt, ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=col,
            bbox=dict(boxstyle="round,pad=0.12", fc="white", ec="none", alpha=0.9), zorder=5)

seq_msg(1.3, 4.0, 4.25, "① 进程执行 INPUT/OUTPUT → TCP IO_REQ (进程转 BLOCKED)", "#B45309")
seq_msg(4.0, 1.3, 3.55, "② 路由器 LED 物理闪烁 + 采集 load/rx/ARP → 回传 IRQ_DONE (:9001)", "#D97706")
seq_msg(1.3, 6.7, 2.85, "③ 缺页置换 Dirty=1 → TCP WRITE_PAGE 真实写入 128G virtual_disk.img", "#047857")
seq_msg(6.7, 1.3, 2.15, "④ fsync 落盘完成 → 返回 OK (更新脏页写回统计)", "#059669")
seq_msg(9.3, 1.3, 1.45, "⑤ 教室按下物理 BOOT 键 → 串口桥接 POST /api/process/spawn (注入 PID #6)", "#0F766E")
seq_msg(1.3, 9.3, 0.72, "⑥ 内核状态实时同步 → 驱动 WS2812 RGB 灯 (蓝=运行 / 黄=阻塞 / 红=缺页)", "#1D4ED8")

ax.set_title("四设备异构硬件真实异步中断、远程 Swap 落盘与 ESP32-S3 双向联动时序图", fontsize=11.5, fontweight="bold", color="#0F172A", pad=6)
save300("capstone_irq_seq.png")


# ==============================================================================
# 4. Polished Dual-Panel Benchmark Chart (capstone_ossim.png)
# ==============================================================================
cmp_data = json.loads((OUTPUTS / "ossim_compare.json").read_text(encoding="utf-8"))
thr = cmp_data["thrashing"]
algos = [r["algorithm"] for r in thr]
pf = [r["page_faults"] for r in thr]
rep = [r["page_replacements"] for r in thr]
wb = [r["dirty_writebacks"] for r in thr]
tlb = [r["tlb_hit_rate"] for r in thr]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 3.8), gridspec_kw={"width_ratios": [1.35, 1]})
x = np.arange(len(algos))
w = 0.25

b1 = ax1.bar(x - w, pf, w, label="缺页中断次数", color="#2563EB", edgecolor="white", linewidth=0.8)
b2 = ax1.bar(x,     rep, w, label="页面置换次数", color="#0D9488", edgecolor="white", linewidth=0.8)
b3 = ax1.bar(x + w, wb, w, label="脏页写回磁盘", color="#D97706", edgecolor="white", linewidth=0.8)
ax1.set_xticks(x)
ax1.set_xticklabels(algos, fontsize=10, fontweight="bold")
ax1.set_ylabel("次数", fontsize=9.5)
ax1.set_ylim(0, max(pf) + 3.5)
ax1.set_title("Thrashing 8 帧基准：缺页 / 置换 / 脏页写回", fontsize=10.5, fontweight="bold", color="#0F172A")
ax1.grid(axis="y", linestyle="--", alpha=0.35, color="#94A3B8")
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)
ax1.legend(frameon=False, fontsize=8.5, loc="upper right")
for bars in (b1, b2, b3):
    for bar in bars:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.3, f"{int(h)}", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color="#1E293B")

b4 = ax2.bar(algos, tlb, width=0.48, color=["#64748B", "#2563EB", "#0D9488"], edgecolor="white", linewidth=0.8)
ax2.set_ylabel("TLB 命中率 (%)", fontsize=9.5)
ax2.set_ylim(0, max(tlb) + 6)
ax2.set_title("同负载 TLB 快表命中率对比", fontsize=10.5, fontweight="bold", color="#0F172A")
ax2.grid(axis="y", linestyle="--", alpha=0.35, color="#94A3B8")
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)
for bar in b4:
    h = bar.get_height()
    ax2.text(bar.get_x() + bar.get_width() / 2, h + 0.6, f"{h:.2f}%", ha="center", va="bottom", fontsize=9, fontweight="bold", color="#0F172A")

save300("capstone_ossim.png")
print("ALL_4_PUBLICATION_CHARTS_READY")
