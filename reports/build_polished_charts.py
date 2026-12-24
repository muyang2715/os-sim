"""
Generate strict Chinese Academic Journal Black-and-White (中文核心期刊黑白风格) 300 DPI figures for Report 0:
  - Pure white background, pure black strokes (#000000), restrained grayscale fills (#FFFFFF / #F2F2F2 / #E5E5E5)
  - Crisp right-angle academic boxes, solid/dashed semantic arrows, zero rainbow colors
  - Hatched B&W bar charts with integer Y-axis ticks and (a)/(b) journal sub-captions
  1. capstone_arch.png     - 3-tier 4-device distributed architecture
  2. capstone_mmu_flow.png - MMU address translation, TLB fast path & remote Swap pipeline
  3. capstone_irq_seq.png  - Cross-device async IRQ & ESP32-S3 UML sequence diagram
  4. capstone_ossim.png    - Dual-panel B&W hatched benchmark comparison chart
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

plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Songti SC", "STSong", "PingFang HK", "Hiragino Sans GB", "Arial Unicode MS", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

ROOT = Path(__file__).resolve().parent.parent
CHARTS = ROOT / "reports" / "charts"
OUTPUTS = ROOT / "reports" / "outputs"
CHARTS.mkdir(parents=True, exist_ok=True)


def save300(name: str) -> None:
    plt.tight_layout(pad=0.45)
    plt.savefig(CHARTS / name, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close()


def journal_card(ax, x, y, w, h, title, lines, header_bg="#EBEBEB", body_bg="#FFFFFF"):
    outer = patches.Rectangle((x, y), w, h, facecolor=body_bg, edgecolor="#000000", linewidth=1.1, zorder=2)
    ax.add_patch(outer)
    bar_h = 0.34
    hdr = patches.Rectangle((x, y + h - bar_h), w, bar_h, facecolor=header_bg, edgecolor="#000000", linewidth=1.0, zorder=3)
    ax.add_patch(hdr)
    ax.text(x + w / 2, y + h - bar_h / 2, title, ha="center", va="center",
            fontsize=8.6, fontweight="bold", color="#000000", zorder=4)
    body_y = y + (h - bar_h) / 2
    ax.text(x + w / 2, body_y, "\n".join(lines), ha="center", va="center",
            fontsize=7.8, color="#000000", linespacing=1.42, zorder=4)


# ==============================================================================
# 1. 3-Tier 4-Device Distributed Architecture (capstone_arch.png)
# ==============================================================================
fig, ax = plt.subplots(figsize=(9.2, 5.1))
ax.set_xlim(0, 10.6)
ax.set_ylim(0, 6.25)
ax.axis("off")

for by, bh, lbl in [
    (4.50, 1.55, "教室现场演示层\n（校园网终端）"),
    (2.30, 1.90, "核心内核与桌面层\n（工作室主机）"),
    (0.12, 1.88, "异构外设与存储层\n（真实硬件执行）"),
]:
    band = patches.Rectangle((0.10, by), 10.40, bh, facecolor="#FAFAFA",
                             edgecolor="#444444", linewidth=0.85, linestyle="--", zorder=0)
    ax.add_patch(band)
    ax.text(0.28, by + bh / 2, lbl, ha="left", va="center", fontsize=8.0, fontweight="bold", color="#000000")

journal_card(ax, 2.00, 4.66, 3.60, 1.22, "教室 Windows 笔记本（校园网）",
             ["浏览器直连 http://10.44.95.85:8088", "运行 esp32/win_bridge.py 无代理直连"])
journal_card(ax, 6.50, 4.66, 3.60, 1.22, "ESP32-S3-WROOM-1（讲台手持）",
             ["MicroPython v1.24 · 16MB/8MB", "BOOT 键注入进程 · WS2812 RGB 映射"])

journal_card(ax, 2.00, 2.46, 8.10, 1.56, "Mac mini 主机 (192.168.1.124) · 经母路由器 OpenWrt DNAT 暴露 8088 / 8000",
             ["MY-Kernel 异步内核 (:8000 / IRQ :9001)：MLFQ & 动态优先级 · 请求分页 MMU & 4 项 LRU TLB · FIFO / LRU / Clock",
              "MuyokOS 个人桌面 (:8088)：微内核热插拔插件 · 128G 云盘 · 玩客云 Docker · 三机 PTY 终端 · 408 全套实验"],
             header_bg="#E2E2E2")

journal_card(ax, 2.00, 0.28, 3.85, 1.54, "玩客云 WS1608 (192.168.1.158)",
             ["Armbian Debian 12 + 外接 128G 硬盘", "systemd 常驻 swap_daemon (:9002)", "virtual_disk.img 脏页落盘 + Docker 宿主机"])
journal_card(ax, 6.25, 0.28, 3.85, 1.54, "Cudy TR1200 (192.168.1.150)",
             ["OpenWrt 24.10.8 (16MB NOR 闪存)", "socat + Ash 轻量守护 (:9000)", "收 IO_REQ 闪 LED · 回传负载/ARP 中断"])

ak = dict(arrowstyle="<|-|>", color="#000000", lw=1.2, mutation_scale=10)
ax.annotate("", xy=(6.48, 5.27), xytext=(5.62, 5.27), arrowprops=ak)
ax.text(6.05, 5.52, "USB 串口\n115200", ha="center", va="center", fontsize=7.3, color="#000000",
        bbox=dict(facecolor="white", edgecolor="none", pad=1.0))

ax.annotate("", xy=(3.80, 4.04), xytext=(3.80, 4.64), arrowprops=ak)
ax.text(5.30, 4.34, "校园网 DNAT (HTTP/WS :8088 & :8000)", ha="center", va="center", fontsize=7.5,
        color="#000000", bbox=dict(facecolor="white", edgecolor="#000000", lw=0.6, pad=1.8))

ax.annotate("", xy=(3.90, 1.84), xytext=(3.90, 2.44), arrowprops=ak)
ax.text(3.90, 2.14, "TCP :9002 Swap/NAS · SSH Docker", ha="center", va="center", fontsize=7.3,
        color="#000000", bbox=dict(facecolor="white", edgecolor="#000000", lw=0.6, pad=1.6))

ax.annotate("", xy=(8.15, 1.84), xytext=(8.15, 2.44), arrowprops=ak)
ax.text(8.15, 2.14, "TCP :9000/:9001 IO_REQ / IRQ_DONE", ha="center", va="center", fontsize=7.3,
        color="#000000", bbox=dict(facecolor="white", edgecolor="#000000", lw=0.6, pad=1.6))

save300("capstone_arch.png")


# ==============================================================================
# 2. MMU Address Translation & Remote Swap Pipeline (capstone_mmu_flow.png)
# ==============================================================================
fig, ax = plt.subplots(figsize=(9.4, 4.55))
ax.set_xlim(0, 10.6)
ax.set_ylim(0, 5.15)
ax.axis("off")


def fbox(x, y, w, h, text, fc="#FFFFFF", lw=1.15, fs=8.2):
    b = patches.Rectangle((x, y), w, h, facecolor=fc, edgecolor="#000000", linewidth=lw, zorder=2)
    ax.add_patch(b)
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center", fontsize=fs,
            color="#000000", linespacing=1.40, zorder=3)


# Upper row
fbox(0.20, 2.75, 1.85, 1.15, "① 虚拟地址拆分\nVA = 0x0550\nVPN=5 | Off=0x50")
fbox(2.55, 2.75, 2.00, 1.15, "② 查 4 项 LRU 快表\nTLB[(pid, vpn)]\n命中直接得 PFN?")
fbox(5.20, 2.75, 2.00, 1.15, "③ 查进程私有页表\nPageTable[vpn]\n有效位 Valid == 1?")
fbox(7.85, 2.75, 2.50, 1.15, "⑥ 合成物理地址访存\nPA = PFN<<8 | Off\nWRITE 则置 Dirty=1", fc="#F2F2F2", lw=1.35)

# Lower row (exception / swap path highlighted with light grayscale fill)
fbox(2.55, 0.35, 2.25, 1.25, "④ 缺页中断 Page Fault\n空闲帧已满?\nFIFO / LRU / 改进 Clock\n选定牺牲帧 Victim", fc="#F2F2F2", lw=1.25)
fbox(5.40, 0.35, 2.25, 1.25, "⑤ 脏页远程写回\n若 Dirty == 1\nTCP :9002 写入玩客云\nvirtual_disk.img", fc="#EAEAEA", lw=1.25)
fbox(8.25, 0.35, 2.10, 1.25, "换入目标页\n更新页表 Valid=1\n回填 LRU TLB\n重新执行访存")

a_solid = dict(arrowstyle="-|>", color="#000000", lw=1.2, mutation_scale=10)
a_dash = dict(arrowstyle="-|>", color="#000000", lw=1.2, linestyle="--", mutation_scale=11)

ax.annotate("", xy=(2.53, 3.32), xytext=(2.07, 3.32), arrowprops=a_solid)
ax.annotate("", xy=(5.18, 3.32), xytext=(4.57, 3.32), arrowprops=a_solid)
ax.text(4.87, 3.56, "未命中", ha="center", va="center", fontsize=7.6, color="#000000",
        bbox=dict(facecolor="white", edgecolor="none", pad=1.2), zorder=5)

ax.annotate("", xy=(7.83, 3.32), xytext=(7.22, 3.32), arrowprops=a_solid)
ax.text(7.52, 3.56, "Valid=1", ha="center", va="center", fontsize=7.6, color="#000000",
        bbox=dict(facecolor="white", edgecolor="none", pad=1.2), zorder=5)

# Top fast-path dashed arc (cleanly above boxes, opaque white bbox)
ax.annotate("", xy=(9.10, 3.94), xytext=(3.55, 3.94),
            arrowprops=dict(arrowstyle="-|>", color="#000000", lw=1.2, linestyle="--",
                            connectionstyle="arc3,rad=-0.20", mutation_scale=11), zorder=4)
ax.text(6.32, 4.78, "TLB 命中（快速路径：省去页表访存）", ha="center", va="center", fontsize=8.2,
        color="#000000", bbox=dict(facecolor="white", edgecolor="none", pad=2.0), zorder=6)

# Page fault diagonal arrow (dashed/solid black)
ax.annotate("", xy=(3.75, 1.63), xytext=(6.15, 2.72), arrowprops=a_dash, zorder=4)
ax.text(4.95, 2.18, "Valid=0 触发缺页中断", ha="center", va="center", fontsize=7.8, color="#000000",
        bbox=dict(facecolor="white", edgecolor="none", pad=1.8), zorder=6)

ax.annotate("", xy=(5.38, 0.98), xytext=(4.82, 0.98), arrowprops=a_solid)
ax.annotate("", xy=(8.23, 0.98), xytext=(7.67, 0.98), arrowprops=a_solid)
ax.annotate("", xy=(9.30, 2.72), xytext=(9.30, 1.62), arrowprops=a_solid)

save300("capstone_mmu_flow.png")


# ==============================================================================
# 3. Cross-Device Async IRQ & ESP32 UML Sequence Diagram (capstone_irq_seq.png)
# ==============================================================================
fig, ax = plt.subplots(figsize=(9.4, 4.75))
ax.set_xlim(0, 10.6)
ax.set_ylim(0, 5.55)
ax.axis("off")

actors = [
    (1.30, "MY-Kernel 内核\n(Mac mini :8000)", "#E8E8E8"),
    (4.00, "Cudy TR1200\n(OpenWrt :9000)", "#FFFFFF"),
    (6.70, "玩客云 128G\n(Swap :9002)", "#FFFFFF"),
    (9.30, "ESP32-S3\n(教室物理外设)", "#FFFFFF"),
]
for x, lbl, bg in actors:
    b = patches.Rectangle((x - 1.02, 4.76), 2.04, 0.66, facecolor=bg, edgecolor="#000000", linewidth=1.15, zorder=3)
    ax.add_patch(b)
    ax.text(x, 5.09, lbl, ha="center", va="center", fontsize=8.2, fontweight="bold", color="#000000", zorder=4)
    ax.plot([x, x], [0.22, 4.74], color="#444444", linestyle="--", lw=0.95, zorder=1)


def seq_msg(x1, x2, y, txt, dashed=False):
    ls = "--" if dashed else "-"
    ax.annotate("", xy=(x2, y), xytext=(x1, y),
                arrowprops=dict(arrowstyle="-|>", color="#000000", lw=1.2, linestyle=ls, mutation_scale=10), zorder=4)
    ax.text((x1 + x2) / 2, y + 0.13, txt, ha="center", va="bottom", fontsize=7.8, color="#000000",
            bbox=dict(facecolor="white", edgecolor="none", pad=1.6), zorder=6)


seq_msg(1.30, 4.00, 4.20, "① 进程执行 INPUT/OUTPUT → TCP IO_REQ（进程转 BLOCKED）", dashed=False)
seq_msg(4.00, 1.30, 3.50, "② 路由器 LED 物理闪烁 + 采集 load/rx/ARP → 回传 IRQ_DONE (:9001)", dashed=True)
seq_msg(1.30, 6.70, 2.80, "③ 缺页置换 Dirty=1 → TCP WRITE_PAGE 真实写入 128G virtual_disk.img", dashed=False)
seq_msg(6.70, 1.30, 2.10, "④ fsync 落盘完成 → 返回 OK（更新脏页写回统计）", dashed=True)
seq_msg(9.30, 1.30, 1.40, "⑤ 教室按下物理 BOOT 键 → 串口桥接 POST /api/process/spawn（注入 PID #6）", dashed=False)
seq_msg(1.30, 9.30, 0.68, "⑥ 内核状态实时同步 → 驱动 WS2812 RGB 灯（蓝=运行 / 黄=阻塞 / 红=缺页）", dashed=True)

save300("capstone_irq_seq.png")


# ==============================================================================
# 4. Dual-Panel B&W Hatched Benchmark Chart (capstone_ossim.png)
# ==============================================================================
cmp_data = json.loads((OUTPUTS / "ossim_compare.json").read_text(encoding="utf-8"))
thr = cmp_data["thrashing"]
algos = [r["algorithm"] for r in thr]
pf = [r["page_faults"] for r in thr]
rep = [r["page_replacements"] for r in thr]
wb = [r["dirty_writebacks"] for r in thr]
tlb = [r["tlb_hit_rate"] for r in thr]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 3.75), gridspec_kw={"width_ratios": [1.35, 1]})
x = np.arange(len(algos))
w = 0.25

b1 = ax1.bar(x - w, pf,  w, label="缺页中断次数", color="#333333", edgecolor="#000000", linewidth=0.8)
b2 = ax1.bar(x,     rep, w, label="页面置换次数", color="#D9D9D9", edgecolor="#000000", linewidth=0.8, hatch="///")
b3 = ax1.bar(x + w, wb,  w, label="脏页写回磁盘", color="#FFFFFF", edgecolor="#000000", linewidth=0.8, hatch="...")
ax1.set_xticks(x)
ax1.set_xticklabels(algos, fontsize=9.5, color="#000000")
ax1.set_ylabel("次数", fontsize=9.5, color="#000000")
ax1.set_ylim(0, max(pf) + 5)
ax1.yaxis.set_major_locator(MaxNLocator(integer=True))
ax1.set_xlabel("(a) Thrashing 8 帧基准：缺页 / 置换 / 脏页写回", fontsize=9.2, color="#000000", labelpad=6)
ax1.grid(axis="y", linestyle=":", alpha=0.55, color="#888888")
ax1.set_axisbelow(True)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)
ax1.legend(frameon=False, fontsize=8.2, loc="upper center", ncol=3)
for bars in (b1, b2, b3):
    for bar in bars:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.35, f"{int(h)}", ha="center", va="bottom",
                 fontsize=8.5, color="#000000")

b4 = ax2.bar(algos, tlb, width=0.44, color=["#FFFFFF", "#D9D9D9", "#4D4D4D"],
             edgecolor="#000000", linewidth=0.8)
b4[0].set_hatch("...")
b4[1].set_hatch("///")
ax2.set_ylabel("TLB 命中率 (%)", fontsize=9.5, color="#000000")
ax2.set_ylim(0, max(tlb) + 6)
ax2.set_xlabel("(b) 同负载 TLB 快表命中率对比", fontsize=9.2, color="#000000", labelpad=6)
ax2.grid(axis="y", linestyle=":", alpha=0.55, color="#888888")
ax2.set_axisbelow(True)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)
for bar in b4:
    h = bar.get_height()
    ax2.text(bar.get_x() + bar.get_width() / 2, h + 0.55, f"{h:.2f}%", ha="center", va="bottom",
             fontsize=8.6, color="#000000")

save300("capstone_ossim.png")
print("JOURNAL_BW_300DPI_CHARTS_READY")
