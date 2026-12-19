"""Generate 4 additional clean high-res diagrams for Capstone, Lab 1, Lab 2, and Lab 5."""
from __future__ import annotations

from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches

plt.rcParams["font.sans-serif"] = ["PingFang HK", "Heiti TC", "Hiragino Sans GB", "Arial Unicode MS", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

CHARTS = Path(__file__).resolve().parent / "charts"
CHARTS.mkdir(parents=True, exist_ok=True)


def save(name: str) -> None:
    plt.tight_layout()
    plt.savefig(CHARTS / name, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close()


# 1. Capstone 4-Device Distributed Architecture Diagram
fig, ax = plt.subplots(figsize=(8.6, 4.4))
ax.set_xlim(0, 10)
ax.set_ylim(0, 5.4)
ax.axis("off")

def draw_box(x, y, w, h, title, lines, fc, ec):
    rect = patches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.12,rounding_size=0.18", facecolor=fc, edgecolor=ec, linewidth=1.8)
    ax.add_patch(rect)
    ax.text(x + w/2, y + h - 0.30, title, ha="center", va="center", fontsize=10.5, fontweight="bold", color="#0f172a")
    ax.text(x + w/2, y + h/2 - 0.18, "\n".join(lines), ha="center", va="center", fontsize=8.5, color="#334155", linespacing=1.45)

draw_box(3.3, 2.9, 3.4, 2.0, "Mac mini 主机 (192.168.1.124)",
         ["OS-Sim 异步内核 (:8000 / IRQ :9001)", "MLFQ / 动态优先级 · 页表 / TLB / 置换", "MuyokOS 个人桌面 (:8088)", "408实验套件 · Docker商店 · PTY终端"],
         "#eff6ff", "#2563eb")

draw_box(0.2, 0.3, 2.9, 1.85, "玩客云 WS1608 (.158)",
         ["Armbian Debian 12 + 128G", "远程 Swap 块设备 (:9002)", "virtual_disk.img 脏页落盘", "Docker 容器宿主机 / Mini-NAS"],
         "#ecfdf5", "#059669")

draw_box(3.55, 0.3, 2.9, 1.85, "Cudy TR1200 (.150)",
         ["OpenWrt 24.10 (16MB 闪存)", "socat+ash I/O 守护 (:9000)", "接收 IO_REQ · 闪烁物理 LED", "回传真实路由负载 IRQ_DONE"],
         "#fefce8", "#ca8a04")

draw_box(6.9, 0.3, 2.9, 1.85, "ESP32-S3-WROOM-1",
         ["MicroPython (16MB/8MB)", "教室 USB 桥接 ↔ 校园网", "BOOT 键注入真实 IRQ 进程", "WS2812 RGB 实时映射内核态"],
         "#f0fdfa", "#0d9488")

# Arrows
arrow_kw = dict(arrowstyle="<|-|>", color="#475569", lw=1.6, mutation_scale=13)
ax.annotate("", xy=(2.0, 2.25), xytext=(4.0, 2.9), arrowprops=arrow_kw)
ax.text(2.45, 2.65, "TCP :9002\nSwap/NAS", fontsize=8, ha="center", color="#047857", fontweight="bold")

ax.annotate("", xy=(5.0, 2.25), xytext=(5.0, 2.9), arrowprops=arrow_kw)
ax.text(5.75, 2.55, "TCP :9000/:9001\nIO_REQ / IRQ_DONE", fontsize=8, ha="center", color="#a16207", fontweight="bold")

ax.annotate("", xy=(8.0, 2.25), xytext=(6.0, 2.9), arrowprops=arrow_kw)
ax.text(7.65, 2.65, "HTTP 桥接\nIRQ / RGB", fontsize=8, ha="center", color="#0f766e", fontweight="bold")

ax.set_title("OS-Sim & MuyokOS 四设备异构分布式操作系统实验平台架构图", fontsize=12, fontweight="bold", pad=6)
save("capstone_arch.png")

# 2. Lab 1 Seven-State Process Transition Diagram
fig, ax = plt.subplots(figsize=(8.2, 4.3))
ax.set_xlim(0, 10)
ax.set_ylim(0, 5.2)
ax.axis("off")

nodes1 = {
    "NEW": (1.0, 4.1, "创建\nNew", "#f1f5f9", "#475569"),
    "RA":  (3.6, 3.0, "活动就绪\nReady-Active", "#eff6ff", "#2563eb"),
    "RS":  (7.4, 3.0, "静止就绪\nReady-Suspend", "#fef3c7", "#d97706"),
    "RUN": (5.5, 4.3, "执行\nRunning", "#dcfce7", "#16a34a"),
    "BA":  (3.6, 1.0, "活动阻塞\nBlocked-Active", "#fee2e2", "#dc2626"),
    "BS":  (7.4, 1.0, "静止阻塞\nBlocked-Suspend", "#fce7f3", "#db2777"),
    "END": (9.0, 4.3, "终止\nTerminated", "#e2e8f0", "#334155"),
}
for k, (x, y, txt, fc, ec) in nodes1.items():
    box = patches.FancyBboxPatch((x-0.85, y-0.42), 1.7, 0.84, boxstyle="round,pad=0.06,rounding_size=0.16", facecolor=fc, edgecolor=ec, lw=1.6)
    ax.add_patch(box)
    ax.text(x, y, txt, ha="center", va="center", fontsize=8.8, fontweight="bold", color="#0f172a")

def arr(p1, p2, label, dx=0, dy=0, rad=0.0):
    ax.annotate("", xy=p2, xytext=p1, arrowprops=dict(arrowstyle="-|>", color="#334155", lw=1.3, connectionstyle=f"arc3,rad={rad}", mutation_scale=11))
    mx, my = (p1[0]+p2[0])/2 + dx, (p1[1]+p2[1])/2 + dy
    ax.text(mx, my, label, fontsize=7.6, ha="center", va="center", color="#1e293b", bbox=dict(boxstyle="round,pad=0.12", fc="white", ec="none", alpha=0.85))

arr((1.85, 3.95), (2.75, 3.25), "许可(内存足)", -0.1, 0.25)
arr((1.85, 4.2), (6.55, 3.32), "许可(内存紧)", 0.0, 0.18, rad=-0.12)
arr((4.2, 3.42), (4.85, 4.05), "分派", -0.25, 0.1)
arr((4.95, 3.88), (4.35, 3.3), "时间片到", 0.35, -0.15)
arr((6.35, 4.3), (8.15, 4.3), "释放", 0, 0.22)
arr((5.2, 3.88), (3.85, 1.42), "请求I/O", -0.35, 0.0, rad=0.15)
arr((3.45, 1.42), (3.45, 2.58), "I/O完成", -0.45, 0.0)
arr((4.45, 3.15), (6.55, 3.15), "挂起(换出)", 0, 0.22)
arr((6.55, 2.85), (4.45, 2.85), "激活(换入)", 0, -0.22)
arr((4.45, 1.15), (6.55, 1.15), "挂起(换出)", 0, 0.22)
arr((6.55, 0.85), (4.45, 0.85), "激活(换入)", 0, -0.22)
arr((7.4, 1.42), (7.4, 2.58), "事件完成", 0.52, 0.0)
ax.set_title("图 1  含挂起状态的进程七状态转换模型", fontsize=11.5, fontweight="bold", pad=4)
save("exp1_states.png")

# 3. Lab 2 Exact 9-Node Precedence Graph (DAG)
fig, ax = plt.subplots(figsize=(7.6, 3.8))
ax.set_xlim(0, 10)
ax.set_ylim(0, 5)
ax.axis("off")

pos2 = {
    "P1": (1.0, 2.5), "P2": (3.0, 4.0), "P3": (3.0, 2.5), "P4": (3.0, 1.0),
    "P5": (5.2, 3.3), "P6": (5.2, 1.6), "P7": (6.0, 0.6),
    "P8": (7.4, 2.5), "P9": (9.0, 2.5),
}
edges2 = [
    ("P1","P2"),("P1","P3"),("P1","P4"),("P2","P5"),("P3","P5"),
    ("P4","P6"),("P4","P7"),("P5","P8"),("P6","P8"),("P8","P9"),("P7","P9")
]
for u, v in edges2:
    x1, y1 = pos2[u]; x2, y2 = pos2[v]
    dx, dy = x2 - x1, y2 - y1
    d = (dx**2 + dy**2)**0.5
    sx, sy = x1 + dx/d*0.42, y1 + dy/d*0.42
    ex, ey = x2 - dx/d*0.44, y2 - dy/d*0.44
    ax.annotate("", xy=(ex, ey), xytext=(sx, sy), arrowprops=dict(arrowstyle="-|>", color="#2563eb", lw=1.6, mutation_scale=12))
    ax.text((sx+ex)/2, (sy+ey)/2 + 0.14, f"S{u[1]}{v[1]}=0", fontsize=7.5, ha="center", color="#475569")

for k, (x, y) in pos2.items():
    c = patches.Circle((x, y), 0.38, facecolor="#eff6ff", edgecolor="#1d4ed8", lw=1.8)
    ax.add_patch(c)
    ax.text(x, y, k, ha="center", va="center", fontsize=10, fontweight="bold", color="#0f172a")
ax.set_title("图 1  实验 2 九进程前趋图与 11 个同步信号量映射", fontsize=11.5, fontweight="bold", pad=4)
save("exp2_dag.png")

# 4. Lab 5 Banker's Algorithm Available Vector Evolution Chart
fig, ax = plt.subplots(figsize=(7.2, 3.6))
stages = ["初始安全态\n(Available)", "P1请求[1,0,2]\n允许后", "P0请求[0,2,0]\n拒绝回滚后", "P1释放[3,0,2]\n回收后", "P0再请求[0,2,0]\n允许后"]
A = [3, 2, 2, 5, 5]
B = [3, 3, 3, 3, 1]
C = [2, 0, 0, 2, 2]
import numpy as np
x = np.arange(len(stages))
w = 0.24
ax.bar(x - w, A, w, label="资源 A", color="#3b82f6")
ax.bar(x,     B, w, label="资源 B", color="#10b981")
ax.bar(x + w, C, w, label="资源 C", color="#f59e0b")
ax.set_xticks(x)
ax.set_xticklabels(stages, fontsize=8.8)
ax.set_ylabel("系统可用资源数")
ax.set_title("银行家算法全过程系统可用资源 Available(A, B, C) 演变")
ax.grid(axis="y", linestyle="--", alpha=0.4)
ax.legend()
save("exp5_banker.png")

print("EXTRA_DIAGRAMS_READY")
