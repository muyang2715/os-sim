"""
Generate all 9 comprehensive, publication-grade NUIST (南京信息工程大学) Operating Systems
Lab Reports (.docx) with deep theory, step-by-step analysis, real execution outputs,
tables, embedded diagrams/charts, and complete runnable source code.
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Sequence

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
CODE_DIR = ROOT / "reports" / "code"
OUT_DIR = ROOT / "reports" / "outputs"
CHART_DIR = ROOT / "reports" / "charts"
DOCX_DIR = ROOT / "reports" / "docx"
DOCX_DIR.mkdir(parents=True, exist_ok=True)


def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_para_bottom_border(para) -> None:
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "12")
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), "1F2937")
    pBdr.append(bottom)
    pPr.append(pBdr)


def new_nuist_doc(exp_title: str) -> Document:
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(2.2)
        sec.right_margin = Cm(2.2)

    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor(0x1F, 0x29, 0x37)

    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h.paragraph_format.space_after = Pt(6)
    r = h.add_run("南京信息工程大学  实验（实习）报告")
    r.bold = True
    r.font.name = "黑体"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    r.font.size = Pt(18)
    r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

    m1 = doc.add_paragraph()
    m1.paragraph_format.space_after = Pt(3)
    m1.add_run(f"实验(实习)名称：  {exp_title}    ").bold = True
    m1.add_run("日期：2026年12月20日    得分：________    指导教师：________")

    m2 = doc.add_paragraph()
    m2.paragraph_format.space_after = Pt(10)
    m2.add_run("学院：______________  专业：______________  年级：______  班次：____  姓名：________  学号：____________")
    set_para_bottom_border(m2)
    return doc


def add_h1(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    r.bold = True
    r.font.name = "黑体"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    r.font.size = Pt(13)
    r.font.color.rgb = RGBColor(0x1E, 0x3A, 0x8A)


def add_h2(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(text)
    r.bold = True
    r.font.name = "黑体"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    r.font.size = Pt(11.2)
    r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)


def add_p(doc: Document, text: str, bold_prefix: str = "", indent: bool = True) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4.5)
    p.paragraph_format.line_spacing = 1.4
    if indent:
        p.paragraph_format.first_line_indent = Cm(0.74)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
    p.add_run(text)


def add_bullets(doc: Document, items: Sequence[str]) -> None:
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.line_spacing = 1.35
        if "：" in item[:22]:
            head, rest = item.split("：", 1)
            r1 = p.add_run(head + "：")
            r1.bold = True
            p.add_run(rest)
        else:
            p.add_run(item)


def add_table(doc: Document, headers: Sequence[str], rows: Sequence[Sequence[str]]) -> None:
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c, h in enumerate(headers):
        cell = tbl.rows[0].cells[c]
        set_cell_bg(cell, "DCE7F5")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(str(h))
        r.bold = True
        r.font.size = Pt(9.5)
    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            cell = tbl.rows[r_idx + 1].cells[c_idx]
            if r_idx % 2 == 1:
                set_cell_bg(cell, "F8FAFC")
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if len(str(val)) < 18 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(str(val))
            r.font.size = Pt(9.0)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_code_block(doc: Document, title: str, content: str) -> None:
    add_h2(doc, title)
    tbl = doc.add_table(rows=1, cols=1)
    tbl.style = "Table Grid"
    cell = tbl.rows[0].cells[0]
    set_cell_bg(cell, "F1F5F9")
    p = cell.paragraphs[0]
    p.paragraph_format.line_spacing = 1.12
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(content.strip())
    r.font.name = "Consolas"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    r.font.size = Pt(8.0)
    r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def add_chart(doc: Document, filename: str, caption: str, width_in: float = 5.7) -> None:
    img_path = CHART_DIR / filename
    if not img_path.is_file():
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(str(img_path), width=Inches(width_in))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_after = Pt(6)
    rc = cap.add_run(caption)
    rc.italic = True
    rc.font.size = Pt(9.2)
    rc.font.color.rgb = RGBColor(0x47, 0x55, 0x69)


# ==============================================================================
# REPORT 0: CAPSTONE (操作系统课程实践：模拟设计一个简单的操作系统)
# ==============================================================================
def build_capstone() -> Path:
    doc = new_nuist_doc("操作系统课程实践 —— 模拟设计一个简单的操作系统 (OS-Sim & MuyokOS)")
    cmp_data = json.loads((OUT_DIR / "ossim_compare.json").read_text(encoding="utf-8"))

    add_h1(doc, "1. 实践题目、背景动机与要求达成总览")
    add_p(
        doc,
        "操作系统是计算机系统中最核心的系统软件，向下直接管理处理器、内存、外存与外部 I/O 设备，向上为应用程序提供抽象、安全、并发的执行环境。在课堂学习过程中，进程状态机、多级反馈队列调度、请求分页、TLB 快表、页面置换与异步中断等概念往往较为抽象。传统的单机命令行模拟作业虽然能够验证算法逻辑，但缺乏对真实硬件中断、远程磁盘 Swap 块设备及多机网络协同的直观工程体验。",
    )
    add_p(
        doc,
        "为此，本次课程实践设计并实现了一套名为 OS-Sim 的分布式模拟操作系统内核，并在其上层构建了具有原生桌面交互体验的个人 WebOS 平台 —— MuyokOS。系统不仅完整覆盖实践指导书的全部最低要求，而且将实验室中四台异构物理硬件（Mac mini、玩客云 WS1608 Armbian 128G 节点、Cudy TR1200 OpenWrt 路由器、ESP32-S3-WROOM-1 微控制器）有机整合为一套可现场演示、可日常使用的完整系统。",
    )
    add_table(
        doc,
        ["实践最低要求条目", "本系统工程实现与实测验证指标", "达成度"],
        [
            ["至少 5 个并发进程", "内置 default/thrashing/io_intensive/homelab 四套 5+ 进程负载；支持网页端与 ESP32-S3 物理按键实时动态创建新进程", "超额达成 ✓"],
            ["读/写内存、输入/输出指令", "完整实现 READ、WRITE、INPUT、OUTPUT 四类指令，支持 16 位/32 位虚拟地址解析与脏页内容追踪", "完全满足 ✓"],
            ["运行、阻塞、就绪三态转换", "完整实现 READY / RUNNING / BLOCKED / TERMINATED 状态机，且阻塞唤醒由真实 TCP 外部中断驱动", "完全满足 ✓"],
            ["≥10 页、≥5 缺页、≥3 置换", "标准负载 31 次访存覆盖 12+ 独立虚拟页号，实测触发 24 次缺页中断、18 次页面置换与 7~8 次脏页写回", "大幅超越 ✓"],
            ["进程页表 + 快表 (TLB)", "每进程维护独立页表（Valid/Dirty/Ref 位与物理帧号）+ 全局 4 项 LRU 快表 (TLB)，实时展示命中流水线", "完全满足 ✓"],
            ["动态优先级 / MLFQ 调度", "同时实现多级反馈队列 (MLFQ, q=2/4/8) 与抢占式动态优先级（带老化机制），支持界面热切换", "双算法 ✓"],
            ["页面置换算法", "同时实现 FIFO、LRU、改进型 Clock 三种算法，内置一键多算法横向基准对比引擎", "三算法 ✓"],
            ["拓展：中断、设备与文件系统", "接入 TR1200 真实网络 I/O 中断、玩客云 128G 远程 Swap 块设备与个人网盘、ESP32-S3 物理按键中断与 RGB 状态灯", "硬核创新 ✓"],
        ],
    )

    add_h1(doc, "2. 系统总体架构与四设备异构硬件协同创新")
    add_p(
        doc,
        "区别于纯软件仿真，本系统的核心创新在于赋予每一台物理硬件不可替代的操作系统子系统职责，并通过标准 TCP/HTTP/WebSocket/USB 串口协议实现跨架构（ARM64 macOS + ARMv7 Linux + MIPS OpenWrt + Xtensa LX7 MicroPython）的真实协同：",
    )
    add_chart(doc, "capstone_arch.png", "图 1  OS-Sim & MuyokOS 四设备异构分布式操作系统实验平台架构图", width_in=5.9)
    add_table(
        doc,
        ["物理设备节点", "硬件规格与系统", "承担的 OS 子系统角色", "关键端口与协议"],
        [
            ["Mac mini\n(192.168.1.124)", "Apple Silicon\nmacOS", "OS-Sim 异步内核主机 + MuyokOS 桌面宿主，运行调度器、MMU、WebSocket 广播与 408 实验插件", "HTTP/WS :8000\nIRQ :9001\nWebOS :8088"],
            ["玩客云 WS1608\n(192.168.1.158)", "ARMv7 四核 / 1GB\nArmbian + 128G USB", "远程外存 Swap 块设备（持久化 virtual_disk.img 脏页写回）、128G 无线网盘、Docker 容器宿主机", "TCP Swap :9002\nSSH 免密管理"],
            ["Cudy TR1200\n(192.168.1.150)", "MT7628 / 16MB Flash\nOpenWrt 24.10", "外部 I/O 设备控制器，接收内核 IO_REQ 后闪烁物理 LED、采集真实路由负载与 ARP 客户端数并回传中断", "TCP I/O :9000\n回传 :9001"],
            ["ESP32-S3-WROOM-1\n(讲台手持外设)", "双核 240MHz / 16MB\nMicroPython v1.24", "真实物理硬件中断源与 OS 状态指示灯：按 BOOT 键注入进程；WS2812 RGB 实时映射内核运行/缺页/阻塞态", "USB 串口 115200\n校园网 HTTP 桥接"],
        ],
    )
    add_p(
        doc,
        "此外，为满足教室现场演示需求，我们在工作室母路由器（OpenWrt）上配置了 WAN 口 8088 与 8000 端口转发至 Mac mini（192.168.1.124）。演示时，教室内的 Windows 笔记本连入校园网后可直接访问 http://10.44.95.85:8088 操作工作室全部集群，同时将 ESP32-S3 通过 USB 插在讲台 Windows 上运行轻量桥接脚本 esp32/win_bridge.py，彻底规避单片机校园网网页认证难题，实现「教室讲台按物理键 ↔ 工作室四机实时响应」的跨网闭环。",
    )

    add_h1(doc, "3. 核心内核模块详细设计")
    add_h2(doc, "3.1 进程控制块 (PCB) 与进程生命周期状态机")
    add_p(
        doc,
        "在 kernel/models.py 中采用强类型 dataclass 定义进程控制块 ProcessControlBlock（PCB），完整记录进程的静态属性、动态调度信息与独立虚拟地址空间映射：",
    )
    add_table(
        doc,
        ["PCB 字段名", "类型", "核心作用说明"],
        [
            ["pid / name", "int / str", "进程全局唯一标识符与可读业务名称（如 MatrixCalc、ESP32-IRQ-1）"],
            ["state", "ProcessState", "当前状态：READY / RUNNING / BLOCKED / TERMINATED"],
            ["priority / mlfq_level", "int / int", "动态优先级数值（老化可调）与当前所在 MLFQ 队列层级（0/1/2）"],
            ["instructions / pc", "List[Instruction] / int", "指令序列（READ/WRITE/INPUT/OUTPUT）与当前程序计数器"],
            ["page_table", "Dict[int, PageTableEntry]", "进程私有页表，记录各 VPN 对应的物理帧号、有效位 V、脏位 D 与访问位 R"],
            ["wait_ticks / turnaround", "int / int", "累计就绪等待时间与完成周转时间，用于调度性能统计"],
        ],
    )

    add_h2(doc, "3.2 双模式处理器调度器 (MLFQ 与抢占式动态优先级)")
    add_p(
        doc,
        "调度器在 kernel/scheduler.py 中解耦实现，支持在不重启内核的前提下通过 API 热切换：",
    )
    add_bullets(doc, [
        "多级反馈队列调度 (MLFQ)：划分 L0（时间片 q=2）、L1（q=4）、L2（q=8）三级就绪队列。新到达进程首先进入 L0，优先获得短响应；若进程用完当前层级时间片仍未结束，则降级至下一队列，保证长计算型作业不饿死短交互任务；若进程因发起 INPUT/OUTPUT 主动阻塞，I/O 中断唤醒后保持在原高优先级队列，提升 I/O 密集型任务吞吐。",
        "抢占式动态优先级调度：每次时钟滴答（Tick）检测就绪队列最高优先级进程，若高于当前运行进程则立即抢占；同时对在就绪队列等待超过阈值（aging_interval）的进程动态提升优先级，从机制上杜绝低优先级进程饥饿。",
    ])

    add_h2(doc, "3.3 请求分页 MMU、LRU 快表与远程 Swap 脏页写回")
    add_p(
        doc,
        "kernel/memory.py 完整模拟了现代 CPU 内存管理单元（MMU）的地址翻译流水线（页大小 256B，物理帧数可配，默认 6~8 帧）：",
    )
    add_bullets(doc, [
        "步骤 1（地址拆分）：将指令中的十六进制虚拟地址（如 0x0550）拆分为虚拟页号 VPN = vaddr >> 8 与页内偏移 Offset = vaddr & 0xFF。",
        "步骤 2（快表查询）：优先检索全局 4 项全相联 LRU 快表（TLB），以 (pid, vpn) 为键；若命中则更新 LRU 顺序并直接得到物理帧号，避免查页表开销。",
        "步骤 3（页表查询与缺页判断）：TLB 未命中时查询当前进程私有页表。若有效位 Valid=1，则回填 TLB 并完成访存；若 Valid=0，则触发缺页中断（page_faults += 1）。",
        "步骤 4（页面置换与脏页写回）：当空闲帧耗尽时，按选定算法（FIFO 队首淘汰 / LRU 淘汰最久未用帧 / 改进型 Clock 按 (R=0,D=0)→(R=0,D=1) 四轮扫描）选出牺牲帧。若牺牲帧的脏位 Dirty=1，则调用 kernel/disk.py 通过 TCP 协议将 UTF-8 标记的页面数据真实写入玩客云 128G 外存的 virtual_disk.img 对应槽位，再更新被淘汰进程页表并换入新页。",
    ])

    add_h2(doc, "3.4 真实 TCP 外部 I/O 中断闭环与 ESP32-S3 双向硬件联动")
    add_p(
        doc,
        "内核通过 kernel/interrupt.py 建立本地异步 TCP 中断监听服务器（0.0.0.0:9001）。当进程执行 INPUT/OUTPUT 指令时，内核立刻将其挂入 BLOCKED 队列并向 Cudy TR1200（192.168.1.150:9000）发送 JSON 请求 IO_REQ；路由器端守护脚本 router_io_daemon.sh 触发板载物理 LED 闪烁，实时读取 /proc/loadavg、网卡收发字节数及 ARP 在线终端数，延时模拟外设处理后向 9001 端口回发 IRQ_DONE。内核收到中断后解除该进程阻塞状态并广播 WebSocket 快照。与此同时，ESP32-S3 外设插件每 0.6s 读取内核 /api/state，自动驱动板载 RGB 灯反映内核态（缺页闪红、阻塞亮黄、运行亮蓝、空闲亮绿）；讲台按下 ESP32 物理 BOOT 键时，自动调用 /api/process/spawn 注入真实硬件进程 ESP32-IRQ-N。",
    )

    add_h1(doc, "4. MuyokOS 个人桌面与 408 操作系统可视化实验套件")
    add_p(
        doc,
        "为了使项目超越一次性课程作业、具备长期学习与日常实用价值，本实践基于 FastAPI + 原生中性石墨灰（Graphite）与 macOS Squircle 视觉语言打造了 MuyokOS 个人 WebOS 桌面（webos/），设计了免重启自动发现的热插拔插件体系（webos/plugins/<id>/manifest.json + index.html + plugin.py），内置 13 款完整应用：",
    )
    add_table(
        doc,
        ["插件 / 应用名称", "所属类别", "核心功能与教学/实用价值"],
        [
            ["OS-Sim 内核监控台", "OS 核心", "实时展示四机拓扑、MLFQ/动态优先级队列、MMU 地址翻译、TLB/页框与多算法对比"],
            ["ESP32-S3 外设控制台", "硬件联动", "实时温度/堆内存遥测、WS2812 RGB 自动映射 OS-Sim 状态、BOOT 物理键注入进程"],
            ["PV 同步大题实验室", "408 考点", "6 合一：生产消费（含颠倒 P 死锁反例）、水果盘、读写者饥饿对比、前驱图 DAG、哲学家与 408 历年真题填空判卷"],
            ["银行家算法实验室", "408 考点", "在线编辑 Max/Allocation/Available、单步安全序列推演、4 步动态请求试探与资源分配图"],
            ["磁盘与索引实验室", "408 考点", "FCFS/SSTF/SCAN/C-SCAN/LOOK/C-LOOK 寻道轨迹动画对比 + UNIX 混合索引 Inode 访盘计算器"],
            ["内存与页表实验室", "408 考点", "32 位虚拟地址二级页表二进制位拆分计算器 + 512KB 动态分区 FF/BF/WF 碎片可视化"],
            ["应用市场 (Docker+插件)", "日常实用", "直连玩客云真实 Docker 引擎一键部署/启停/看日志（已接管 OpenList/Gopeed）+ 一键生成插件脚手架"],
            ["运维终端 (真实 PTY)", "日常实用", "基于 Python pty + 本地化 xterm.js，一键免密切换 Mac mini / 玩客云 / TR1200 交互终端"],
            ["128G 文件云盘 / 手机快传 / 路由工具 / 剪贴板", "日常实用", "基于玩客云 128G 盘实现跨设备文件流式预览、扫码传图、局域网 ARP 扫描、WOL 远程唤醒与文本同步"],
        ],
    )

    add_h1(doc, "5. 实验验证、多算法性能对比与自动化测试")
    add_h2(doc, "5.1 标准负载与抖动基准负载实测数据")
    rows_d = [[r["algorithm"], str(r["total_ticks"]), f"{r['tlb_hit_rate']:.2f}%", str(r["page_faults"]),
               f"{r['page_fault_rate']:.2f}%", str(r["page_replacements"]), str(r["dirty_writebacks"])] for r in cmp_data["default"]]
    add_table(doc, ["标准负载 (6帧) 算法", "总Tick", "TLB命中率", "缺页次数", "缺页率", "置换次数", "脏页写回"], rows_d)

    rows_t = [[r["algorithm"], str(r["total_ticks"]), f"{r['tlb_hit_rate']:.2f}%", str(r["page_faults"]),
               f"{r['page_fault_rate']:.2f}%", str(r["page_replacements"]), str(r["dirty_writebacks"])] for r in cmp_data["thrashing"]]
    add_table(doc, ["抖动基准 (8帧) 算法", "总Tick", "TLB命中率", "缺页次数", "缺页率", "置换次数", "脏页写回"], rows_t)

    add_chart(doc, "capstone_ossim.png", "图 2  OS-Sim 多页面置换算法在 Thrashing 8 帧基准负载下的实测性能对比")
    add_p(
        doc,
        "实验数据深度分析：① 在 6 帧标准负载下，三种算法均产生 24 次缺页、18 次置换，但改进型 Clock 将脏页写回磁盘次数从 FIFO/LRU 的 8 次降至 7 次，减少外存写盘负担；② 在 8 帧抖动基准负载下，改进型 Clock 凭借对访问位 (R) 与修改位 (D) 的四类优先级扫描，不仅使缺页次数从 15 次降至 14 次、置换从 7 次降至 6 次，还将脏页写回从 3 次降至 2 次，同时 TLB 命中率由 FIFO 的 17.39% 提升至 21.74%，验证了改进型 Clock 在兼顾时间局部性与磁盘写回代价方面的工程优越性。",
    )

    add_h2(doc, "5.2 自动化单元测试验证矩阵 (pytest 8/8 通过)")
    add_table(
        doc,
        ["测试用例名称", "验证目标与断言内容", "结果"],
        [
            ["test_kernel_core_and_paging_requirements[FIFO/LRU/CLOCK]", "参数化验证三算法均满足 ≥5 进程、四类指令、≥10 VPN、≥5 缺页、≥3 置换与脏页落盘", "PASSED ✓"],
            ["test_dynamic_priority_scheduler", "验证抢占式动态优先级调度与老化防饥饿机制正常完成全部进程", "PASSED ✓"],
            ["test_real_tcp_io_interrupt_roundtrip", "启动真实本地模拟路由器 TCP 服务，验证 IO_REQ→IRQ_DONE 异步阻塞唤醒闭环", "PASSED ✓"],
            ["test_fastapi_endpoints_and_websocket", "验证 /api/state、/api/control/*、/api/compare 与 /ws/monitor 实时推送", "PASSED ✓"],
            ["test_remote_swap_block_server_roundtrip", "验证 swap_daemon 块设备 TCP 读写一致性与脏页内容落盘持久化", "PASSED ✓"],
            ["test_webos_desktop_plugins_drive_and_wol", "验证 MuyokOS 桌面渲染、插件热发现、文件云盘上传下载与 WOL 魔术包接口", "PASSED ✓"],
        ],
    )

    add_h1(doc, "6. 问题分析与工程排查解决实录")
    add_bullets(doc, [
        "1. OpenWrt 16MB 闪存空间不足导致 Python 无法安装：尝试在 Cudy TR1200 安装 python3-light 时报错仅剩 6592KB（需 9420KB）。排查后放弃重型运行时，改用仅 100KB 的 socat 搭配原生 Ash Shell 编写 router_io_daemon.sh，并用 start-stop-daemon 后台托管，圆满实现零 Python 依赖的真实路由器 I/O 中断服务。",
        "2. BusyBox socat EXEC 传参丢失问题：在 OpenWrt 上 socat 的 EXEC 模式无法按预期传递多参数给子脚本。定位后改用 SYSTEM:${SELF_PATH} --handle 机制，成功稳定解析内核发来的 IO_REQ JSON 并回发 IRQ_DONE。",
        "3. OpenWrt Dropbear SSH 拒绝 ed25519 公钥：配置运维终端免密连接 TR1200 时持续报 Permission denied。经 ssh -v 与路由器 logread 排查，发现 16MB 精简版 Dropbear 仅编译了 RSA 支持。遂生成专用 2048 位 RSA 密钥并配置 ~/.ssh/config，实现三台设备全部一键免密终端。",
        "4. 动态插件加载导致 Pydantic v2 校验报 500 异常：新增 esp32_hub 插件后 POST /command 返回 500（TypeAdapter is not fully defined）。定位根因为 importlib.util 加载动态模块时未提前写入 sys.modules，导致 Pydantic 解析 from __future__ import annotations 失败。在 webos/app.py 中补全 sys.modules[mod_name] = mod 后彻底根治。",
        "5. 本地代理劫持内网 HTTP 桥接导致 502 错误：运行 esp32/win_bridge.py 访问 127.0.0.1:8088 时报 HTTP 502。分析为系统环境变量 http_proxy 劫持了 urllib.request 请求。改用 urllib.request.build_opener(ProxyHandler({})) 强制直连内网，同时兼容教室 Windows 环境。",
        "6. 玩客云服务持久化与国内 Docker 镜像拉取超时：在玩客云上通过 systemd 注册 os-sim-swap.service 实现开机自启与崩溃自动拉起，并在 /etc/docker/daemon.json 中配置国内镜像源且将 data-root 迁至 128G 外接盘 /mnt/data/docker，避免撑爆 8GB 板载 eMMC。",
    ])

    add_h1(doc, "7. 实践总结与未来展望")
    add_p(
        doc,
        "本次课程实践历时多轮架构迭代，从满足课程指标的内核原型，逐步演进为集成了四台真实物理硬件、完整 408 考研实验套件、Docker 应用市场与交互式终端的个人操作系统平台。通过亲手实现调度器、分页 MMU、远程块设备、异步中断与单片机硬件联动，我对操作系统「向下抽象硬件、向上服务应用」的本质有了远超书本的深刻体会。未来可进一步引入虚拟文件系统（VFS）权限模型、多用户登录鉴权以及多核 SMP 调度模拟，让 MuyokOS 成为长期陪伴学习与开发的个人数字工作台。",
    )

    add_h1(doc, "8. 附录：核心模块关键代码节选")
    add_code_block(
        doc,
        "8.1 ESP32-S3-WROOM-1 MicroPython 物理中断与 RGB 状态灯固件 (esp32/main.py)",
        (ROOT / "esp32" / "main.py").read_text(encoding="utf-8"),
    )

    out = DOCX_DIR / "0_操作系统课程实践_模拟设计一个简单的操作系统.docx"
    doc.save(out)
    return out


# ==============================================================================
# LABS 1 - 8 (DEEP, RICH, STRUCTURED REPORTS)
# ==============================================================================
def build_lab1() -> Path:
    doc = new_nuist_doc("1. 进程的状态转换")

    add_h1(doc, "1. 实验目的与背景原理")
    add_bullets(doc, [
        "深入理解进程生命周期中各基本状态（创建、就绪、执行、阻塞、终止）的语义边界与转换触发事件；",
        "掌握引入外存对换（Swapping）后的七状态模型，重点理解「活动就绪/静止就绪」「活动阻塞/静止阻塞」之间的挂起与激活机理；",
        "通过编程设计进程控制块（PCB）与状态机引擎，实现内存紧张自动挂起、内存充足自动激活及非法状态转换拦截。",
    ])
    add_p(
        doc,
        "在多道程序操作系统中，进程并发执行但物理内存容量有限。当系统中同时存在大量处于阻塞态或低优先级就绪态的进程时，如果将它们全部常驻主存，会导致可用内存枯竭、缺页率飙升甚至系统抖动。引入挂起（Suspend）状态后，中级调度器（内存调度器）可以将暂时不需要运行的进程映像换出到外存对换区（Swap），释放主存给活跃进程；待内存充裕或该进程急需执行时再通过激活（Activate）重新换入主存。",
    )

    add_h1(doc, "2. 第一部分：含挂起状态的七状态转换图设计")
    add_chart(doc, "exp1_states.png", "图 1  包含创建、终止与挂起状态的进程七状态转换模型", width_in=5.8)
    add_table(
        doc,
        ["序号", "源状态", "目标状态", "触发条件与内核动作"],
        [
            ["1", "创建 (New)", "活动就绪", "作业许可且当前剩余主存 ≥ 进程需求内存，分配主存并入活动就绪队列"],
            ["2", "创建 (New)", "静止就绪", "作业许可但主存紧张，直接在外存建立映像并入静止就绪队列"],
            ["3", "活动就绪", "执行 (Running)", "短期调度器（CPU 调度）选中并分派处理器"],
            ["4", "执行", "活动就绪", "分配的时间片耗尽，或有更高优先级进程到达引发抢占"],
            ["5", "执行", "活动阻塞", "进程发起 I/O 请求、等待信号量或等待子进程事件，主动让出 CPU"],
            ["6", "执行", "终止 (Terminated)", "进程执行完毕或发生致命异常，回收主存、文件描述符与 PCB"],
            ["7", "活动阻塞", "活动就绪", "所等待的 I/O 操作完成或资源可用，中断处理程序唤醒该进程"],
            ["8", "活动就绪", "静止就绪", "内存紧张或用户挂起，中级调度将进程换出至外存"],
            ["9", "静止就绪", "活动就绪", "内存恢复充足，中级调度将高优先级静止就绪进程换入主存"],
            ["10", "活动阻塞", "静止阻塞", "内存紧张时优先将已阻塞且无法运行的进程换出外存以释放 RAM"],
            ["11", "静止阻塞", "活动阻塞", "内存充足且预期其等待事件即将完成，提前激活换入内存"],
            ["12", "静止阻塞", "静止就绪", "进程仍在外存挂起，但其等待的 I/O 事件已完成，转入静止就绪"],
        ],
    )

    add_h1(doc, "3. 第二部分：程序实现与核心数据结构")
    add_p(
        doc,
        "本实验使用 Python 实现完整的七状态进程管理器 ProcessStateManager，设定物理内存上限为 512MB。核心数据结构包括：ProcState 枚举、VALID_TRANSITIONS 合法转换字典（确保任何非法跃迁如「阻塞→执行」均被拦截）、PCB 数据类（记录 pid、name、priority、mem_mb、state 与状态轨迹 history）。",
    )
    add_bullets(doc, [
        "内存紧张挂起策略（simulate_memory_pressure）：优先遍历并挂起「活动阻塞」进程（因为其本来就无法使用 CPU，换出收益最高、代价最小）；若内存占用仍高于 50% 水位线，再按优先级从低到高挂起「活动就绪」进程。",
        "内存恢复激活策略（simulate_memory_recovery）：当有进程终止释放主存后，按优先级从高到低依次激活「静止就绪」与「静止阻塞」进程，直至逼近内存上限。",
    ])

    add_h1(doc, "4. 第三部分：实验运行结果与深度分析")
    add_code_block(doc, "4.1 自动模拟运行输出日志", (OUT_DIR / "exp1_process_states.txt").read_text(encoding="utf-8"))
    add_h2(doc, "4.2 实验结果剖析")
    add_p(
        doc,
        "从运行日志可以清晰观察到完整的七状态闭环：① 依次创建 P1(192MB)、P2(192MB) 后主存占用 384/512MB，随后创建 P3(192MB) 时因 384+192 > 512MB，系统自动将 P3 置入「静止就绪」而非拒绝创建；② P1 执行并请求 I/O 进入「活动阻塞」后，触发内存紧张，中级调度优先将 P1 挂起为「静止阻塞」，使主存占用立降 192MB；③ P1 在外存挂起期间 I/O 完成，直接发生「静止阻塞 → 静止就绪」转换；④ P2 执行完毕释放内存后，主存降至 0MB，激活策略按优先级将 P1 与 P3 顺利换入「活动就绪」，最终 P1 完成调度并终止。",
    )
    add_h2(doc, "4.3 挂起状态对系统性能的影响与实际应用场景")
    add_bullets(doc, [
        "性能权衡（内存利用率 vs 对换开销）：合理挂起可提高并发度、防止活跃进程陷入颠簸（Thrashing）；但若挂起阈值设置过激，会导致进程频繁在主存与外存间换入换出，造成磁盘 I/O 瓶颈与响应延迟上升。",
        "Linux / macOS 虚拟内存对换与 zram：本人在玩客云 WS1608（1GB RAM）部署服务时，开启了 490MB zram 压缩内存与外接 128G 硬盘 Swap，正是挂起换出机制的真实工程体现。",
        "终端作业控制与移动端后台冻结：Shell 中 Ctrl+Z 发送 SIGTSTP 挂起进程、fg/bg 激活恢复；Android/iOS 将切入后台的 App 冻结并回收内存，均属于挂起状态在现代 OS 中的典型应用。",
    ])

    add_h1(doc, "5. 附录：完整实现代码")
    add_code_block(doc, "exp1_process_states.py", (CODE_DIR / "exp1_process_states.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "1_进程的状态转换.docx"
    doc.save(out)
    return out


def build_lab2() -> Path:
    doc = new_nuist_doc("2. 进程同步")

    add_h1(doc, "1. 实验目的与背景原理")
    add_bullets(doc, [
        "理解并发环境下进程互斥（Mutual Exclusion）与同步（Synchronization）的本质区别与必要性；",
        "掌握 Dijkstra 信号量机制中 P（wait/acquire）与 V（signal/release）原子操作的语义；",
        "学会利用信号量保护临界区消除竞态条件，并能将任意复杂有向无环前趋图（DAG）准确转化为信号量同步代码。",
    ])
    add_p(
        doc,
        "并发进程在共享内存或外设时，若缺乏互斥控制，对共享变量的「读取-修改-写回」非原子操作会因时钟中断切换导致更新丢失（Lost Update）。而同步则用于协调多个进程之间的先后执行次序。对于整型信号量 S，初值含义决定了其用途：互斥信号量初值通常为 1；表示前趋约束的同步信号量初值必须为 0，前驱进程完成后执行 V(S) 将其加 1，后继进程执行前调用 P(S) 阻塞等待直至信号量大于 0。",
    )

    add_h1(doc, "2. 实验任务设计与信号量映射")
    add_h2(doc, "2.1 任务 1：多进程临界区互斥对比实验")
    add_p(
        doc,
        "创建 5 个并发工作线程，每个线程对共享变量执行 200 次累加（理论总和 1000），在读与写之间引入 0.1ms 调度窗口模拟临界区被打断。分别运行「无锁保护」与「初值为 1 的信号量 mutex 保护」两组实验进行定量对比。",
    )
    add_h2(doc, "2.2 任务 2：9 节点前趋图（DAG）信号量同步设计")
    add_p(
        doc,
        "严格按照实验指导书给出的 9 进程前趋图，梳理出全部 11 条有向依赖边，并为每条边分配一个初值为 0 的同步信号量：",
    )
    add_chart(doc, "exp2_dag.png", "图 1  实验 2 九进程前趋图与 11 个同步信号量映射关系", width_in=5.6)
    add_table(
        doc,
        ["进程节点", "执行前需执行的 P 操作（等待前驱）", "执行后需执行的 V 操作（释放后继）"],
        [
            ["P1", "无（起始节点）", "V(S12), V(S13), V(S14)"],
            ["P2", "P(S12)", "V(S25)"],
            ["P3", "P(S13)", "V(S35)"],
            ["P4", "P(S14)", "V(S46), V(S47)"],
            ["P5", "P(S25), P(S35)", "V(S58)"],
            ["P6", "P(S46)", "V(S68)"],
            ["P7", "P(S47)", "V(S79)"],
            ["P8", "P(S58), P(S68)", "V(S89)"],
            ["P9", "P(S89), P(S79)", "无（汇聚终点）"],
        ],
    )

    add_h1(doc, "3. 实验运行结果与深度分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp2_sync_dag.txt").read_text(encoding="utf-8"))
    add_h2(doc, "3.2 结果分析与思考")
    add_bullets(doc, [
        "任务 1 竞态验证：无互斥保护时 5 个线程几乎同时读到旧值并覆盖写回，最终结果仅剩 200（丢失 80% 写入）；使用 mutex=1 后严格等于 1000，直观证明临界区互斥保护（空闲让进、忙则等待、有限等待、让权等待）的重要性。",
        "任务 2 偏序并发性：为排除「按启动顺序碰巧有序」的假象，实验故意按 P9→P8→…→P1 倒序启动全部 9 个线程，并为各节点配置不同耗时。实测序列 P1→P4→P2→P3→P6→P7→P5→P8→P9 中，无依赖分支（如 P2/P3/P4、P6/P7/P5）实现了真正的并发重叠，而全部 11 条前趋边均 100% 满足拓扑偏序。",
        "常见易错点总结：当一个节点存在多个后继（如 P1→P2/P3/P4 或 P4→P6/P7）时，切忌复用同一个信号量连续 V 多次，否则同一后继可能误消耗本属于兄弟节点的信号，必须严格做到「一边一信号量」。",
    ])

    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp2_sync_dag.py", (CODE_DIR / "exp2_sync_dag.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "2_进程同步.docx"
    doc.save(out)
    return out


def build_lab3() -> Path:
    doc = new_nuist_doc("3. 经典问题的解决")

    add_h1(doc, "1. 实验目的与背景原理")
    add_bullets(doc, [
        "掌握使用信号量与互斥锁解决生产者-消费者、哲学家就餐、读者-写者三类操作系统经典同步问题的方法；",
        "深入分析并发程序设计中死锁（Deadlock）与饥饿（Starvation）的成因；",
        "总结 408 操作系统 PV 设计题的通用建模范式（互斥关系、同步关系、资源限流与公平排队）。",
    ])

    add_h1(doc, "2. 三大经典问题建模与防死锁/防饥饿设计")
    add_table(
        doc,
        ["经典问题", "信号量定义与初值", "关键同步/互斥逻辑与防坑要点"],
        [
            ["任务 1：\n生产者-消费者", "empty = 4 (空槽数)\nfull = 0 (满槽数)\nmutex = 1 (缓冲互斥)", "生产者：P(empty)→P(mutex)→放数据→V(mutex)→V(full)。\n铁律：同步 P 必须在互斥 P 之前！若颠倒顺序，缓冲区满时生产者持 mutex 阻塞于 P(empty)，消费者阻塞于 P(mutex)，立即死锁。"],
            ["任务 2：\n哲学家就餐", "chopsticks[0..4] = 1\n(5 根筷子互斥资源)", "若 5 人同时先拿左筷再拿右筷，满足互斥、占有且等待、不可剥夺、循环等待 4 条件必然死锁。\n本实验采用奇偶号破环法（奇数先左后右，偶数先右后左），直接破坏「循环等待」条件，保证至少一人能顺利凑齐一双筷子。"],
            ["任务 3：\n读者-写者\n(读写公平)", "rw = 1 (文件互斥)\nmutex = 1 (count互斥)\nw = 1 (公平队列锁)\ncount = 0 (在读人数)", "传统「读者优先」方案在读者源源不断到来时会导致写者永久饥饿。\n本实验增设公平队列信号量 w=1：写者申请 P(w) 后，后续新读者会被拦在 P(w) 外排队，待当前在读读者全部退出后写者立即获得 rw 写入，实现先来先服务公平性。"],
        ],
    )

    add_h1(doc, "3. 实验运行结果与分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp3_classic_sync.txt").read_text(encoding="utf-8"))
    add_h2(doc, "3.2 实验现象分析与拓展思考")
    add_bullets(doc, [
        "生产者-消费者验证：2 个生产者与 2 个消费者并发读写容量为 4 的有界缓冲区，日志显示缓冲区占用始终严格保持在 [0, 4] 区间内，无溢出、无空取、无数据错乱。",
        "哲学家就餐验证：5 位哲学家采用奇偶错序拿筷后，全部顺利完成 2 轮就餐（进餐次数 [2, 2, 2, 2, 2]），无任何一人陷入永久等待。除此之外，限制最多 4 人同时拿筷（sem=4）或加全局取筷锁（AND 型信号量）同样可破除死锁。",
        "读者-写者公平性验证：R1、R2 并发读取 v0 期间 W1 到达并进入 w 队列；随后到达的 R3 被 w=1 拦截，直到 R1、R2 离开后 W1 率先将文档更新为 v1，接着 R3 读到最新 v1，最后 W2 更新为 v2，完美消除了写者饥饿。",
    ])

    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp3_classic_sync.py", (CODE_DIR / "exp3_classic_sync.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "3_经典问题的解决.docx"
    doc.save(out)
    return out


def build_lab4() -> Path:
    doc = new_nuist_doc("4. 进程调度")

    add_h1(doc, "1. 实验目的与背景原理")
    add_bullets(doc, [
        "掌握多级反馈队列（MLFQ）、最早截止时间优先（EDF）与最低松弛度优先（LLF）三种调度算法的核心思想与实现逻辑；",
        "深入理解实时系统中「优先级倒置（Priority Inversion）」的触发机理及其对硬实时截止期的致命危害；",
        "编程实现优先级继承协议（Priority Inheritance Protocol, PIP），定量验证其消除无界倒置延迟的效果。",
    ])
    add_p(
        doc,
        "分时系统追求短响应时间与公平吞吐，因此广泛采用 MLFQ 调度；而硬实时系统（如工业控制、航空航天与嵌入式 RTOS）的核心目标是确保每个任务在截止时间（Deadline）前完成。EDF 动态选择绝对截止时间最早的就绪任务，单处理器可调度充要条件为处理器利用率 ∑(Ci/Ti) ≤ 1；LLF 则依据松弛度 Laxity = Deadline - CurrentTime - RemainingBurst 选择最紧迫的任务优先执行。",
    )

    add_h1(doc, "2. 实验设计与定量对比结果")
    add_h2(doc, "2.1 任务 1：MLFQ / EDF / LLF 调度算法实测对比")
    add_p(
        doc,
        "构造包含 5 个到达时间、运行时间与截止期各异的混合任务集（T1~T5），分别采用 MLFQ（q=2/4/8）、抢占式 EDF 与抢占式 LLF 进行逐 Tick 仿真，统计平均周转时间、平均响应时间与截止期满足率：",
    )
    add_table(
        doc,
        ["调度算法", "平均周转时间", "平均响应时间", "截止期满足率", "算法特点与适用场景"],
        [
            ["MLFQ", "11.40", "2.00", "40.0%", "新任务立即进入高优队列，响应最快，但不感知截止期"],
            ["EDF", "8.20", "3.60", "100.0%", "按截止期动态抢占，周转最短且硬实时满足率达 100%"],
            ["LLF", "8.40", "3.60", "100.0%", "按松弛度动态调度，满足率 100%，但松弛度相近时上下文切换偏多"],
        ],
    )
    add_h2(doc, "2.2 任务 2：优先级倒置复现与优先级继承解决")
    add_p(
        doc,
        "设计三任务竞争场景：低优先级任务 L（优先级=1）于 t=0 进入临界区持锁 M（需 4 ticks）；高优先级任务 H（优先级=10）于 t=1 到达并等待锁 M（需 2 ticks）；中优先级任务 M（优先级=5）于 t=2 到达且无需锁（需 5 ticks）。在无保护机制下，M 虽与锁无关却因优先级高于 L 而抢占 L，导致 H 被迫等待 M 全部执行完（总阻塞 8 ticks）；启用优先级继承后，当 H 因等待 L 持有的锁而阻塞时，系统临时将 L 的优先级提升至 10，压制 M 抢占，使 L 迅速退出临界区释放锁，H 阻塞时间骤降至 3 ticks。",
    )
    add_chart(doc, "exp4_sched.png", "图 1  MLFQ/EDF/LLF 平均周转时间对比与优先级继承消除倒置效果", width_in=5.8)

    add_h1(doc, "3. 实验运行结果与深度分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp4_scheduling.txt").read_text(encoding="utf-8"))
    add_h2(doc, "3.2 工程启示（火星探路者号案例关联）")
    add_p(
        doc,
        "1997 年美国「火星探路者号」探测器频繁重启的著名故障，根源正是 VxWorks 实时操作系统中气象低优先级任务与总线管理高优先级任务共用互斥锁，且被中优先级通信任务插队引发无界优先级倒置，最终触发看门狗复位。地面工程师正是远程打开互斥锁的「优先级继承」开关解决了该故障。本实验通过甘特图（LLMMMMMLLHH vs LLLLHHMMMMM）直观复现并验证了这一经典工程机制。",
    )

    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp4_scheduling.py", (CODE_DIR / "exp4_scheduling.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "4_进程调度.docx"
    doc.save(out)
    return out


def build_lab5() -> Path:
    doc = new_nuist_doc("5. 银行家算法")

    add_h1(doc, "1. 实验目的与背景原理")
    add_bullets(doc, [
        "深入理解死锁避免（Deadlock Avoidance）与安全状态（Safe State）的数学定义；",
        "验证银行家算法对「安全请求」的允许分配机制，以及对「不安全请求」的试探拒绝与状态回滚机制；",
        "观察进程执行完毕回收资源后，系统可用向量 Available 变化对后续请求可满足性的影响。",
    ])
    add_p(
        doc,
        "死锁避免允许系统动态检查每一次资源分配请求：如果系统能够找到至少一个进程序列 <P_i1, P_i2, ..., P_in>，使得每个进程 P_ik 尚需的资源数 Need[ik] 不超过当前可用资源加上所有排在它前面的进程所持有的资源之和，则称系统处于安全状态。安全状态一定不会发生死锁；而不安全状态虽不必然立刻死锁，但存在走向死锁的风险。银行家算法在正式分配前先执行 4 步检验：① Request ≤ Need；② Request ≤ Available；③ 试探修改 Available/Allocation/Need；④ 运行安全性算法，通过则提交，否则回滚。",
    )

    add_h1(doc, "2. 实验场景与矩阵设计")
    add_p(
        doc,
        "构建 5 进程（P0~P4）、3 类资源（A、B、C）的经典场景，系统初始可用资源 Available = [3, 3, 2]，各进程最大需求与已分配矩阵如下表：",
    )
    add_table(
        doc,
        ["进程", "Max (A B C)", "Allocation (A B C)", "初始 Need (A B C)"],
        [
            ["P0", "7, 5, 3", "0, 1, 0", "7, 4, 3"],
            ["P1", "3, 2, 2", "2, 0, 0", "1, 2, 2"],
            ["P2", "9, 0, 2", "3, 0, 2", "6, 0, 0"],
            ["P3", "2, 2, 2", "2, 1, 1", "0, 1, 1"],
            ["P4", "4, 3, 3", "0, 0, 2", "4, 3, 1"],
        ],
    )
    add_chart(doc, "exp5_banker.png", "图 1  银行家算法全过程系统可用资源 Available(A, B, C) 动态演变", width_in=5.6)

    add_h1(doc, "3. 实验运行结果与逐步推演分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp5_banker.txt").read_text(encoding="utf-8"))
    add_h2(doc, "3.2 关键状态演变分析")
    add_bullets(doc, [
        "场景 1（安全请求允许）：P1 申请 [1,0,2]，满足 ≤Need[1,2,2] 且 ≤Available[3,3,2]；试探分配后 Available=[2,3,0]，仍存在安全序列 <P1,P3,P0,P2,P4>，故正式分配。",
        "场景 2（不安全请求拒绝与回滚）：随后 P0 申请 [0,2,0]。注意此时 [0,2,0] ≤ Need[7,4,3] 且 ≤ Available[2,3,0]，前两步均通过！但试探分配后 Available 变为 [2,1,0]，此时所有未完成进程的 Need 均无法被 [2,1,0] 满足，系统进入不安全状态。算法立即拒绝该请求并完整回滚矩阵，恢复 Available=[2,3,0]。",
        "场景 3（资源回收打破僵局）：令 P1 运行结束并释放其全部占用 [3,0,2]，系统 Available 充盈至 [5,3,2]；此时 P0 再次提交完全相同的请求 [0,2,0]，试探后仍存在安全序列，顺利获准分配！",
    ])
    add_p(
        doc,
        "思考：银行家算法虽理论上完美避免死锁，但其时间复杂度为 O(m·n²)，且要求进程提前声明最大资源需求（Max）与资源总数固定，因此在通用操作系统（Linux/Windows）中较少直接使用，更多采用资源有序分配或鸵鸟/检测恢复策略；但在数据库事务锁管理与嵌入式静态资源编排中具有重要指导价值。",
    )

    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp5_banker.py", (CODE_DIR / "exp5_banker.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "5_银行家算法.docx"
    doc.save(out)
    return out


def build_lab6() -> Path:
    doc = new_nuist_doc("6. 连续内存空间管理")

    add_h1(doc, "1. 实验目的与背景原理")
    add_bullets(doc, [
        "深入理解连续内存动态分区分配的原理及空闲分区表/链的维护方式；",
        "编程实现首次适应（FF）、循环首次适应（NF）、最佳适应（BF）与最坏适应（WF）四种经典分配策略；",
        "实现支持四种邻接情况（前邻、后邻、前后均邻、均不邻）的内存回收与空闲块合并算法，并定量对比碎片问题。",
    ])
    add_p(
        doc,
        "动态分区分配不会预先划分固定大小分区，而是在作业装入时按其实际需求从空闲区中切分，因此不存在「内部碎片」，但随着作业反复申请与释放，内存中会逐渐产生大量零散且不连续的小空闲区，称为「外部碎片」。衡量外部碎片严重程度的重要指标为外部碎片率 = (1 - 最大连续空闲块 / 总空闲内存) × 100%。",
    )

    add_h1(doc, "2. 实验设计与四种算法对比数据")
    add_p(
        doc,
        "在 512KB 连续物理内存中，设计包含 9 次分配（J1~J9，大小 36KB~128KB）与 3 次释放（J2、J4、J1）的 12 步混合基准序列，分别以 FF、NF、BF、WF 执行并统计最终内存状态：",
    )
    add_table(
        doc,
        ["分配策略", "空闲块搜索规则", "最终空闲块数", "最大连续块(KB)", "微小碎片(<32K)", "外部碎片率"],
        [
            ["FF (首次适应)", "按地址递增顺序找第一个满足大小的空闲区", "3", "118", "2", "14.5%"],
            ["NF (循环首次)", "从上次分配结束位置继续循环向后查找", "2", "120", "1", "13.0%"],
            ["BF (最佳适应)", "按容量递增顺序找最小的满足大小的空闲区", "3", "118", "2", "14.5%"],
            ["WF (最坏适应)", "按容量递减顺序找最大的空闲区进行切分", "2", "70", "0", "49.3%"],
        ],
    )
    add_chart(doc, "exp6_mem.png", "图 1  FF / NF / BF / WF 四种动态分区分配算法外部碎片率实测对比", width_in=5.6)

    add_h1(doc, "3. 实验运行结果与碎片机理分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp6_contiguous_mem.txt").read_text(encoding="utf-8"))
    add_h2(doc, "3.2 碎片成因与算法优劣总结")
    add_bullets(doc, [
        "首次适应 (FF) 综合最优：FF 总是优先消耗低地址空闲区，从而在高地址端自然保留了一大片完整连续的大空闲区（118KB），外部碎片率仅 14.5%，兼顾查找速度与大作业兼容性。",
        "循环首次适应 (NF) 查找最均衡：避免每次从头扫描低地址碎片区，在本例中取得了 120KB 最大连续块与最低 13.0% 碎片率，但长期运行下容易导致高地址大空闲区也被逐步打散。",
        "最佳适应 (BF) 的陷阱：虽然每次留下最小余量，但长期运行会产生最多无法再利用的极小碎片（<32KB）；每次释放还需重排容量有序链。",
        "最坏适应 (WF) 的代价：专挑最大空闲块切分，虽在本例中未留下 <32KB 极小洞，却将最大连续空闲块腰斩至 70KB（外部碎片率高达 49.3%），导致后续稍大作业（如 80KB）明明总空闲有 138KB 却无法分配！",
        "解决外部碎片的根本出路：可通过「紧凑（Compaction）」搬移内存，但开销极大；现代操作系统则通过「离散分页管理」彻底消除外部碎片。",
    ])

    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp6_contiguous_mem.py", (CODE_DIR / "exp6_contiguous_mem.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "6_连续内存空间管理.docx"
    doc.save(out)
    return out


def build_lab7() -> Path:
    doc = new_nuist_doc("7. 离散内存空间管理")

    add_h1(doc, "1. 实验目的与背景原理")
    add_bullets(doc, [
        "深入理解基本分页存储管理消除外部碎片的原理，掌握逻辑地址（页号+页内偏移）与物理地址（页框号+页内偏移）的硬件转换机制；",
        "设计并实现页表数据结构与基于 LRU 替换策略的高速快表（TLB）；",
        "定量分析快表长度和命中率对系统有效访问时间（EAT）与内存访问加速比的影响。",
    ])
    add_p(
        doc,
        "基本分页将进程逻辑地址空间划分为等大小的「页（Page）」，将物理内存划分为同大小的「页框（Frame）」，通过页表建立页号到页框号的离散映射。若不引入快表，CPU 每次访存需先读主存中的页表再读目标数据，共 2 次主存访问（耗时 2·t_mem）。引入由高速相联存储器构成的快表（TLB，耗时 t_TLB）后，设命中率为 h，则有效访问时间公式为：EAT = h·(t_TLB + t_mem) + (1 - h)·(t_TLB + 2·t_mem) = t_TLB + (2 - h)·t_mem。",
    )

    add_h1(doc, "2. 实验设计与快表容量扫描结果")
    add_p(
        doc,
        "实验设定页大小 4KB（4096B，12 位偏移），t_TLB = 10ns，t_mem = 100ns（无快表基准 EAT = 200ns）。构造 32 次具有时间局部性的虚拟地址访问流（涵盖 10 个逻辑页号），分别测试 TLB 容量为 0、2、4、8、16 项时的命中率与加速比：",
    )
    add_table(
        doc,
        ["TLB 容量 (项)", "TLB 命中率 (%)", "有效访问时间 EAT (ns)", "相对无 TLB 加速比", "阶段特征"],
        [
            ["0 (无快表)", "0.00%", "200.00", "1.00x", "每次访存必须查主存页表（2次访存）"],
            ["2", "21.88%", "188.12", "1.06x", "容量过小，工作集频繁抖动替换"],
            ["4", "46.88%", "163.12", "1.23x", "开始覆盖热点页，性能显著提升"],
            ["8", "68.75%", "141.25", "1.42x", "覆盖全部热循环页，达到收益拐点"],
            ["16", "68.75%", "141.25", "1.42x", "命中率饱和（剩余未命中为首次冷启动未命中）"],
        ],
    )
    add_chart(doc, "exp7_tlb.png", "图 1  TLB 快表容量与命中率、有效访问时间 (EAT) 的关系曲线", width_in=5.6)

    add_h1(doc, "3. 实验运行结果与深度分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp7_paging_tlb.txt").read_text(encoding="utf-8"))
    add_h2(doc, "3.2 关键结论与硬件架构思考")
    add_bullets(doc, [
        "地址翻译验证：例如虚拟地址 0x01025（页大小 4KB=0x1000），拆得 VPN=1、Offset=0x025，查页表得物理帧号 PFN=8，拼接出物理地址 0x08025；当稍后访问同页内 0x01094 时直接命中 TLB，省去一次主存读页表开销。",
        "快表容量的边际递减效应：当 TLB 从 0 增至 8 项时，EAT 直线下降近 30%（200ns → 141.25ns）；但从 8 项翻倍至 16 项时命中率不再增长。由于相联存储器（CAM）并行比对电路面积大、功耗高，真实 CPU（如 x86/ARM）普遍采用分层 TLB（L1 TLB 32~64 项极速访问 + L2 STLB 512~2048 项兜底）并辅以大页（HugePages）扩大 TLB 覆盖面。",
    ])

    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp7_paging_tlb.py", (CODE_DIR / "exp7_paging_tlb.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "7_离散内存空间管理.docx"
    doc.save(out)
    return out


def build_lab8() -> Path:
    doc = new_nuist_doc("8. 虚拟内存管理")

    add_h1(doc, "1. 实验目的与背景原理")
    add_bullets(doc, [
        "深入理解基于局部性原理的请求分页（Demand Paging）与虚拟内存扩充机制；",
        "编程实现并横向对比 OPT（最佳）、FIFO（先进先出）、LRU（最近最久未使用）与 Clock（时钟/二次机会）四种页面置换算法；",
        "定量探究物理帧数变化、FIFO 的 Belady 异常现象以及页面大小对缺页率与系统效率的综合影响。",
    ])
    add_p(
        doc,
        "请求分页允许作业仅将当前运行所需的部分页面装入物理内存即可开始执行。当访问的逻辑页不在主存（Valid=0）时，硬件触发缺页中断，操作系统从外存调入该页；若物理页框已满，则由页面置换算法选出牺牲页换出。优秀的置换算法应尽可能降低缺页率，避免系统陷入「频繁换页、CPU 利用率暴跌」的抖动（Thrashing）状态。",
    )

    add_h1(doc, "2. 实验设计与多维度数据对比")
    add_p(
        doc,
        "实验分三组开展：① 在经典 20 步访问序列 [7,0,1,2,0,3,0,4,2,3,0,3,2,1,2,0,1,7,0,1] 上对比 3 帧下四大算法的缺页率；② 扫描物理帧数 3~6 帧观察缺页收敛规律；③ 在特定序列 [1,2,3,4,1,2,5,1,2,3,4,5] 上对比 FIFO 与 LRU 在 3 帧与 4 帧下的表现以验证 Belady 异常。",
    )
    add_table(
        doc,
        ["物理帧数", "OPT 缺页(缺页率)", "FIFO 缺页(缺页率)", "LRU 缺页(缺页率)", "Clock 缺页(缺页率)"],
        [
            ["3 帧", "9 (45.0%)", "15 (75.0%)", "12 (60.0%)", "14 (70.0%)"],
            ["4 帧", "8 (40.0%)", "10 (50.0%)", "8 (40.0%)", "9 (45.0%)"],
            ["5 帧", "7 (35.0%)", "9 (45.0%)", "7 (35.0%)", "9 (45.0%)"],
            ["6 帧", "6 (30.0%)", "6 (30.0%)", "6 (30.0%)", "6 (30.0%)"],
        ],
    )
    add_chart(doc, "exp8_vm.png", "图 1  物理内存帧数 (3~6) 对 OPT / FIFO / LRU / Clock 缺页次数的影响", width_in=5.6)

    add_h1(doc, "3. 实验运行结果与深入剖析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp8_virtual_mem.txt").read_text(encoding="utf-8"))
    add_h2(doc, "3.2 帧数、Belady 异常与页面大小影响分析")
    add_bullets(doc, [
        "算法性能排序：在内存紧张的 3 帧条件下，缺页次数 OPT(9) < LRU(12) < Clock(14) < FIFO(15)。OPT 需预知未来不可实现，仅作理论下界；LRU 紧贴时间局部性表现最佳；Clock 仅用 1 位访问位 R 与循环指针即可逼近 LRU，是真实操作系统（如 Linux 活跃/非活跃双链表时钟变体）的主流选择。",
        "Belady 异常的数学根源：实验实测 FIFO 在序列 [1,2,3,4,1,2,5,1,2,3,4,5] 上，3 帧缺页 9 次，增至 4 帧后反升至 10 次！原因是 FIFO 不满足「包含性质（Inclusion Property）」（3 帧驻留页集并非 4 帧驻留页集的子集）；而 OPT 与 LRU 属于堆栈算法，严格满足包含性质，实测 LRU 从 10 次单调降至 8 次，永不发生 Belady 异常。",
        "页面大小（Page Size）的双向权衡：页面过小（如 512B）虽能减小页内碎片，但会导致页表体积剧增、TLB 覆盖空间锐减以及跨越顺序数组时缺页中断次数激增；页面过大（如 64KB）虽能缩小页表、提高 TLB 命中率，但平均半页的页内碎片浪费严重，且单次换入换出磁盘传输时延大幅增加。综合局部性与磁盘扇区特性，现代系统普遍以 4KB 为默认基页。",
    ])

    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp8_virtual_mem.py", (CODE_DIR / "exp8_virtual_mem.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "8_虚拟内存管理.docx"
    doc.save(out)
    return out


def main() -> None:
    builders = [
        build_capstone,
        build_lab1,
        build_lab2,
        build_lab3,
        build_lab4,
        build_lab5,
        build_lab6,
        build_lab7,
        build_lab8,
    ]
    for fn in builders:
        path = fn()
        d = Document(path)
        chars = sum(len(p.text) for p in d.paragraphs) + sum(
            len(c.text) for t in d.tables for r in t.rows for c in r.cells
        )
        print(f"OK: {path.name} | {path.stat().st_size // 1024}KB | {chars} chars | tables={len(d.tables)} | figs={len(d.inline_shapes)}")


if __name__ == "__main__":
    main()
