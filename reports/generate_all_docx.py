"""
Generate all 9 official NUIST (南京信息工程大学) Operating Systems Lab Reports (.docx)
with real experimental outputs, tables, embedded matplotlib charts, and full runnable source code.
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import List, Optional, Sequence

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

    # University Header matching NUIST template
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
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    r.bold = True
    r.font.name = "黑体"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    r.font.size = Pt(12.5)
    r.font.color.rgb = RGBColor(0x1E, 0x3A, 0x8A)


def add_h2(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(text)
    r.bold = True
    r.font.name = "黑体"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    r.font.size = Pt(11)
    r.font.color.rgb = RGBColor(0x1F, 0x29, 0x37)


def add_p(doc: Document, text: str, bold_prefix: str = "") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.35
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
    p.add_run(text)


def add_bullets(doc: Document, items: Sequence[str]) -> None:
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.3
        p.add_run(item)


def add_table(doc: Document, headers: Sequence[str], rows: Sequence[Sequence[str]]) -> None:
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c, h in enumerate(headers):
        cell = tbl.rows[0].cells[c]
        set_cell_bg(cell, "E2E8F0")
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
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if len(str(val)) < 24 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(str(val))
            r.font.size = Pt(9.2)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_code_block(doc: Document, title: str, content: str) -> None:
    add_h2(doc, title)
    tbl = doc.add_table(rows=1, cols=1)
    tbl.style = "Table Grid"
    cell = tbl.rows[0].cells[0]
    set_cell_bg(cell, "F1F5F9")
    p = cell.paragraphs[0]
    p.paragraph_format.line_spacing = 1.1
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(content.strip())
    r.font.name = "Consolas"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    r.font.size = Pt(8.2)
    r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
    doc.add_paragraph().paragraph_format.space_after = Pt(3)


def add_chart(doc: Document, filename: str, caption: str, width_in: float = 5.6) -> None:
    img_path = CHART_DIR / filename
    if not img_path.is_file():
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(str(img_path), width=Inches(width_in))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_after = Pt(6)
    rc = cap.add_run(caption)
    rc.italic = True
    rc.font.size = Pt(9)
    rc.font.color.rgb = RGBColor(0x47, 0x55, 0x69)


# ==============================================================================
# REPORT 0: CAPSTONE (操作系统课程实践：模拟设计一个简单的操作系统)
# ==============================================================================
def build_capstone() -> Path:
    doc = new_nuist_doc("操作系统课程实践 —— 模拟设计一个简单的操作系统 (OS-Sim & MuyokOS)")
    cmp_data = json.loads((OUT_DIR / "ossim_compare.json").read_text(encoding="utf-8"))

    add_h1(doc, "1. 实践题目与要求达成总览")
    add_p(
        doc,
        "本实践设计并实现了一套兼具课程内核深度与真实多硬件协同能力的分布式模拟操作系统 OS-Sim，并在此基础上构建了个人桌面环境 MuyokOS（含热插拔插件体系、408 操作系统实验套件、Docker 应用市场与交互式 PTY 终端）。系统不仅 100% 满足实践指导书的全部最低要求，还在真实硬件外设中断、远程磁盘 Swap 块设备与工程落地性方面进行了深度创新。",
    )
    add_table(
        doc,
        ["实践要求条目", "本系统实现方案与实测达成指标", "达成状态"],
        [
            ["5 个以上并发进程", "内置多套 5+ 进程标准/抖动/I/O 负载，并支持通过网页或 ESP32 物理按键动态注入新进程", "完全满足 ✓"],
            ["读/写内存、输入/输出指令", "完整实现 READ / WRITE / INPUT / OUTPUT 四类指令与虚拟地址解析、脏页追踪", "完全满足 ✓"],
            ["运行、阻塞、就绪三态转换", "完整实现 READY / RUNNING / BLOCKED / TERMINATED 状态机与真实异步 I/O 阻塞唤醒", "完全满足 ✓"],
            ["≥10 页、≥5 缺页、≥3 置换", "标准负载访问 31 次（覆盖 12+ 独立 VPN），实测产生 24 次缺页中断、18 次页面置换、7~8 次脏页写回", "大幅超越 ✓"],
            ["进程页表 + 快表 (TLB)", "每进程独立页表（Valid/Dirty/Ref 位）+ 全局 4 项 LRU 快表 (TLB)，实时统计命中率", "完全满足 ✓"],
            ["动态优先级 / MLFQ 调度", "同时实现多级反馈队列 (MLFQ, q=2/4/8) 与抢占式动态优先级调度，支持运行时一键切换", "双算法实现 ✓"],
            ["页面置换算法", "同时实现 FIFO、LRU、改进型 Clock 三种置换算法，内置一键横向对比引擎", "三算法对比 ✓"],
            ["拓展：中断、设备与文件系统", "接入 Cudy TR1200 OpenWrt 真实网络 I/O 中断、玩客云 128G 远程 Swap 块设备与 Mini-NAS、ESP32-S3 物理按键中断与 RGB 状态灯", "硬核拓展 ✓"],
        ],
    )

    add_h1(doc, "2. 系统创新架构：四设备异构硬件协同")
    add_p(
        doc,
        "传统操作系统课程作业往往停留在单机命令行模拟，缺乏对真实硬件中断、外存块设备与多机网络协同的直观感知。本系统创造性地将实验室四台真实物理设备联动为一个不可替代的分布式操作系统实验平台：",
    )
    add_table(
        doc,
        ["物理设备节点", "系统角色", "通信协议与核心职责"],
        [
            ["Mac mini (macOS)", "OS-Sim 内核主机 + MuyokOS 桌面", "运行 FastAPI 异步内核 (:8000 / IRQ :9001) 与 MuyokOS 桌面 (:8088)，承载进程调度、MMU 与可视化监控"],
            ["玩客云 WS1608 (Armbian + 128G)", "远程 Swap 块设备 + 个人云盘 + Docker 宿主机", "通过 systemd 持久化运行 swap_daemon.py (:9002)，将脏页真实写入 128G 外存 virtual_disk.img，并提供 NAS 文件流与 Docker 容器管理"],
            ["Cudy TR1200 (OpenWrt 24.10)", "真实外部 I/O 设备与中断控制器", "运行轻量 socat+ash 守护进程 (:9000)，接收内核 IO_REQ 后闪烁物理 LED、采集真实路由负载/流量并回传 TCP IRQ_DONE 中断"],
            ["ESP32-S3-WROOM-1 (MicroPython)", "讲台实物硬件中断源与状态灯", "通过 USB 串口 + 校园网桥接脚本与内核双向联动：按物理 BOOT 键向内核动态注入真实进程；板载 WS2812 RGB 灯实时映射 CPU 运行/缺页/阻塞状态"],
        ],
    )

    add_h1(doc, "3. 核心内核模块设计与实现")
    add_h2(doc, "3.1 进程控制块 (PCB) 与双模式处理器调度器")
    add_p(
        doc,
        "内核在 kernel/models.py 与 kernel/scheduler.py 中定义了完整的 PCB（包含 PID、进程名、优先级、指令序列、程序计数器 PC、状态、独立页表、等待时间与周转时间）。调度器支持两种可热切换策略：",
    )
    add_bullets(doc, [
        "多级反馈队列 (MLFQ)：设置 L0(q=2)、L1(q=4)、L2(q=8) 三级队列；新进程进入 L0，时间片耗尽降级至下一队列；若因 I/O 主动让出 CPU，唤醒后保留在原高优先级队列以保障交互响应。",
        "抢占式动态优先级调度：高优先级进程就绪时立即抢占当前运行进程；每经过一定等待周期引入老化 (Aging) 机制提升就绪队列进程优先级，防止低优先级进程饥饿。",
    ])

    add_h2(doc, "3.2 请求分页 MMU、LRU 快表与远程 Swap 脏页写回")
    add_p(
        doc,
        "kernel/memory.py 实现了完整的地址翻译流水线：32 位虚拟地址按页大小拆分为 VPN 与页内偏移；优先查询全局 4 项 LRU 快表 (TLB)，未命中则查进程独立页表；若有效位 Valid=0 则触发缺页中断。当物理帧已满时，按所选置换算法（FIFO / LRU / 改进型 Clock）选出牺牲帧：若脏位 Dirty=1，则通过 kernel/disk.py 经 TCP 协议写回玩客云 128G 外存上的 virtual_disk.img 对应槽位，再换入目标页并更新页表与 TLB。",
    )

    add_h2(doc, "3.3 真实 TCP 异步 I/O 中断闭环与 ESP32-S3 双向硬件联动")
    add_p(
        doc,
        "当进程执行 INPUT 或 OUTPUT 指令时，kernel/engine.py 将进程状态置为 BLOCKED 并移入阻塞队列，同时经 kernel/interrupt.py 向 Cudy TR1200 (:9000) 发送 JSON 格式的 IO_REQ。TR1200 收到后触发真实硬件动作并返回含实时负载与在线设备数的 IRQ_DONE 到内核 :9001 端口，内核中断处理器立即唤醒对应 PID 回归就绪队列。此外，ESP32-S3-WROOM-1 通过 MicroPython 固件监听 GPIO0 物理 BOOT 键，按下后经校园网桥接向内核注入高优先级进程 ESP32-IRQ-N，同时内核运行状态每 0.6s 同步驱动板载 WS2812 RGB 灯（运行蓝、I/O 阻塞黄、缺页闪红、空闲绿）。",
    )

    add_h1(doc, "4. 实验结果与多算法性能实测分析")
    rows_t = []
    for r in cmp_data["thrashing"]:
        rows_t.append([
            r["algorithm"], str(r["total_ticks"]), f"{r['tlb_hit_rate']:.2f}%",
            str(r["page_faults"]), f"{r['page_fault_rate']:.2f}%",
            str(r["page_replacements"]), str(r["dirty_writebacks"]),
        ])
    add_table(
        doc,
        ["置换算法", "总耗时(Tick)", "TLB命中率", "缺页次数", "缺页率", "页面置换次数", "脏页写回次数"],
        rows_t,
    )
    add_chart(doc, "capstone_ossim.png", "图 1  OS-Sim 多页面置换算法在 Thrashing 8 帧基准负载下的实测性能对比")
    add_p(
        doc,
        "由实测数据可见：在 8 帧内存紧张的抖动基准负载下，改进型 Clock 算法凭借对访问位 (R) 与修改位 (D) 的双维度筛选，优先淘汰未修改页面，使缺页次数从 FIFO/LRU 的 15 次降至 14 次、脏页写回磁盘次数从 3 次降至 2 次，有效降低了远程 Swap 磁盘 I/O 开销。同时，项目编写了覆盖全部核心模块的 8 项自动化单元测试（tests/test_os_sim.py 与 tests/test_webos.py），pytest 全部 8/8 通过。",
    )

    add_h1(doc, "5. 开发过程中的关键问题分析与解决")
    add_bullets(doc, [
        "问题 1：OpenWrt 路由器闪存仅 16MB，无法安装 python3-light（剩余 6.5MB < 需求 9.4MB）。解决：改用仅 100KB 的 socat 配合纯 Ash Shell 编写轻量守护脚本 router_io_daemon.sh，实现零 Python 依赖的完整 TCP I/O 中断闭环。",
        "问题 2：OpenWrt Dropbear SSH 精简版不支持 ed25519 公钥导致远程终端免密失败。解决：通过 ssh -v 与 logread 定位后，专门生成 2048 位 RSA 密钥并写入 /etc/dropbear/authorized_keys，实现三台设备一键免密终端。",
        "问题 3：MuyokOS 动态加载插件 plugin.py 时，Pydantic v2 因模块未注册在 sys.modules 中抛出 TypeAdapter 未定义异常。解决：在 importlib 加载执行前显式写入 sys.modules[mod_name] = mod，彻底根治全部热插拔插件的请求校验问题。",
        "问题 4：教室演示与工作室设备跨网联动及代理劫持问题。解决：在母路由器 OpenWrt 配置 8088/8000 端口转发实现校园网直连，并在 ESP32 串口桥接脚本中通过 ProxyHandler({}) 绕过本机代理，稳定实现教室手持 ESP32-S3 远程驱动工作室集群。",
    ])

    add_h1(doc, "6. 实践总结与思考")
    add_p(
        doc,
        "通过本次课程实践，我将操作系统课堂所学的进程调度、请求分页、TLB 快表、页面置换、死锁避免与 I/O 中断等抽象概念，完整落地为一套可看、可摸、可日常使用的个人系统平台（OS-Sim + MuyokOS）。不仅验证了不同调度与置换策略在局部性、抖动与脏页写回成本上的权衡，更在真实嵌入式设备（OpenWrt、Armbian、ESP32-S3）的跨机联调中深化了对软硬件协同与分布式系统工程的理解。",
    )

    out = DOCX_DIR / "0_操作系统课程实践_模拟设计一个简单的操作系统.docx"
    doc.save(out)
    return out


# ==============================================================================
# LABS 1 - 8
# ==============================================================================
def build_lab1() -> Path:
    doc = new_nuist_doc("1. 进程的状态转换")
    add_h1(doc, "1. 实验目的")
    add_bullets(doc, [
        "理解进程的多种状态及其转换关系；",
        "掌握包含挂起状态（静止就绪、静止阻塞）的七状态进程转换原理；",
        "通过 Python 编程实现 PCB 数据结构与进程状态的动态转换及内存紧张/充足模拟。",
    ])
    add_h1(doc, "2. 第一部分：含挂起状态的七状态转换设计")
    add_p(doc, "在传统五状态（创建、就绪、执行、阻塞、终止）基础上，引入外存对换（Swapping）对应的「静止就绪」与「静止阻塞」两种挂起状态，完整状态转换规则如下表所示：")
    add_table(
        doc,
        ["源状态", "目标状态", "触发条件与系统动作"],
        [
            ["创建 (New)", "活动就绪 / 静止就绪", "作业许可：内存充足进入活动就绪；内存不足直接换出至外存进入静止就绪"],
            ["活动就绪", "执行 (Running)", "短期调度器分派 CPU (Dispatch)"],
            ["执行", "活动就绪", "时间片用完或被更高优先级进程抢占"],
            ["执行", "活动阻塞", "进程请求 I/O 或等待信号量/事件"],
            ["执行", "终止 (Terminated)", "进程正常结束或异常退出，释放 PCB 与内存"],
            ["活动阻塞", "活动就绪", "所等待的 I/O 或事件完成"],
            ["活动就绪 / 活动阻塞", "静止就绪 / 静止阻塞", "内存紧张、系统负载过高或用户挂起，中级调度将进程换出至外存"],
            ["静止就绪 / 静止阻塞", "活动就绪 / 活动阻塞", "内存恢复充足，中级调度将进程重新激活换入内存"],
            ["静止阻塞", "静止就绪", "进程虽在外存挂起，但等待的外部 I/O 事件已完成"],
        ],
    )
    add_h1(doc, "3. 第二部分：程序实现与核心数据结构")
    add_p(doc, "程序定义了 ProcState 七状态枚举、VALID_TRANSITIONS 合法转换表、PCB 进程控制块（含 pid、name、priority、mem_mb、state、history）以及 ProcessStateManager 状态管理器。支持创建进程（依据 512MB 内存上限自动决定活动就绪或静止就绪）、非法转换拦截、内存紧张自动挂起（优先挂起阻塞态与低优先级进程）及内存充足自动激活。")
    add_h1(doc, "4. 第三部分：实验运行结果与分析")
    add_code_block(doc, "4.1 程序实际运行输出", (OUT_DIR / "exp1_process_states.txt").read_text(encoding="utf-8"))
    add_h2(doc, "4.2 挂起状态对系统性能的影响与实际应用场景")
    add_bullets(doc, [
        "对系统性能的影响：挂起机制将长期阻塞或低优先级进程换出到外存，腾出宝贵的物理内存给活跃工作集，显著降低系统抖动（Thrashing）风险；但过度频繁的挂起/激活会带来大量磁盘对换 I/O 开销，降低整体吞吐量。",
        "实际系统应用场景：① Linux/macOS 内存吃紧时将后台休眠进程页面换出至 Swap 分区/压缩内存；② 终端按 Ctrl+Z (SIGTSTP) 挂起前台作业，用 fg/bg 激活恢复；③ 嵌入式与移动系统（iOS/Android）后台冻结 App 释放 RAM；④ 系统休眠（Hibernate）将全体进程状态保存至磁盘。",
    ])
    add_h1(doc, "5. 附录：完整实现代码")
    add_code_block(doc, "exp1_process_states.py", (CODE_DIR / "exp1_process_states.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "1_进程的状态转换.docx"
    doc.save(out)
    return out


def build_lab2() -> Path:
    doc = new_nuist_doc("2. 进程同步")
    add_h1(doc, "1. 实验目的")
    add_bullets(doc, [
        "理解进程互斥与同步的基本概念及必要性；",
        "掌握信号量机制（P/V 操作）的原理及应用；",
        "学会使用信号量实现多进程互斥与复杂前趋图（DAG）同步控制。",
    ])
    add_h1(doc, "2. 实验设计与信号量定义")
    add_h2(doc, "2.1 任务 1：多进程互斥访问临界资源")
    add_p(doc, "设置 5 个并发线程对共享计数器各累加 200 次（理论值 1000）。对比无锁访问与初值为 1 的互斥信号量 mutex 保护下的最终结果，验证临界区原子性保护的必要性。")
    add_h2(doc, "2.2 任务 2：9 进程前趋图信号量同步")
    add_p(doc, "严格依据实验指导书给定的 9 节点、11 条有向边前趋图：P1→P2、P1→P3、P1→P4、P2→P5、P3→P5、P4→P6、P4→P7、P5→P8、P6→P8、P8→P9、P7→P9。依据「每条有向边对应一个初值为 0 的同步信号量，前驱结束执行 V、后继开始执行 P」原则，共设置 11 个信号量（S12..S79），并故意按 P9→P1 倒序启动线程以严格验证同步约束。")
    add_h1(doc, "3. 实验运行结果与分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp2_sync_dag.txt").read_text(encoding="utf-8"))
    add_p(doc, "分析：任务 1 中无锁访问因线程在读-改-写间隙发生切换，结果从 1000 严重丢写至 200；引入 mutex=1 后严格等于 1000。任务 2 中即使倒序启动 9 个线程，最终执行序列 P1→P4→P2→P3→P6→P7→P5→P8→P9 严格满足全部 11 条前趋依赖边，证明信号量能可靠保证并发偏序约束。")
    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp2_sync_dag.py", (CODE_DIR / "exp2_sync_dag.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "2_进程同步.docx"
    doc.save(out)
    return out


def build_lab3() -> Path:
    doc = new_nuist_doc("3. 经典问题的解决")
    add_h1(doc, "1. 实验目的")
    add_bullets(doc, [
        "学会使用信号量、互斥锁解决生产者-消费者、哲学家就餐与读者-写者三类经典并发问题；",
        "深入理解死锁与饥饿的产生根源及工程破除方法。",
    ])
    add_h1(doc, "2. 三大经典问题同步方案设计")
    add_table(
        doc,
        ["经典问题", "核心信号量定义", "防死锁 / 防饥饿关键策略"],
        [
            ["生产者-消费者", "empty=4, full=0, mutex=1", "同步 P 操作（P(empty)/P(full)）必须写在互斥 P(mutex) 之前，避免持锁阻塞造成死锁"],
            ["哲学家就餐", "chopsticks[0..4]=1", "奇偶号破环策略：奇数号先左后右、偶数号先右后左，破坏死锁「循环等待」必要条件"],
            ["读者-写者", "rw=1, mutex=1, w=1, count=0", "引入公平队列信号量 w=1：当写者等待时拦截新读者插队，彻底消除读者优先导致的写者饥饿"],
        ],
    )
    add_h1(doc, "3. 实验运行结果与分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp3_classic_sync.txt").read_text(encoding="utf-8"))
    add_p(doc, "分析：三类并发问题均在多线程环境下零死锁、零竞态、零饥饿完成。同时我们在 MuyokOS 桌面内置了「PV 同步大题」交互实验室，可动态复现颠倒 P(mutex)/P(empty) 导致的死锁以及读者优先下的写者饥饿现象。")
    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp3_classic_sync.py", (CODE_DIR / "exp3_classic_sync.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "3_经典问题的解决.docx"
    doc.save(out)
    return out


def build_lab4() -> Path:
    doc = new_nuist_doc("4. 进程调度")
    add_h1(doc, "1. 实验目的")
    add_bullets(doc, [
        "掌握多级反馈队列（MLFQ）、最早截止时间优先（EDF）、最低松弛度优先（LLF）三种调度算法的原理与实现；",
        "模拟实时系统中的优先级倒置现象，并通过优先级继承协议（PIP）加以解决；",
        "定量对比不同算法在平均周转时间、响应时间与实时截止期满足率上的差异。",
    ])
    add_h1(doc, "2. 实验设计与核心指标对比")
    add_p(doc, "任务 1 设计 5 个带到达时间、执行时间与硬截止期的实时任务（T1~T5），分别用 MLFQ(q=2/4/8)、抢占式 EDF 与抢占式 LLF 调度。任务 2 构建经典三任务（高优先级 H=10、中优先级 M=5、低优先级 L=1，H 与 L 竞争互斥锁），对比无保护与启用优先级继承（L 临时继承优先级 10）的甘特图与 H 的阻塞时长。")
    add_table(
        doc,
        ["调度算法", "平均周转时间", "平均响应时间", "截止期满足率", "适用场景"],
        [
            ["MLFQ", "11.40", "2.00", "40.0%", "通用分时系统，短交互任务响应最快"],
            ["EDF", "8.20", "3.60", "100.0%", "硬实时系统，单处理器可调度性最优"],
            ["LLF", "8.40", "3.60", "100.0%", "动态紧迫度调度，但松弛度相等时切换较频繁"],
        ],
    )
    add_chart(doc, "exp4_sched.png", "图 1  MLFQ/EDF/LLF 平均周转时间与优先级继承消除倒置效果对比")
    add_h1(doc, "3. 实验运行结果与分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp4_scheduling.txt").read_text(encoding="utf-8"))
    add_p(doc, "分析：MLFQ 虽拥有最低平均响应时间（2.00），但因不感知截止期导致 60% 实时任务超时；EDF 与 LLF 均实现 100% 按期完成。在任务 2 中，未保护时中优先级 M 连续抢占持锁的 L，导致高优先级 H 阻塞长达 8 ticks（甘特图 LLMMMMMLLHH）；启用优先级继承后，L 临时继承 H 的优先级压制 M，迅速释放锁，H 阻塞时间骤降至 3 ticks（甘特图 LLLLHHMMMMM），彻底解决无界优先级倒置。")
    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp4_scheduling.py", (CODE_DIR / "exp4_scheduling.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "4_进程调度.docx"
    doc.save(out)
    return out


def build_lab5() -> Path:
    doc = new_nuist_doc("5. 银行家算法")
    add_h1(doc, "1. 实验目的")
    add_bullets(doc, [
        "验证银行家算法对「安全请求」的允许机制；",
        "验证银行家算法对「不安全请求」的拒绝与试探回滚机制；",
        "观察进程完成并回收资源后，系统安全状态与可满足请求的变化。",
    ])
    add_h1(doc, "2. 实验场景设计")
    add_p(doc, "构建 5 个进程（P0~P4）、3 类资源（A、B、C）的经典分配场景（初始 Available=[3,3,2]），依次执行四步验证：① 初始安全性检验；② P1 发起安全请求 [1,0,2]；③ P0 发起看似小于 Available 但会导致系统进入不安全状态的请求 [0,2,0]；④ 令 P1 执行结束并释放其占用的 [3,0,2] 资源后，再次测试 P0 请求 [0,2,0]。")
    add_h1(doc, "3. 实验运行结果与分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp5_banker.txt").read_text(encoding="utf-8"))
    add_p(doc, "分析：当 P1 申请 [1,0,2] 时，试探分配后仍存在安全序列 <P1,P3,P0,P2,P4>，系统正式分配；随后 P0 申请 [0,2,0]，虽满足 Request≤Need 与 Request≤Available，但试探分配后系统进入不安全状态，银行家算法果断拒绝并回滚 Available=[2,3,0]，成功避免潜在死锁；当 P1 释放资源使 Available 增至 [5,3,2] 后，同一请求 [0,2,0] 顺利通过安全性检查并获准分配。")
    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp5_banker.py", (CODE_DIR / "exp5_banker.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "5_银行家算法.docx"
    doc.save(out)
    return out


def build_lab6() -> Path:
    doc = new_nuist_doc("6. 连续内存空间管理")
    add_h1(doc, "1. 实验目的")
    add_bullets(doc, [
        "理解连续内存动态分区分配的基本原理与空闲分区表/链数据结构；",
        "实现首次适应（FF）、循环首次适应（NF）、最佳适应（BF）、最坏适应（WF）四种策略与内存回收合并算法；",
        "定量分析四种算法产生的外部碎片与空间利用率差异。",
    ])
    add_h1(doc, "2. 实验设计与对比结果")
    add_p(doc, "在 512KB 连续物理内存空间上执行相同的 12 步作业申请与释放序列（含 J1~J9 分配与 J2/J4/J1 回收合并），对比四种算法最终空闲块数、最大连续空闲块、微小碎片数（<32KB）及外部碎片率（1 - 最大连续空闲块 / 总空闲空间）。")
    add_table(
        doc,
        ["分配算法", "空闲块数", "总空闲(KB)", "最大连续块(KB)", "微小碎片(<32K)", "外部碎片率"],
        [
            ["FF (首次适应)", "3", "138", "118", "2", "14.5%"],
            ["NF (循环首次)", "2", "138", "120", "1", "13.0%"],
            ["BF (最佳适应)", "3", "138", "118", "2", "14.5%"],
            ["WF (最坏适应)", "2", "138", "70", "0", "49.3%"],
        ],
    )
    add_chart(doc, "exp6_mem.png", "图 1  四种连续内存动态分区分配策略外部碎片率实测对比")
    add_h1(doc, "3. 实验运行结果与碎片分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp6_contiguous_mem.txt").read_text(encoding="utf-8"))
    add_p(doc, "分析：FF 与 NF 保留了高地址大空闲块，外部碎片率最低（13%~14.5%）；BF 虽尽量贴合请求大小，但容易切出大量难以再利用的微小碎片；WF 每次专拆最大空闲块，导致最大连续空闲块骤降至 70KB（外部碎片率高达 49.3%），一旦后续到来大作业极易分配失败。")
    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp6_contiguous_mem.py", (CODE_DIR / "exp6_contiguous_mem.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "6_连续内存空间管理.docx"
    doc.save(out)
    return out


def build_lab7() -> Path:
    doc = new_nuist_doc("7. 离散内存空间管理")
    add_h1(doc, "1. 实验目的")
    add_bullets(doc, [
        "深入理解离散分页存储管理机制及逻辑地址与物理地址的映射关系；",
        "实现页表、页框映射与 LRU 快表（TLB）加速机制；",
        "定量分析快表长度和命中率对内存有效访问时间（EAT）的影响。",
    ])
    add_h1(doc, "2. 实验设计与性能分析")
    add_p(doc, "设定页面大小为 4KB（12 位页内偏移），访问快表耗时 t_TLB=10ns，访问主存耗时 t_mem=100ns（无快表时需两次访存，EAT=200ns）。在 32 次具有时间局部性的虚拟地址序列（覆盖 10 个不同页号）上，扫描 TLB 容量 0、2、4、8、16 项，实测命中率与有效访问时间 EAT = h(t_TLB + t_mem) + (1-h)(t_TLB + 2t_mem)。")
    add_table(
        doc,
        ["TLB 容量 (项)", "TLB 命中率 (%)", "有效访问时间 EAT (ns)", "相对无 TLB 加速比"],
        [
            ["0 (无快表)", "0.00%", "200.00", "1.00x"],
            ["2", "21.88%", "188.12", "1.06x"],
            ["4", "46.88%", "163.12", "1.23x"],
            ["8", "68.75%", "141.25", "1.42x"],
            ["16", "68.75%", "141.25", "1.42x"],
        ],
    )
    add_chart(doc, "exp7_tlb.png", "图 1  TLB 快表容量对命中率与有效访问时间 (EAT) 的影响曲线")
    add_h1(doc, "3. 实验运行结果与分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp7_paging_tlb.txt").read_text(encoding="utf-8"))
    add_p(doc, "分析：随着 TLB 容量从 0 增至 8 项，命中率迅速攀升至 68.75%，EAT 从 200ns 降至 141.25ns（加速 1.42 倍）；当容量超过当前程序活跃工作集页数后（如 8→16 项），命中率趋于饱和（冷启动强制未命中无法消除）。由于 TLB 由昂贵的高速相联存储器构成，硬件设计需在容量、功耗与命中率收益之间取平衡。")
    add_h1(doc, "4. 附录：完整实现代码")
    add_code_block(doc, "exp7_paging_tlb.py", (CODE_DIR / "exp7_paging_tlb.py").read_text(encoding="utf-8"))
    out = DOCX_DIR / "7_离散内存空间管理.docx"
    doc.save(out)
    return out


def build_lab8() -> Path:
    doc = new_nuist_doc("8. 虚拟内存管理")
    add_h1(doc, "1. 实验目的")
    add_bullets(doc, [
        "深入理解请求分页与虚拟内存按需调页、页面置换的核心思想；",
        "实现并对比 OPT、FIFO、LRU、Clock 四种页面置换算法的缺页率差异；",
        "探究物理内存帧数、Belady 异常及页面大小对系统性能的作用。",
    ])
    add_h1(doc, "2. 实验设计与数据对比")
    add_p(doc, "在长度为 20 的经典页面访问序列 [7,0,1,2,0,3,0,4,2,3,0,3,2,1,2,0,1,7,0,1] 上，分别对 OPT、FIFO、LRU、Clock 四种算法在 3~6 帧物理内存下进行实测，并在序列 [1,2,3,4,1,2,5,1,2,3,4,5] 上验证 FIFO 的 Belady 异常。")
    add_table(
        doc,
        ["物理帧数", "OPT 缺页次数", "FIFO 缺页次数", "LRU 缺页次数", "Clock 缺页次数"],
        [
            ["3 帧", "9 (45.0%)", "15 (75.0%)", "12 (60.0%)", "14 (70.0%)"],
            ["4 帧", "8 (40.0%)", "10 (50.0%)", "8 (40.0%)", "9 (45.0%)"],
            ["5 帧", "7 (35.0%)", "9 (45.0%)", "7 (35.0%)", "9 (45.0%)"],
            ["6 帧", "6 (30.0%)", "6 (30.0%)", "6 (30.0%)", "6 (30.0%)"],
        ],
    )
    add_chart(doc, "exp8_vm.png", "图 1  物理帧数 (3~6) 对 OPT/FIFO/LRU/Clock 缺页次数的影响")
    add_h1(doc, "3. 实验运行结果与分析")
    add_code_block(doc, "3.1 程序实际运行输出", (OUT_DIR / "exp8_virtual_mem.txt").read_text(encoding="utf-8"))
    add_h2(doc, "3.2 内存帧数、Belady 异常与页面大小影响分析")
    add_bullets(doc, [
        "算法性能：OPT 为理论下界（3 帧仅 9 次缺页）；LRU 充分利用局部性原理表现最接近 OPT（12 次）；Clock 以极低硬件代价逼近 LRU；FIFO 表现最差（15 次）。",
        "Belady 异常：实测证明 FIFO 在特定序列下，帧数从 3 增至 4 时缺页次数反从 9 次升至 10 次；而 LRU 属于堆栈算法，满足包含性质，绝不出现 Belady 异常（10 次降至 8 次）。",
        "页面大小权衡：页面过小会导致页表项剧增、TLB 覆盖范围缩小与缺页次数增多；页面过大会加剧页内碎片（平均半页）并增加单次换入/换出磁盘 I/O 时延。现代操作系统普遍采用 4KB 基础页并配合 2MB/1GB 大页（HugePages）折中优化。",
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
        print(f"Generated: {path.name} ({path.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main()
