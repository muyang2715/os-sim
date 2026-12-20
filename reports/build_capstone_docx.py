"""
Build Report 0 (0_操作系统课程实践_模拟设计一个简单的操作系统.docx):
~30-34 pages of PURE, feature-rich main body with 17 real screenshots/diagrams
and ZERO raw source-code padding!
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from reports.generate_all_docx import CHART_DIR, OUT_DIR, SS_DIR, NuistReport


def build_capstone_no_code_padding() -> tuple[Path, int]:
    cmp_data = json.loads((OUT_DIR / "ossim_compare.json").read_text(encoding="utf-8"))
    r = NuistReport(
        "操作系统课程实践 —— 模拟设计一个简单的操作系统 (OS-Sim & MuyokOS)",
        "本报告全面记录了本人自主设计并实现的分布式模拟操作系统内核 OS-Sim 与个人 WebOS 桌面平台 MuyokOS。系统在 100% 满足并大幅超越课程实践全部最低要求（5+ 并发进程、四类指令、三态转换、MLFQ/动态优先级调度、进程页表、LRU 快表与 FIFO/LRU/Clock 页面置换）的基础上，创新性地整合了 Mac mini、玩客云 WS1608（128G 远程 Swap 与 Docker 宿主机）、Cudy TR1200（OpenWrt 真实网络 I/O 中断控制器）与 ESP32-S3-WROOM-1（教室手持物理按键硬件中断源与 RGB 状态灯）四台异构物理设备，并内置 13 款日常实用及 408 操作系统考研可视化实验模块。",
    )
    r.table(
        ["项目核心维度", "工程落地详情"],
        [
            ["开源仓库与版本", "GitHub: https://github.com/muyang2715/os-sim (main 分支)"],
            ["异构硬件集群", "4 台真实物理设备：Mac mini + 玩客云 WS1608 (128G) + Cudy TR1200 (OpenWrt) + ESP32-S3-WROOM-1"],
            ["核心技术栈", "Python 3.12 / FastAPI / AsyncIO / WebSocket / TCP Socket / PTY + xterm.js / MicroPython v1.24"],
            ["实景验证覆盖", "14 张全功能实景运行截图 + 1 张 pytest 8/8 通过终端截图 + 2 张架构/性能对比图（正文不含源码凑页）"],
        ],
    )
    r.page_break()
    r.toc([
        "第 1 章  实践题目、设计动机与最低要求逐条达成总览",
        "第 2 章  四设备异构分布式系统总体架构与跨校园网部署方案",
        "第 3 章  OS-Sim 核心内核深度设计与双负载实时监控实景",
        "第 4 章  ESP32-S3-WROOM-1 物理硬件中断源与双向状态灯联动",
        "第 5 章  MuyokOS 个人桌面架构与全套原生实用系统应用实景",
        "第 6 章  408 操作系统考研高频大题可视化实验套件详解",
        "第 7 章  多算法性能基准实测与自动化单元测试验证",
        "第 8 章  工程开发中的八大真实难题排查实录与实践总结",
    ], break_after=True)

    # ===================== 第 1 章 =====================
    r.h1("第 1 章  实践题目、设计动机与最低要求逐条达成总览")
    r.h2("1.1 实践背景与设计理念")
    r.p("操作系统是计算机系统中最核心的系统软件，向下直接抽象并调度处理器、主存、外存与多样化的 I/O 外设，向上为应用程序提供并发、隔离且易用的运行环境。在课堂学习过程中，进程控制块（PCB）、多级反馈队列（MLFQ）、请求分页、快表（TLB）、改进型 Clock 置换与异步硬件中断等机制往往停留在静态教材图示上，缺乏真实动态感知。")
    r.p("传统课程作业大多止步于「单机控制台打印若干字符」，一旦答辩结束便束之高阁。为此，本次实践确立了三条核心设计原则：第一，内核机理硬核完整，所有核心指标均通过真实代码与自动化测试严格达标；第二，硬件交互真实不可替代，拒绝纯软件假模拟，让路由器真正闪灯发中断、让 128G 硬盘真正落盘脏页、让单片机物理按键真正向内核注入进程；第三，上层体验长期实用，基于 MuyokOS 个人 WebOS 桌面将个人云盘、Docker 应用商店、PTY 终端与 408 考研实验融为一体。")
    r.h2("1.2 实践指导书最低要求逐条达成对照表")
    r.table(
        ["实践指导书要求", "本系统工程实现与实测验证指标", "达成状态"],
        [
            ["至少 5 个并发进程", "内置 default / thrashing / io_intensive / practical_homelab 四套 5+ 进程负载；支持 Web 端与 ESP32-S3 物理按键动态创建新进程", "超额达成 ✓"],
            ["读/写内存、输入/输出指令", "完整实现 READ、WRITE、INPUT、OUTPUT 四类指令，支持十六进制虚拟地址解析、脏页写回内容追踪与外设数据载荷", "完全满足 ✓"],
            ["运行、阻塞、就绪三态转换", "完整实现 READY / RUNNING / BLOCKED / TERMINATED 状态机，且阻塞唤醒由真实外部路由器 TCP 中断异步驱动", "完全满足 ✓"],
            ["≥10 页、≥5 缺页、≥3 置换", "标准负载 31 次访存覆盖 12+ 独立 VPN，实测触发 24 次缺页中断、18 次页面置换、7~8 次脏页写回远程磁盘", "大幅超越 ✓"],
            ["进程页表 + 快表 (TLB)", "每进程维护私有页表（Valid/Dirty/Ref 位与物理帧号）+ 全局 4 项全相联 LRU 快表，实时展示翻译流水线", "完全满足 ✓"],
            ["动态优先级 / MLFQ 调度", "同时实现多级反馈队列 (MLFQ, q=2/4/8) 与抢占式动态优先级（带老化防饥饿），支持界面一键热切换", "双算法 ✓"],
            ["页面置换算法", "同时实现 FIFO、LRU、改进型 Clock 三种算法，内置一键多算法横向基准对比引擎", "三算法 ✓"],
            ["拓展：中断、设备与文件系统", "接入 Cudy TR1200 真实网络 I/O 中断、玩客云 128G 远程 Swap 块设备与 Mini-NAS、ESP32-S3 物理按键中断与 RGB 状态灯", "硬核拓展 ✓"],
        ],
    )
    r.h2("1.3 系统特色与创新亮点提炼")
    r.bullets([
        "四架构真实硬件协同：打破纯软件仿真，横跨 ARM64 (macOS)、ARMv7 (Armbian Linux)、MIPS (OpenWrt) 与 Xtensa LX7 (MicroPython) 四种体系结构，实现跨网络真实 Swap 块设备与物理硬件中断。",
        "教室-工作室跨校园网零延迟演示：通过 OpenWrt 母路由器 NAT 端口转发与教室 Windows 串口桥接，讲台按手里的 ESP32-S3 物理键即可远程驱动工作室四机集群并实时回显 RGB 灯效。",
        "课程内核 + 个人桌面 + 408 考研全闭环：不仅完美完成课程内核模拟，还提供 128G 无线云盘、玩客云 Docker 商店、真实 PTY 运维终端与 408 全部高频大题可视化实验室。",
    ])

    # ===================== 第 2 章 =====================
    r.h1("第 2 章  四设备异构分布式系统总体架构与跨校园网部署方案", new_page=True)
    r.h2("2.1 四设备异构硬件拓扑与不可替代分工")
    r.p("本系统将四台真实物理设备纳入同一分布式协作总线，每一台硬件均承担真实且不可替代的操作系统子系统职责，形成完整的计算、存储、网络外设与人机物理中断生态：")
    r.image(CHART_DIR / "capstone_arch.png", "图 2-1  OS-Sim & MuyokOS 四设备异构分布式操作系统实验平台总体架构图", 5.8)
    r.table(
        ["物理设备节点", "硬件规格与系统", "承担的 OS 子系统角色", "核心端口与协议"],
        [
            ["Mac mini\n(192.168.1.124)", "Apple Silicon ARM64\nmacOS", "OS-Sim 异步内核主机 + MuyokOS WebOS 桌面宿主，运行调度器、MMU、WebSocket 实时广播与 408 可视化实验套件", "Kernel :8000\nIRQ :9001\nWebOS :8088"],
            ["玩客云 WS1608\n(192.168.1.158)", "ARMv7 四核 / 1GB RAM\nArmbian + 128G USB", "远程外存 Swap 块设备（脏页真实写入 /mnt/data/virtual_disk.img）、128G 个人云盘存储引擎与 Docker 容器宿主机", "TCP Swap :9002\nSSH 免密管理"],
            ["Cudy TR1200\n(192.168.1.150)", "MT7628 MIPS / 16MB\nOpenWrt 24.10.8", "外部 I/O 设备控制器：接收内核 IO_REQ 后闪烁物理 LED、采集真实路由负载/流量与 ARP 在线终端数并回传中断", "TCP I/O :9000\n回传 :9001"],
            ["ESP32-S3-WROOM-1\n(讲台手持实物外设)", "Xtensa LX7 双核 240MHz\n16MB Flash + 8MB PSRAM", "讲台实物硬件中断源与 OS 状态指示灯：按物理 BOOT 键向内核注入真实进程；WS2812 RGB 灯实时映射内核态", "USB 串口 115200\n校园网 HTTP 桥接"],
        ],
    )
    r.h2("2.2 教室-工作室跨校园网现场展示方案")
    r.p("在实际课程验收场景中，Mac mini、玩客云与 TR1200 路由器部署在工作室有线环境中，统一接入工作室母路由器（OpenWrt，LAN 网段 192.168.1.0/24，上游校园网 WAN IP 为 10.44.95.85）。为确保在教室讲台也能零卡顿展示全部功能，我们在母路由器防火墙配置了两条精确的 DNAT 端口转发规则：外部 WAN:8088 → LAN 192.168.1.124:8088（MuyokOS 个人桌面），外部 WAN:8000 → LAN 192.168.1.124:8000（OS-Sim 内核）。")
    r.p("验收现场，教室内的 Windows 笔记本连入校园网后即可在浏览器直接访问 http://10.44.95.85:8088 丝滑操作工作室集群（已实测校园网跨网段设备 10.40.21.125 成功返回 HTTP 200）。与此同时，将刷好固件的 ESP32-S3-WROOM-1 带进教室并用 Type-C 线直连 Windows 笔记本，运行轻量串口桥接脚本 esp32/win_bridge.py，彻底规避单片机校园网网页认证痛点，实现在讲台手持物理按键实时远程驱动工作室四机集群的完整闭环。")
    r.h2("2.3 系统服务端口与进程持久化规划")
    r.table(
        ["服务进程名称", "部署主机", "监听端口", "守护与持久化方式"],
        [
            ["uvicorn kernel.main:app", "Mac mini (.124)", "TCP :8000 / IRQ :9001", "异步事件循环后台常驻，支持 WebSocket 实时广播"],
            ["uvicorn webos.app:app", "Mac mini (.124)", "TCP :8088", "集成动态热插拔插件发现与全端口静态/API 路由"],
            ["os-sim-swap.service", "玩客云 (.158)", "TCP :9002", "Linux systemd 单元持久化，开机自启、崩溃自动拉起"],
            ["router_io_daemon.sh", "TR1200 (.150)", "TCP :9000", "OpenWrt start-stop-daemon 后台托管 socat 监听"],
            ["esp32/win_bridge.py", "教室 Windows", "USB COM ↔ :8088", "单文件零代理直连脚本，自动扫描 COM 口"],
        ],
    )

    # ===================== 第 3 章 =====================
    r.h1("第 3 章  OS-Sim 核心内核深度设计与双负载实时监控实景", new_page=True)
    r.h2("3.1 进程控制块 (PCB) 与四态转换状态机")
    r.p("OS-Sim 内核采用 Python 异步事件循环（FastAPI + AsyncIO）驱动，主时钟按可调周期（50ms ~ 3000ms，支持单步 Step 与自动运行）推进。每个并发进程由 ProcessControlBlock（PCB）唯一标识，包含以下核心字段：")
    r.table(
        ["PCB 字段", "数据类型", "核心作用与更新机制"],
        [
            ["pid / name", "int / str", "进程全局唯一标识与业务语义名称（如 MatrixCalc、ESP32-IRQ-1）"],
            ["state", "ProcessState", "READY / RUNNING / BLOCKED / TERMINATED 严格四态状态机"],
            ["priority / mlfq_level", "int / int", "抢占式动态优先级数值（支持老化递增）与 MLFQ 所在队列层级 (0/1/2)"],
            ["instructions / pc", "List[Instruction] / int", "由 READ、WRITE、INPUT、OUTPUT 组成的指令序列与当前执行指针 PC"],
            ["page_table", "Dict[int, PageTableEntry]", "进程私有页表：映射 VPN → 物理页框号 PFN 及 Valid、Dirty、Ref 位"],
            ["wait_ticks / finish_tick", "int / Optional[int]", "累计就绪等待时长与完成时刻，用于实时计算平均等待与平均周转时间"],
        ],
    )
    r.h2("3.2 双模式处理器调度器：MLFQ 与抢占式动态优先级")
    r.p("为方便在课堂演示中直观对比不同调度策略的行为差异，内核在 kernel/scheduler.py 中以可热切换方式同时实现了两大经典调度算法：")
    r.bullets([
        "多级反馈队列（MLFQ）：划分三级就绪队列 L0（时间片 q=2）、L1（q=4）、L2（q=8）。新进程进入 L0 以获得最快首次响应；若时间片用尽仍未结束则逐级降入低优队列；若因执行 INPUT/OUTPUT 主动进入 BLOCKED 态，外部中断唤醒后仍保留在原高优层级，确保 I/O 密集型任务享有高吞吐。",
        "抢占式动态优先级调度（Dynamic Priority + Aging）：每次时钟滴答扫描就绪队列最高优先级进程，若严格高于当前运行进程则立刻触发抢占回退；同时对在就绪队列中连续等待超过老化阈值（aging_interval）的进程自动提升优先级，彻底避免低优先级长作业饥饿。",
    ])
    r.h2("3.3 请求分页 MMU、4 项 LRU 快表与远程 Swap 块设备协议")
    r.p("在 kernel/memory.py 中模拟了完整的虚拟内存地址翻译硬件流水线（页大小 256B，物理帧数默认 6~8 帧，全局 4 项全相联 LRU 快表）：")
    r.bullets([
        "1. 地址拆分：指令虚拟地址（如 0x0550）拆为 VPN = addr >> 8 与页内偏移 Offset = addr & 0xFF。",
        "2. 快表检索：优先在 4 项 LRU TLB 中以 (pid, vpn) 检索；命中则刷新 LRU 序直接得 PFN，省去页表查询。",
        "3. 页表查询与缺页中断：TLB 未命中时查进程私有页表；若 Valid=0 则触发缺页中断（page_faults += 1）。",
        "4. 三算法置换决策：空闲物理帧耗尽时，FIFO 淘汰队首最早装入帧；LRU 淘汰 last_used_tick 最小帧；改进型 Clock 按四轮扫描规则优先淘汰 (R=0, D=0) 干净未访问页，其次 (R=0, D=1) 脏页，在降低缺页的同时显著减少磁盘写回。",
        "5. 玩客云 128G 远程 Swap 块设备落盘：当被淘汰帧的脏位 Dirty=1 时，kernel/disk.py 通过 TCP 协议向玩客云 192.168.1.158:9002 发送 WRITE_PAGE 指令，由常驻 systemd 守护进程 os-sim-swap.service 将含进程名与页号标签的 UTF-8 数据块真实写入外接 128G 硬盘的 /mnt/data/virtual_disk.img。",
    ])
    r.h2("3.4 Cudy TR1200 OpenWrt 真实网络 I/O 中断闭环")
    r.p("内核通过 kernel/interrupt.py 在本机 0.0.0.0:9001 建立异步 TCP 中断监听服务。当进程执行 INPUT 或 OUTPUT 指令时，内核将其挂入 BLOCKED 队列并向 Cudy TR1200（192.168.1.150:9000）发送 JSON 报文 IO_REQ。路由器上部署了基于 100KB socat 与纯 Ash Shell 的轻量守护脚本 router_io_daemon.sh：收到 IO_REQ 后闪烁路由器物理指示灯，采集真实的 /proc/loadavg、网卡收发字节数与 ARP 在线终端数（实测回传 load=0.13 rx=571323B clients=6），再将 IRQ_DONE 发回 9001 端口，唤醒对应 PID 回归就绪队列。")
    r.h2("3.5 OS-Sim 核心内核全模块实时运行实景（总览、调度、MMU、日志与外部中断）")
    r.p("OS-Sim 监控台通过 WebSocket（/ws/monitor）与内核实时双向同步，分为「总览与设备拓扑」「内存与页表」「甘特图与算法对比」「内核日志」与「实用工具」五大核心视图。以下 7 张实景截图逐一验证了实践指导书要求的全部内核机制：")
    r.image(SS_DIR / "ossim_1_overview_mlfq.png", "图 3-1  OS-Sim「总览与设备拓扑」：MLFQ 三级队列 (L0/L1/L2) + 5 进程 PCB 状态表与四机物理拓扑", 5.8)
    r.image(SS_DIR / "ossim_6_dynprio_lru.png", "图 3-2  OS-Sim 热切换至「抢占式动态优先级调度 + LRU 页面置换」实时运行截图", 5.8)
    r.image(SS_DIR / "ossim_2_memory_tlb.png", "图 3-3  OS-Sim「内存与页表」视图：物理页框 (V/D/R 标志位)、4 项 LRU 快表 (TLB) 与进程私有页表", 5.8)
    r.image(SS_DIR / "ss_ossim_thrash.png", "图 3-4  OS-Sim 8 帧抖动基准负载 (Thrashing) 高频缺页中断与脏页写回实时监控截图", 5.8)
    r.image(SS_DIR / "ossim_7_io_blocked_tr1200.png", "图 3-5  OS-Sim I/O 密集型负载：进程进入 BLOCKED 阻塞队列等待 TR1200 路由器真实 TCP 中断截图", 5.8)
    r.image(SS_DIR / "ossim_4_kernel_logs.png", "图 3-6  OS-Sim「内核日志」视图：逐 Tick 记录调度切换、TLB 命中、缺页置换、脏页落盘与 IRQ 唤醒明细", 5.8)
    r.image(SS_DIR / "ossim_5_homelab_tools.png", "图 3-7  OS-Sim「实用工具」视图：玩客云 128G 远程外存状态、NAS 文件管理与 TR1200 物理 LED 巡检回执", 5.8)

    r.h2("3.6 OS-Sim 内核 REST API 与 WebSocket 实时广播协议")
    r.p("OS-Sim 内核遵循控制面与展示面分离的微内核设计思想，通过标准化 HTTP REST 与 WebSocket 接口向外暴露完整内核控制能力，既服务于 Web 监控台与 CLI TUI，也为 ESP32-S3 物理按键联动提供低延迟调用通道：")
    r.table(
        ["接口路径", "方法/协议", "核心参数与功能语义"],
        [
            ["/api/state", "GET", "返回当前完整内核快照（tick、调度队列、PCB、页表、TLB、物理帧、甘特图与统计）"],
            ["/api/control/step", "POST", "单步推进内核 1 个系统时钟 Tick，并立即广播新快照"],
            ["/api/control/start / pause", "POST", "启动或暂停内核异步自动时钟循环"],
            ["/api/control/reset", "POST", "热切换负载（default/thrashing/io_intensive）、置换算法（FIFO/LRU/CLOCK）与调度策略"],
            ["/api/process/spawn", "POST", "运行时动态注入新进程（支持网页表单与 ESP32-S3 BOOT 键实时创建 ESP32-IRQ-N）"],
            ["/api/compare", "GET", "在不干扰当前实时会话的情况下，离线同条件跑完 FIFO/LRU/CLOCK 并返回横向指标表"],
            ["/api/irq", "POST", "支持手动或外部设备注入中断事件，唤醒对应 BLOCKED 进程"],
            ["/ws/monitor", "WebSocket", "全双工实时状态推送通道，每个 Tick 或外部中断到达时 10ms 内同步刷新前端界面"],
        ],
    )

    r.h2("3.7 玩客云 128G 远程 Swap 块设备协议与磁盘槽位映射")
    r.p("为使页面置换的脏页写回真正落盘到远程物理硬盘，本系统在玩客云 WS1608 上以 systemd 守护进程运行 io_device/swap_daemon.py（监听 TCP :9002），对外接 128G 硬盘挂载点 /mnt/data/virtual_disk.img 实施定长 256B 页槽读写，并复用同一端口提供硬件遥测与个人云盘存储服务：")
    r.table(
        ["TCP 协议命令", "请求格式", "玩客云底层硬件执行动作与响应"],
        [
            ["WRITE_PAGE", "WRITE_PAGE <pid> <vpn> <b64_data>", "按 slot = (pid*32 + vpn) * 256 计算偏移，seek 后将脏页真实 fsync 写入 virtual_disk.img"],
            ["READ_PAGE", "READ_PAGE <pid> <vpn>", "从 virtual_disk.img 对应槽位读取 256B 页面数据并以 Base64 返回内核装入物理帧"],
            ["SYS_INFO", "SYS_INFO", "实时读取 /mnt/data 磁盘余量、/proc/meminfo 可用内存与 ARM SoC 温度传感器"],
            ["FILE_LIST / PUT / GET / DEL", "FILE_* <name> [b64]", "直接操作 /mnt/data/os_sim_files/ 目录，支撑 MuyokOS 128G 无线文件云盘与流式播放"],
        ],
    )

    # ===================== 第 4 章 =====================
    r.h1("第 4 章  ESP32-S3-WROOM-1 物理硬件中断源与双向状态灯联动", new_page=True)
    r.h2("4.1 硬件选型与零重型 IDE 极简烧录方案")
    r.p("为了在教室答辩现场给老师和同学提供最直观的「物理硬件中断」演示体验，本系统引入了一块 ESP32-S3-WROOM-1（N16R8：双核 Xtensa LX7 240MHz、16MB Flash、8MB PSRAM、板载 WS2812 RGB 灯与 GPIO0 物理 BOOT 按键）。项目摒弃了动辄数 GB 的重型编译环境，直接在 Python 虚拟环境中使用 esptool 刷入官方 MicroPython v1.24.1，并通过 mpremote 写入自研精简固件 esp32/main.py，一次烧录即可作为即插即用智能硬件外设长期运行。")
    r.h2("4.2 双向硬件联动通信协议设计")
    r.p("ESP32-S3 通过 115200 波特率 USB-CDC 串口与主机交换轻量换行分隔 JSON 报文，并经由教室 Windows 上的 esp32/win_bridge.py 跨校园网与工作室 MuyokOS（/api/plugins/esp32_hub/*）双向同步：")
    r.table(
        ["通信方向", "JSON 报文示例", "触发条件与系统联动效果"],
        [
            ["ESP32 → 内核\n(硬件中断)", "{\"event\":\"irq\", \"source\":\"ESP32-S3 BOOT\"}", "按下物理 BOOT 键（280ms 消抖）→ 立即向 OS-Sim 动态注入高优先级进程 ESP32-IRQ-N，或单步推进/启停内核"],
            ["ESP32 → 桌面\n(周期遥测)", "{\"event\":\"telemetry\", \"temp_c\":32, \"free_kb\":182.0}", "每 2 秒自动上报 ESP32-S3 片内 MCU 温度与空闲堆内存，实时刷新桌面 KPI 卡片"],
            ["内核 → ESP32\n(自动状态灯)", "{\"cmd\":\"mode\", \"state\":\"running|io|fault|idle\"}", "后端每 0.6s 同步 OS-Sim 状态：缺页闪红、I/O 阻塞亮黄、CPU 运行亮蓝、空闲亮绿"],
            ["桌面 → ESP32\n(手动控灯)", "{\"cmd\":\"rgb\", \"r\":0, \"g\":120, \"b\":255}", "网页端调色盘或闪烁寻机按钮实时驱动板载 WS2812 RGB 灯（同时兼容 GPIO48/GPIO38）"],
        ],
    )
    r.h2("4.3 物理按键三种联动模式与实机联调效果")
    r.p("在 ESP32-S3 外设控制台中，用户可根据演示需要随时切换按下板载 BOOT 物理键对 OS-Sim 的触发行为：① 默认「动态注入硬件进程」模式，每按一次在内核中实时创建名为 ESP32-IRQ-N 的高优先级进程（含 READ/WRITE/OUTPUT 指令）并立刻参与调度；②「手动时钟脉冲」模式，将物理按钮变为 CPU 外部单步时钟源；③「讲台遥控器」模式，一键启动或暂停内核。实机联调中已成功观测到按键触发 PID #6 注入、Tick 推进至 #40 且板载 RGB 同步变蓝的完整硬件闭环。")
    r.image(SS_DIR / "ss_esp32.png", "图 4-1  MuyokOS「ESP32-S3 外设」实时硬件控制台与 OS-Sim 双向联动界面截图", 5.8)
    r.image(SS_DIR / "ossim_8_esp32_spawn_pid6.png", "图 4-2  按下 ESP32-S3 物理 BOOT 键后，OS-Sim 实时动态注入高优先级进程 PID #6 (ESP32-IRQ-1) 实景截图", 5.8)

    # ===================== 第 5 章 =====================
    r.h1("第 5 章  MuyokOS 个人桌面架构与全套原生实用系统应用实景", new_page=True)
    r.h2("5.1 桌面窗口管理器、热插拔插件体系与原生视觉美学")
    r.p("为了将 OS-Sim 从单一实验页面升维为真正好用的个人操作系统门户，本人独立开发了 MuyokOS WebOS（webos/）。前端零外部框架依赖，原生实现多窗口拖拽、置顶（z-index 管理）、最小化/最大化、右下角自由缩放、全局快捷键 Spotlight 搜索（/ 或 Cmd+K）、持久化自定义壁纸上传以及底部毛玻璃 Dock 栏。")
    r.p("在视觉设计上，彻底摒弃了泛滥的蓝紫霓虹渐变模板，采用克制的原生中性石墨灰窗口（主画布 #16171a、表面 #1e2025、单一钢蓝强调色 #3b82f6）配合借鉴 macOS Big Sur / Sequoia 风格的彩色圆角矩形（Squircle）矢量 SVG 图标，实现极高辨识度与原生操作系统质感。后端 webos/app.py 实现了免修改主代码的「热插拔插件机制」：自动扫描 webos/plugins/*/manifest.json 挂载静态页面，并动态注册 plugin.py 路由。")
    r.image(SS_DIR / "ss_muyokos.png", "图 5-1  MuyokOS 个人桌面全景截图（macOS 风格彩色矢量图标、128G 存储环形组件与玻璃 Dock）", 5.8)

    r.h2("5.2 玩客云 Docker 应用市场、容器管理与插件脚手架")
    r.p("将早期静态「插件开发」模块全面进化为直连玩客云 WS1608 真实 Docker 引擎的「应用市场」（webos/plugins/docker_store/）。通过配置 Mac mini 至玩客云的免密 SSH 通道，系统实时同步玩客云上与 CasaOS 共享的真实容器（已自动接管运行中的 openlist :5244 与 gopeed :9999），精选 7 款适配 ARMv7 + 128G 硬盘的轻量自托管应用（Memos、Navidrome、OpenSpeedTest、Uptime Kuma、Nginx 等），支持一键挂载 /mnt/data 部署、自定义镜像部署、容器启停/重启/实时日志查看，并在第三标签页完整保留了 MuyokOS 热插拔插件开发规范与「一键生成插件脚手架」功能。")
    r.image(SS_DIR / "ss_docker.png", "图 5-2  MuyokOS「应用市场」直连玩客云真实 Docker 引擎运行实景截图", 5.8)

    r.h2("5.3 基于真实 PTY 与本地化 xterm.js 的三机免密运维终端")
    r.p("在 webos/plugins/web_terminal/ 中，利用 Python 标准库 pty.openpty() + fcntl(TIOCSWINSZ) 实现了真正的伪终端 WebSocket 后端，前端将 xterm.js 与 fit 插件本地打包至 vendor/ 目录实现局域网离线零延迟加载。完整支持 256 色 ANSI、Tab 补全、Ctrl+C、vim/top 交互及窗口自适应缩放。顶部集成三机免密一键切换栏：Mac mini 本机 zsh、玩客云 Armbian root（ed25519 免密）以及 Cudy TR1200 OpenWrt root（专用 2048 位 RSA 免密）。")
    r.image(SS_DIR / "ss_terminal.png", "图 5-3  MuyokOS「运维终端」真实 PTY + xterm.js 三机一键免密终端截图", 5.8)

    r.h2("5.4 128G 无线云盘、手机扫码快传与跨设备剪贴板")
    r.p("围绕宿舍与实验室日常刚需，MuyokOS 深度整合玩客云 128G 外接硬盘与局域网通信能力：内置「文件云盘」支持拖拽上传、在线流式播放图片/MP4/FLAC 与下载删除；「手机快传（qr_airdrop）」自动生成局域网直连二维码，手机微信/浏览器扫码即可免 App 批量传图到 128G 盘；「跨设备剪贴板（clipboard_sync）」实现 Mac、Windows 与手机间的实时文本与代码片段互传。")
    r.image(SS_DIR / "ss_airdrop.png", "图 5-4  「手机快传」局域网扫码直连玩客云 128G 硬盘上传界面截图", 5.75)
    r.image(SS_DIR / "ss_clipboard.png", "图 5-5  「跨设备剪贴板」多终端即时文字与链接同步界面截图", 5.75)

    r.h2("5.5 Homelab 服务导航、路由工具与专注待办")
    r.p("「服务导航（quick_bookmarks）」聚合玩客云 CasaOS、OpenList、Gopeed、TR1200 OpenWrt 后台与 OS-Sim 入口，内置实时 HTTP 连通性与毫秒级延迟探测；内置「路由工具」支持扫描局域网 ARP 活跃设备、一键发送 Wake-on-LAN 魔术包远程开机与闪烁 TR1200 物理 LED；「专注与待办（pomodoro_focus）」则提供 25 分钟番茄工作法计时器与跨设备持久化待办清单。")
    r.image(SS_DIR / "ss_bookmarks.png", "图 5-6  「服务导航」家庭实验室多服务入口与实时连通探测界面截图", 5.75)
    r.image(SS_DIR / "ss_pomodoro.png", "图 5-7  「专注与待办」番茄钟计时器与持久化任务清单界面截图", 5.75)

    r.h2("5.6 MuyokOS 热插拔插件规范与后端系统 API 架构")
    r.p("MuyokOS 借鉴微内核思想，将桌面宿主（webos/app.py）与业务应用彻底解耦。任意开发者只需在 webos/plugins/<plugin_id>/ 目录下放入声明式 manifest.json 与前端 index.html（可选 plugin.py 导出 FastAPI router），无需修改一行主程序代码即可热加载至桌面、Dock 栏与 Spotlight 搜索。核心系统 API 规划如下表：")
    r.table(
        ["API 路由前缀", "所属子系统", "核心能力说明"],
        [
            ["/api/wallpaper (GET/POST/DELETE)", "个性化桌面", "持久化自定义高清壁纸上传、加载与一键恢复内置主题"],
            ["/api/drive/* (list/upload-raw/stream/file)", "128G 无线云盘", "直连玩客云 128G 硬盘（断网自动回落本地），支持视频/音频 HTTP 流式在线预览"],
            ["/api/router/* (devices/wol/led)", "路由器管控", "实时扫描局域网 ARP 主机、UDP 广播发送 WOL 魔术包唤醒电脑、触发 TR1200 物理 LED 闪烁"],
            ["/api/plugins/docker_store/*", "Docker 应用市场", "SSH 免密代理玩客云 Docker 引擎（catalog/deploy/action/logs）与插件脚手架生成（scaffold）"],
            ["/api/plugins/web_terminal/ws", "真实 PTY 终端", "基于伪终端的双向 WebSocket 字节流，支持 TIOCSWINSZ 动态行列缩放与三机免密切换"],
            ["/api/plugins/esp32_hub/*", "ESP32-S3 硬件中心", "接收教室桥接上报的物理中断与遥测（ingest）、下发 RGB 队列（poll/command）并联动 OS-Sim"],
        ],
    )

    # ===================== 第 6 章 =====================
    r.h1("第 6 章  408 操作系统考研高频大题可视化实验套件详解", new_page=True)
    r.p("为将本学期大学操作系统课程与 408 考研全部核心大题考点可视化打通，本人在 MuyokOS 中以热插拔插件形式独立开发了四套交互式专题实验平台，完整覆盖「进程同步 PV 大题、银行家死锁避免、磁盘移臂调度与 UNIX Inode、虚拟地址二级页表与动态分区」四大高分模块，每一模块均支持参数自由修改与实时动画演进。")

    r.h2("6.1 PV 同步大题六合一实验室（含 408 历年真题填空判卷）")
    r.p("webos/plugins/os_pv_sync/ 完整集成了六大交互子模块：① 生产者-消费者 6 格循环缓冲区（内置「一键复现颠倒 P(mutex) 与 P(empty) 导致死锁」反例动画，实时显示信号量变负阻塞）；② 容量为 1 的苹果橘子水果盘问题（直观验证为何单容量天然互斥、无需额外 mutex）；③ 读者-写者问题（动态对比「读者优先导致写者饥饿」与「加公平锁 w=1 阻断新读者插队」）；④ 交互式前驱图（DAG）点击解锁实验；⑤ 哲学家进餐圆桌动画（对比朴素 5 人死锁与奇偶破环策略）；⑥ 408 历年真题（2011 银行取号 / 2014 车间防满架死锁 / 2019 哲学家取碗 / 2020 五进程前驱）在线填空自动批改判卷与评分细则解析。")
    r.image(SS_DIR / "ss_pv.png", "图 6-1  408「PV 同步大题」六合一可视化实验室与信号量实时高亮界面截图", 5.8)

    r.h2("6.2 银行家算法与资源分配图实验室")
    r.p("webos/plugins/os_banker/ 内置 408 经典安全态、不安全态与紧平衡态三套预设，支持直接在线编辑 Max、Allocation 与 Available 矩阵并自动重算 Need；支持「单步安全性检查（Step）」逐步追踪 Work 向量吸收与安全序列生成；支持 4 步动态请求试探（Request ≤ Need → Request ≤ Available → 试探分配 → 安全性检验，不安全自动回滚），并在右侧同步渲染资源分配与尚需状态图。")
    r.image(SS_DIR / "ss_banker.png", "图 6-2  408「银行家算法」矩阵编辑、单步安全序列推演与资源分配图截图", 5.8)

    r.h2("6.3 磁盘移臂调度动画与 UNIX 混合索引 Inode 计算器")
    r.p("webos/plugins/os_disk_fs/ 包含两大文件系统高频考点：① 磁盘移臂调度支持 FCFS、SSTF、SCAN（电梯）、C-SCAN、LOOK、C-LOOK 六大算法，动态绘制 0~199 柱面磁头移动折线动画，并用柱状图横向对比总寻道长度与平均寻道长度；② UNIX 混合索引 Inode 计算器允许自由配置磁盘块大小（1KB/2KB/4KB）、地址项字节数与直接地址项数，输入任意逻辑块号即实时高亮命中层级（直接/一级/二级/三级间址）、计算精确索引下标与总访盘次数。")
    r.image(SS_DIR / "ss_disk.png", "图 6-3  408「磁盘与索引」六大磁盘调度轨迹动画与横向性能对比截图", 5.8)

    r.h2("6.4 32 位虚拟地址二级页表位拆分与动态分区实验室")
    r.p("webos/plugins/os_mem_408/ 聚焦内存管理两大计算大题：① 虚拟地址位拆分器支持输入任意 32 位十六进制虚拟地址（如 0x00401234 或 2020 年 408 真题地址），实时展示二进制位条拆分出的页目录号 PDX、二级页表号 PTX 与页内偏移 Offset，并逐步列出三次访存的物理地址推导公式；② 512KB 动态分区模拟器可视化对比首次适应（FF）、最佳适应（BF）与最坏适应（WF）的外部碎片差异，支持点击内存块释放并自动合并相邻空闲分区。")
    r.image(SS_DIR / "ss_mem408.png", "图 6-4  408「内存与页表」32 位二级页表位拆分与动态分区可视化截图", 5.8)

    # ===================== 第 7 章 =====================
    r.h1("第 7 章  多算法性能基准实测与自动化单元测试验证", new_page=True)
    r.h2("7.1 OS-Sim 双基准负载多页面置换算法实测对比")
    r.p("调用内核内置多算法离线对比引擎（/api/compare），分别在 6 帧标准负载（default_workload）与 8 帧抖动基准负载（thrashing_workload）下对 FIFO、LRU、改进型 Clock 三种算法进行了同条件完整闭环测算，实测指标如下：")
    rows_d = [[x["algorithm"], str(x["total_ticks"]), f"{x['tlb_hit_rate']:.2f}%", str(x["page_faults"]),
               f"{x['page_fault_rate']:.2f}%", str(x["page_replacements"]), str(x["dirty_writebacks"])] for x in cmp_data["default"]]
    r.table(["标准负载 (6帧)", "总Tick", "TLB命中率", "缺页次数", "缺页率", "置换次数", "脏页写回"], rows_d)
    rows_t = [[x["algorithm"], str(x["total_ticks"]), f"{x['tlb_hit_rate']:.2f}%", str(x["page_faults"]),
               f"{x['page_fault_rate']:.2f}%", str(x["page_replacements"]), str(x["dirty_writebacks"])] for x in cmp_data["thrashing"]]
    r.table(["抖动基准 (8帧)", "总Tick", "TLB命中率", "缺页次数", "缺页率", "置换次数", "脏页写回"], rows_t)
    r.image(SS_DIR / "ossim_3_compare_gantt.png", "图 7-1  OS-Sim「甘特图与算法对比」实景截图：CPU 调度甘特图 + FIFO / LRU / Clock 一键对比结果", 5.8)
    r.image(CHART_DIR / "capstone_ossim.png", "图 7-2  OS-Sim 多页面置换算法在 Thrashing 8 帧基准负载下的性能对比柱状图", 5.7)
    r.p("深度剖析：在 6 帧标准负载下，改进型 Clock 将脏页写回远程磁盘的次数从 FIFO/LRU 的 8 次降至 7 次；在 8 帧抖动负载下，改进型 Clock 同时实现最低缺页次数（14 次）、最低置换次数（6 次）、最低脏页写回次数（2 次，较 FIFO/LRU 下降 33.3%）以及更高的 TLB 命中率（21.74% vs FIFO 的 17.39%），有力证明了综合考量访问位 R 与修改位 D 在远程 Swap 高延迟场景下的工程优势。")

    r.h2("7.2 全链路自动化单元测试验证 (pytest 8/8 全部通过)")
    r.p("项目构建了覆盖内核核心与 WebOS 全链路的 8 项自动化单元测试，验证 FIFO/LRU/Clock 分页达标、动态优先级老化、真实 TCP I/O 中断闭环、FastAPI/WebSocket、远程 Swap 块设备读写以及 MuyokOS 插件与 WOL 接口，实测 0.3s 内 8/8 全绿通过：")
    r.table(
        ["测试用例名称", "覆盖子系统", "关键验证断言", "结果"],
        [
            ["test_kernel_core_and_paging[FIFO]", "内核调度 + FIFO", "≥5 进程、四类指令、≥10 VPN、≥5 缺页、≥3 置换、脏页落盘", "PASSED ✓"],
            ["test_kernel_core_and_paging[LRU]", "内核调度 + LRU", "同上核心指标 + LRU 淘汰顺序正确性", "PASSED ✓"],
            ["test_kernel_core_and_paging[CLOCK]", "内核调度 + Clock", "同上核心指标 + 访问位/修改位四轮扫描正确性", "PASSED ✓"],
            ["test_dynamic_priority_scheduler", "动态优先级调度", "抢占逻辑 + 老化机制防饥饿 + 全体进程正常终止", "PASSED ✓"],
            ["test_real_tcp_io_interrupt_roundtrip", "TCP 异步中断", "真实本地 TCP 模拟路由器收 IO_REQ 并回传 IRQ_DONE 唤醒进程", "PASSED ✓"],
            ["test_fastapi_endpoints_and_websocket", "REST & WebSocket", "验证 /api/state、/api/control/*、/api/compare 与 /ws/monitor", "PASSED ✓"],
            ["test_remote_swap_block_server_roundtrip", "远程 Swap 块设备", "验证 swap_daemon TCP 协议读写一致性与持久化", "PASSED ✓"],
            ["test_webos_desktop_plugins_drive_and_wol", "MuyokOS 全栈", "验证桌面渲染、热插拔插件发现、云盘上传与 WOL 接口", "PASSED ✓"],
        ],
    )
    r.image(SS_DIR / "term_pytest.png", "图 7-2  OS-Sim & MuyokOS 自动化测试套件 (pytest -v) 8/8 全部通过真实终端截图", 5.8)

    # ===================== 第 8 章 =====================
    r.h1("第 8 章  工程开发中的八大真实难题排查实录与实践总结", new_page=True)
    r.h2("8.1 跨设备联调中的八大真实排障案例")
    r.p("将理论操作系统落地到四台异构硬件的真实网络环境中，必然伴随大量教科书未曾提及的底层工程障碍。下表忠实记录了开发过程中最具代表性的八次排障经历与根治方案，充分体现工程问题分析与解决能力：")
    r.table(
        ["序号", "真实问题现象", "底层根因定位", "最终工程解决方案"],
        [
            ["1", "Cudy TR1200 安装 python3-light 失败", "16MB NOR 闪存 /overlay 仅剩 6.5MB < 需求 9.4MB", "改用仅 100KB 的 socat + 原生 Ash 编写 router_io_daemon.sh，实现零 Python 完整 TCP 中断闭环"],
            ["2", "OpenWrt 上 socat EXEC 传参丢失", "BusyBox 精简版 socat 的 EXEC 模式不解析多参数", "改用 SYSTEM:${SELF_PATH} --handle 机制稳定解析 IO_REQ 并回发 IRQ_DONE"],
            ["3", "运维终端免密连 TR1200 持续报 Permission denied", "经 ssh -v 与 logread 查明小闪存 Dropbear 仅编入 RSA、不支持 ed25519", "生成专用 2048 位 RSA 密钥写入 /etc/dropbear/authorized_keys 并绑定 ~/.ssh/config"],
            ["4", "MuyokOS 动态插件 POST 接口报 500 异常", "importlib 动态加载 plugin.py 未注册 sys.modules，导致 Pydantic v2 解析注解失败", "在 webos/app.py 执行模块前加入 sys.modules[mod_name] = mod，彻底根治全部插件"],
            ["5", "ESP32 串口桥接访问本机 8088 报 HTTP 502", "urllib.request 默认继承系统环境变量 http_proxy 劫持内网流量", "构建 ProxyHandler({}) 直连 opener，彻底免疫本机与 Windows 代理干扰"],
            ["6", "玩客云 CasaOS 拉取 Docker 镜像超时", "默认直连 Docker Hub 受限且 8GB 板载 eMMC 空间告急", "在 /etc/docker/daemon.json 配置国内加速源并将 data-root 迁移至 128G 硬盘 /mnt/data/docker"],
            ["7", "玩客云重启 swap_daemon 时误杀自身 SSH", "pkill -f 匹配到当前 SSH 命令行字符串", "编写标准 systemd 单元 /etc/systemd/system/os-sim-swap.service 实现规范守护与开机自启"],
            ["8", "ESP32-S3 不同板本 RGB 引脚差异（GPIO48 vs 38）", "DevKitC-1 v1.0 与 v1.1/YD 板载 WS2812 接在不同引脚", "固件中同时初始化并驱动 GPIO48 与 GPIO38 两个 NeoPixel 实例，全板本即插即亮"],
        ],
    )

    r.h2("8.2 自研项目核心模块索引清单")
    r.p("全部源码均托管于个人 GitHub 公开仓库 https://github.com/muyang2715/os-sim，正文聚焦系统架构、功能实景与性能分析，不以大段代码凑页，核心目录与文件职责索引如下：")
    r.table(
        ["模块路径", "核心职责说明"],
        [
            ["kernel/models.py, scheduler.py, memory.py", "OS-Sim 核心 PCB 状态机、MLFQ/动态优先级调度器、页表、4 项 LRU TLB 与 FIFO/LRU/Clock 置换"],
            ["kernel/disk.py, interrupt.py, engine.py, main.py", "远程玩客云 Swap 块设备驱动、异步 TCP 中断控制器、主时钟引擎与 FastAPI/WebSocket 服务"],
            ["io_device/swap_daemon.py, router_io_daemon.sh", "玩客云 128G 远程 Swap+NAS 守护进程（systemd）与 TR1200 OpenWrt 轻量路由 I/O 守护脚本"],
            ["esp32/main.py, esp32/win_bridge.py", "ESP32-S3 MicroPython 物理按键中断/RGB 固件与教室 Windows 跨校园网 USB 串口桥接脚本"],
            ["webos/app.py, webos/static/index.html", "MuyokOS 桌面后端（热插拔插件发现、云盘流媒体、WOL、壁纸）与原生石墨灰/macOS 图标桌面"],
            ["webos/plugins/* (10 款热插拔插件)", "涵盖 Docker 应用市场、真实 PTY 运维终端、ESP32 控制台、408 四大实验套件及日常效率插件"],
            ["tests/test_os_sim.py, tests/test_webos.py", "8 项端到端自动化单元测试套件（pytest 8/8 通过）"],
        ],
    )

    r.h2("8.3 实践总结与未来展望")
    r.p("本次操作系统课程实践彻底改变了我对操作系统的认知方式：通过亲手搭建四台异构物理设备的协同体系、解决 OpenWrt 闪存受限与 Dropbear 算法兼容等真实底层故障、并打造出集课程内核监控、408 考研可视化大题与日常 Homelab 运维于一体的 MuyokOS 个人桌面，我真正体会到了系统级软件设计的魅力与严谨性。未来我将在现有基础上继续拓展多核 SMP 调度模拟、基于权限位的文件系统树以及多用户安全认证，使 MuyokOS 成为伴随整个计算机学习与工程生涯的专属平台。")

    return r.save("0_操作系统课程实践_模拟设计一个简单的操作系统.docx")


if __name__ == "__main__":
    p, pages = build_capstone_no_code_padding()
    print(f"Report 0 (NO CODE PADDING): {p.name} | {p.stat().st_size // 1024} KB | body_est_pages={pages}")
