# MY-Kernel & MuyokOS

> **受微内核思想启发的白盒教学操作系统内核 + 异构多机分布式个人工作台**  
> 南京信息工程大学 · 操作系统课程实践项目（端—边—网—云五节点协同）

---

## 0. 项目定位（先分清“核”与“壳”）

传统操作系统课程实验大多停留在单机纯内存模拟——用 `print("收到中断")` 假装硬件中断，用 Python 数组假装磁盘 Swap，答辩完即吃灰。

本项目采用 **“底层白盒仿真内核 + 上层微内核插件外壳 + 真实异构物理硬件闭环”** 的设计思路：

- **底层核心（`kernel/` · MY-Kernel）**：独立运行的逻辑时钟（Tick）驱动操作系统仿真内核，完整实现 **PCB 七状态机、MLFQ/RR/SJF/EDF/LLF/PIP 调度、分页 + TLB 快表 + 缺页置换（FIFO/LRU/改进型 Clock）、信号量/银行家算法、文件系统与外部中断控制器**，并通过 WebSocket 实时白盒暴露每一拍的内部状态。
- **上层外壳（`webos/` · MuyokOS）**：借鉴 **微内核（Microkernel）**“最小核心 + 外围服务解耦 + 消息总线通信 + 故障隔离”的架构哲学，将真实外设驱动、实验工作台与日常生产力工具全部封装为热插拔插件，使其既能承载全部课程实验，又能作为个人私有云长期运行。

---

## 1. 总体架构与五节点硬件拓扑（答辩第一部分）

系统横跨 **ARM64 / ARMv7 / MIPS / Xtensa / x86_64** 五种异构硬件平台，构成完整的 **端—边—网—云** 协同闭环：

```mermaid
flowchart LR
    subgraph Cloud["云端 · x86_64"]
        VPS["公网 Linux 云服务器\nNAT 转发 / 代码同步 / 异地节点"]
    end

    subgraph Network["网络与边界 · OpenWrt"]
        MR["母路由 OpenWrt\n校园网 DNAT :8088 / :8000"]
        TR["Cudy TR1200 (MIPS)\nOpenWrt 6.6 · /sys/class/leds\n/proc/interrupts 实时采样"]
    end

    subgraph Edge["工作室边缘集群"]
        MAC["Mac mini (ARM64 · macOS)\nMY-Kernel 内核 :8000 / IRQ :9001\nMuyokOS 宿主 :8088\nCUPS 激光打印服务"]
        OC["玩客云 WS1608 (ARMv7 · 128G)\nSFTP 远程 Swap 落盘\nDocker 应用市场 / Nginx 静态托管"]
        PRT["Fuji Xerox P228 db\n真实 IPPS 物理激光打印机"]
    end

    subgraph Device["物理终端 · Xtensa"]
        ESP["ESP32-S3-WROOM-1\n物理 BOOT 中断键\nWS2812 RGB 状态灯"]
    end

    ESP -- "USB/COM 串口桥接 -> TCP :9001" --> MAC
    MAC -- "SFTP 脏页换出 / SSH Docker" --> OC
    MAC -- "SSH /proc 遥测 & sysfs 控灯" --> TR
    MAC -- "CUPS SPOOLing 真打印" --> PRT
    MR -- "校园网反向代理穿透" --> MAC
    VPS -. "公网镜像与异地同步" .- MAC
```

### 各硬件节点不可替代的职责分工

| 节点 | 架构与系统 | 核心职责 | 对应的 OS 原理 |
| :--- | :--- | :--- | :--- |
| **Mac mini** | Apple Silicon ARM64 · macOS | 运行 MY-Kernel 内核、MuyokOS 宿主、内置反代与 CUPS 打印服务 | CPU 调度中枢、微内核宿主、SPOOLing 假脱机 |
| **玩客云 WS1608** | ARMv7 32-bit · Armbian + 128G 盘 | 承载 `os_sim_swap.img` 远程 Swap 文件、128G 云盘、Docker 容器与 Nginx 站点 | 虚拟内存外存 Swap、VFS 挂载、容器 Namespace |
| **Cudy TR1200** | MT7628 MIPS · OpenWrt 6.6 | 子网网关、`/proc/interrupts` 硬中断采样、`/sys/class/leds` 实体控灯 | 嵌入式内核、设备树驱动、网络协议栈 ARP/DHCP |
| **ESP32-S3-WROOM-1** | Xtensa LX7 · MicroPython | 物理 BOOT 键注入外部中断进程，WS2812 RGB 灯实时反馈内核运行态 | 中断驱动 I/O（IRQ）、异步外设状态反馈 |
| **激光打印机 (P228 db)** | IPPS / CUPS | 接收桌面上传/云盘文件真实出纸，并同步向 MY-Kernel 注入打印进程 | SPOOLing 假脱机输出井、独占外设共享 |
| **公网云服务器** | x86_64 · Linux | 公网 NAT 转发、`/root/lab/os-sim` 异地代码同步与外网展示节点 | 跨网部署与异地容灾 |

### 全栈安全鉴权入口

为保障系统部署在校园网中的访问安全，[webos/auth.py](webos/auth.py) 实现了全栈鉴权：**12 万轮 PBKDF2-HMAC-SHA256** 加盐口令存储、`HMAC-SHA256` 签名的 `HttpOnly` 会话 Cookie、单 IP 5 次失败自动锁定 60 秒，同时拦截 HTTP 接口与 WebSocket 终端会话。

<p align="center">
  <img src="reports/screenshots/ss_login.png" width="46%" alt="MuyokOS 锁屏登录" />
  <img src="reports/screenshots/ss_muyokos.png" width="51%" alt="MuyokOS 桌面总览" />
</p>

---

## 2. 核心重点：MY-Kernel 白盒教学内核详解（答辩第二部分）

`kernel/` 是整个项目的核心引擎，围绕五大操作系统经典子系统构建：

### 2.1 Tick 驱动引擎与进程调度（[kernel/scheduler.py](kernel/scheduler.py)）
- **完整 PCB 结构**：维护 `pid`、`state`（创建 / 活动就绪 / 静止就绪 / 执行 / 活动阻塞 / 静止阻塞 / 终止）、动态优先级、时间片配额、指令流与页表指针。
- **多策略调度器**：内置 **RR（时间片轮转）、SJF（短作业优先）、动态优先级、MLFQ（多级反馈队列）**，并在专题实验中拓展了实时调度 **EDF / LLF** 与 **优先级继承协议（PIP，解决优先级倒置）**。

<p align="center">
  <img src="reports/screenshots/ossim_1_overview_mlfq.png" width="92%" alt="MY-Kernel 内核总览与 MLFQ 调度" />
</p>

### 2.2 虚拟内存、TLB 快表与玩客云 128G 真实 Swap（[kernel/memory.py](kernel/memory.py)、[kernel/disk.py](kernel/disk.py)）

```mermaid
flowchart LR
    VA["逻辑地址\n(页号 P + 偏移 d)"] --> TLB{"查 TLB 快表"}
    TLB -- "命中 (快速路径)" --> PA["拼接物理帧号\n直接访存"]
    TLB -- "未命中" --> PT{"查页表\n有效位 V"}
    PT -- "V = 1" --> UPD["回填 TLB"] --> PA
    PT -- "V = 0 (缺页中断)" --> REP["页面置换\nFIFO / LRU / 改进型 Clock"]
    REP -- "淘汰脏页 (M=1)" --> SWAP["SFTP 真实写入\n玩客云 128G os_sim_swap.img"]
    SWAP --> LOAD["换入目标页并更新页表"] --> PA
    REP -- "淘汰干净页 (M=0)" --> LOAD
```

- **真实远程 Swap 落盘**：当物理帧满且淘汰脏页时，内核通过 Paramiko SFTP 将页帧真实写入玩客云 128G 硬盘的 `/mnt/data/os_sim_swap.img`，彻底告别“数组假写盘”。
- **一键多算法横向对比**：同一工作负载下并行评测 **FIFO / LRU / 改进型 Clock** 的缺页次数、TLB 命中率与甘特图分布。

<p align="center">
  <img src="reports/screenshots/ossim_2_memory_tlb.png" width="48%" alt="MY-Kernel 页表与 TLB 视图" />
  <img src="reports/screenshots/ossim_3_compare_gantt.png" width="49%" alt="甘特图与多算法置换对比" />
</p>

### 2.3 外部硬件中断闭环（[kernel/interrupt.py](kernel/interrupt.py) + [esp32/win_bridge.py](esp32/win_bridge.py)）
- 内核监听 TCP `:9001` 外部中断端口，配合支持热插拔自动重连的串口桥接脚本，打通 **“物理按键 → 真实中断 → 内核注入进程 → 实体 LED 反馈”**：
  1. 现场按下 **ESP32-S3 物理 BOOT 键** → 触发外部中断 → MY-Kernel 实时动态注入进程 `ESP32-IRQ-N`；
  2. 内核运行状态实时反向驱动板载 **WS2812 RGB 灯**（运行蓝 / I/O 阻塞黄 / 缺页告警红 / 空闲绿）。

<p align="center">
  <img src="reports/screenshots/ossim_8_esp32_spawn_pid6.png" width="48%" alt="ESP32 物理按键注入进程 PID 6" />
  <img src="reports/screenshots/ss_esp32.png" width="49%" alt="ESP32-S3 外设实时双向控制台" />
</p>

---

## 3. 实验 1–8 全覆盖与三机异构底层实证（答辩第三部分）

### 3.1 「OS 实验室」专题应用文件夹
桌面以 macOS 磨砂文件夹统一收纳全部 7 个 408 / 课程专题实验 App（不凌乱，点开即用），完整覆盖实验 1～8：
- **实验 1**：进程七状态模型与 512MB 物理内存挂起/激活（`os_proc_states`）
- **实验 2 / 3**：无锁竞态 vs Mutex 互斥、生产者-消费者 / 哲学家就餐 PV 同步（`os_pv_sync`）
- **实验 4**：MLFQ / EDF / LLF 对比与优先级倒置 PIP 继承（H 阻塞 `8 ticks → 3 ticks`）（`os_rt_sched`）
- **实验 5**：银行家算法安全序列与资源分配预演（`os_banker`）
- **实验 6 / 7**：连续分区（FF/NF/BF/WF）与 TLB 容量扫描 / EAT 有效访问时间曲线（`os_mem_408`）
- **实验 8**：OPT / FIFO / LRU / Clock 置换与 **FIFO Belady 异常实证**（3 帧 9 次 vs 4 帧 10 次）（`os_page_replace`）
- **拓展**：磁盘调度（FCFS / SSTF / SCAN / C-SCAN）与索引节点（`os_disk_fs`）

### 3.2 「运维终端」三机底层观测 + 零依赖纯命令行 ANSI 动画
- 真实 PTY / SSH WebSocket 终端（[webos/plugins/web_terminal/](webos/plugins/web_terminal/)），**随当前连接主机自动切换专属 OS 底层预设指令**：
  - **Mac mini**：`vm_stat`（真实虚存页统计）、`ps` PCB 优先级状态、以及零第三方依赖的 [os_cli_demo.py](os_cli_demo.py)（支持全部 8 个实验的纯终端无闪烁 ANSI 彩色动画）；
  - **玩客云 (.158)**：`/mnt/data/os_sim_swap.img` Swap 核验、`/proc/stat` 上下文切换与硬中断、VSZ/RSS 进程内存、VFS 挂载与 Docker Namespace；
  - **Cudy TR1200 (.150)**：专为无 Python 环境的 OpenWrt MIPS 编写的纯 BusyBox Shell 实时内核脉搏动画 [io_device/router_os_demo.sh](io_device/router_os_demo.sh)（实时采样 `/proc/meminfo`、`/proc/interrupts`、IRQ/s、ctxt/s 与 Slab），以及 `/sys/class/leds/white:status/trigger` 物理控灯。

<p align="center">
  <img src="reports/screenshots/ss_folder_modal.png" width="48%" alt="OS 实验室应用文件夹" />
  <img src="reports/screenshots/ss_terminal.png" width="49%" alt="三机运维终端" />
</p>

---

## 4. 微内核热插拔插件生态与工程落地（答辩第四部分）

所有外围服务均以 `webos/plugins/<id>/` 独立目录存在（包含 `manifest.json`、前端页与可选 FastAPI `plugin.py` 路由），宿主启动时自动扫描挂载，真正做到**解耦、容错、可长期日常使用**：

- **打印中心（`print_center`）**：直连实验室 **Fuji Xerox DocuPrint P228 db**（CUPS IPPS 协议），支持 PDF/图片/中文文本（Pillow 苹方矢量渲染防乱码）上传打印及从玩客云云盘选打，实时展示 CUPS SPOOLing 排队队列并可勾选同步注入 MY-Kernel `OUTPUT printer` 作业。
- **文件云盘（内置 Finder 风格）**：直连玩客云 128G 硬盘，支持拖拽上传、搜索、分类筛选、列表/网格双视图与音视频在线 QuickLook 预览。
- **应用市场（`docker_store`）**：通过 SSH 远程管理玩客云 ARMv7 Docker 容器（OpenList、Gopeed、OpenSpeedTest、Uptime Kuma、Nginx 静态托管）。
- **Muyok AI（`ai_agent`）**：接入外部大模型 + 本地可热编辑的 [AGENT.md](AGENT.md) 知识库 + **真实本地 Tool Calling**（支持自然语言巡检集群、触发 MY-Kernel 算法对比、控制 ESP32 RGB 灯与 TR1200 路由灯）。
- **个人应用托管与桌面自由整理**：通过玩客云 `nginx:alpine` + MuyokOS 内置反向代理穿透校园网，无缝集成**个人主页**、**软工冲刺（418 题）**、**软工背题卡片**、**金牛湖 3D 校园地图**以及日常工具（剪贴板、番茄专注、手机快传、服务导航）；桌面支持**拖拽图标叠放新建文件夹、重命名与移出整理**。

<p align="center">
  <img src="reports/screenshots/ss_docker.png" width="48%" alt="玩客云 Docker 应用市场" />
  <img src="reports/screenshots/ss_ai_agent.png" width="49%" alt="Muyok AI 系统级 Agent" />
</p>

---

## 5. 研发过程中的关键思考与踩坑复盘

1. **为什么借鉴微内核思想，而不把所有功能写进一个单体脚本？**  
   多台硬件分布在不同网段，任意外设（如 ESP32 拔线、玩客云休眠、路由器重启）都可能出现瞬时不可达。通过将核心调度/鉴权与外设插件彻底解耦，并采用独立 HTTP/WebSocket/SFTP/SSH 通道通信，实现了**单点故障隔离**，同时让后续新增应用（如打印中心、3D 地图）无需改动一行核心代码。
2. **为什么坚持用玩客云 128G 做真实 Swap，而不是用本地文件敷衍？**  
   虚拟内存最核心的工程代价在于**跨介质 I/O 延迟**（内存 ns 级 vs 外存/网络 ms 级）。将脏页通过 SFTP 真实落盘到玩客云后，在“抖动（Thrashing）”负载下能直观感受到缺页导致的吞吐骤降，对课本“工作集与局部性原理”有了切身体会。
3. **ARMv7 1GB 内存约束下的容器选型权衡**  
   玩客云为 32 位 ARMv7 架构且仅有 1GB 内存（CasaOS 已占用 80 端口与 ~700MB 内存）。实测 `nginx-proxy-manager` 既不兼容 `linux/arm/v7` 又易 OOM，最终改用仅 ~40MB 的官方 `nginx:alpine` 映射 `:8090`，并在 MuyokOS 侧增加内置反向代理，既省内存又免去了在母路由反复开新端口转发的安全隐患。
4. **单 Worker 异步自死锁与本地化解析踩坑**  
   - `ai_agent` 最初用 `async def` 同步请求自身 `127.0.0.1:8088` 触发了单进程 uvicorn 事件循环自死锁，改为同步路由交由线程池执行后彻底解决；
   - macOS 中文环境下 `lpstat` 即使设 `LC_ALL=C` 仍输出中文状态文案，通过中英双正则解析并配合 Pillow 矢量渲染，解决了中文文本直打乱码与打印机识别问题。

---

## 6. 快速启动与自动化验收

```bash
# 1. 启动 MY-Kernel 内核 (:8000 / IRQ :9001)
OS_SIM_ROUTER_HOST=192.168.1.150 OS_SIM_SWAP_HOST=192.168.1.158 \
  .venv/bin/uvicorn kernel.main:app --host 0.0.0.0 --port 8000

# 2. 启动 MuyokOS 个人桌面 (:8088)
OS_SIM_ROUTER_HOST=192.168.1.150 OS_SIM_SWAP_HOST=192.168.1.158 \
  .venv/bin/uvicorn webos.app:app --host 0.0.0.0 --port 8088 --no-access-log

# 3. 启动 ESP32-S3 串口热插拔桥接（Mac 或教室 Windows）
python3 esp32/win_bridge.py http://10.44.95.85:8088

# 4. 运行纯命令行 8 大实验 ANSI 动画（零第三方依赖）
python3 os_cli_demo.py

# 5. 运行端到端自动化测试
PYTHONPATH=. .venv/bin/pytest -v
```

<p align="center">
  <img src="reports/screenshots/term_pytest.png" width="76%" alt="pytest 8/8 自动化测试通过" />
</p>

---

## 7. 仓库目录结构

```text
.
├── kernel/                 # MY-Kernel 白盒仿真内核（调度、页表/TLB、Swap、文件系统、中断）
├── webos/                  # MuyokOS 微内核宿主（auth.py 鉴权、桌面交互、内置云盘/路由/监控）
│   └── plugins/            # 16 个热插拔插件（OS 实验室×7、打印中心、AI Agent、Docker、终端等）
├── esp32/                  # ESP32-S3-WROOM-1 固件与 Windows/Mac 串口热插拔桥接脚本
├── io_device/              # 外部硬件脚本与 TR1200 OpenWrt MIPS 纯 Shell 内核动画
├── os_cli_demo.py          # 零依赖纯命令行 8 大实验 ANSI 彩色动画演示器
├── tests/                  # pytest 端到端自动化验收测试（8 passed）
├── reports/                # 课程实践总报告 + 实验 1~8 完整 Word 报告与实机截图
└── AGENT.md                # Muyok AI 系统级知识库与答辩设定
```
