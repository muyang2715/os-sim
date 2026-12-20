r"""
Rebuild NUIST Operating Systems Lab Reports 1–8 ("守正出奇" + Zero AI-Template Feel):
- Eliminates rigid identical table counts across reports: each lab keeps ONLY 1–2 genuinely
  high-value core tables (different row/column structures per lab); repetitive boilerplate
  tables (function lists, generic troubleshooting tables) are replaced with natural prose.
- Eliminates ALL crude hand-drawn matplotlib diagrams (reports/charts/exp*.png): uses authentic
  textbook / CSDN / Wikipedia classic OS reference diagrams (reports/ref_diagrams/) alongside
  real MuyokOS 3-host Web Terminal CLI screenshots (webterm_exp1..8.png) and real MuyokOS
  "OS 实验室" interactive web app screenshots (lab_exp1..8.png).
- Maintains strict academic B&W three-line tables (zero shading, pure black #000000, 宋体小四 + TNR).
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image

import reports.generate_all_docx as legacy

ROOT = Path(__file__).resolve().parent.parent
SS_DIR = ROOT / "reports" / "screenshots"
REF_DIR = ROOT / "reports" / "ref_diagrams"
DOCX_DIR = ROOT / "reports" / "docx"
BLACK = RGBColor(0x00, 0x00, 0x00)

# Per-lab configuration: authentic reference diagram (from textbook/CSDN/Wiki),
# real Web Terminal CLI screenshot, real OS Lab interactive screenshot, and which tables to include
# so each report has organic, content-driven structure rather than identical AI boilerplate.
LAB_PROFILE = {
    1: {
        "ref_img": (REF_DIR / "exp1_designed_states.png", "自行设计的含挂起状态进程七状态转换图（标注全部 13 条合法迁移与触发条件）", 14.0),
        "webterm": SS_DIR / "webterm_exp1.png",
        "lab_img": SS_DIR / "lab_exp1.png",
        "lab_img_b": (SS_DIR / "lab_exp1_b.png", "「进程七状态」模拟内存恢复（激活换入）与进程终止后的状态分布截图", "对比前一幅内存紧张挂起截图可见，当 P2 执行终止释放 192MB 物理内存后，点击「模拟内存恢复（激活换入）」即自动将外存中处于静止就绪态的进程换入主存激活，物理内存水位重新回落至安全区间，完整闭环验证了中级调度（内存对换）的动态调节能力。"),
        "app_name": "os_proc_states（进程七状态）",
        "keep_ds_table": False,
        "innov_desc": "在完成常规命令行模拟后，将实验一进一步图形化为 MuyokOS「OS 实验室」中的交互式应用 os_proc_states。界面顶部实时展示 512MB 物理内存水位条，新建进程自动按剩余内存判定进入活动就绪或静止就绪；中部绘制七状态流转图并动态高亮最近一次跃迁边；支持一键触发「模拟内存紧张（挂起换出）」与「模拟内存恢复（激活换入）」，底部同步刷新 PCB 状态表与转换日志。",
        "pseudo": (
            "function create_process(name, mem_need):\n"
            "    pcb = PCB(pid=next_pid++, name=name, mem=mem_need, state=NEW)\n"
            "    if used_mem() + mem_need <= MEM_LIMIT (512MB):\n"
            "        transition(pcb, READY_ACTIVE)    // 内存充足，直接入活动就绪队列\n"
            "    else:\n"
            "        transition(pcb, READY_SUSPEND)   // 超出物理上限，直接挂起至外存 Swap\n\n"
            "function suspend_under_pressure():\n"
            "    优先遍历 BLOCKED_ACTIVE 队列换出至 BLOCKED_SUSPEND；\n"
            "    若水位仍高于阈值，再按低优先级顺序将 READY_ACTIVE 换出至 READY_SUSPEND。"
        ),
        "complexity": "状态合法性查表校验为 O(1)，新建与单次状态迁移为 O(1)；内存紧张触发挂起扫描与恢复激活扫描的时间复杂度均为 O(N)（N 为系统活跃进程数），空间复杂度 O(N)。通过严格限制合法状态迁移边集合，可从根源杜绝「阻塞态直接跳执行态」等非法跃迁。",
        "extra_analysis": [
            "挂起状态对系统性能的双重影响：引入挂起态（中级调度/Swapping）后，操作系统可在物理内存紧张时将长期等待慢速 I/O 的活动阻塞进程换出至外存对换区，从而腾出宝贵页框供高优先级活跃进程运行，显著提高多道程序度与 CPU 利用率；但另一方面，若内存过度超卖导致活跃工作集频繁在主存与外存间换入换出，就会引发严重的磁盘 I/O 抖动（Thrashing），反使有效吞吐量急剧下跌。因此现代内核（如 Linux kswapd 与 OOM Killer）均采用高低双水位阈值控制换出节奏。",
            "实际操作系统中的典型挂起应用场景：第一，多道批处理与分时服务器内存超售时，由中级调度器将休眠后台服务换出至 Swap 分区或 zram；第二，移动终端（iOS/Android）与桌面系统（macOS App Nap）为节省电量与内存，会将退居后台且无前台交互的应用冻结挂起；第三，调试器（gdb）命中断点或用户按下 Ctrl+Z（SIGTSTP）主动挂起前台作业，待输入 fg/bg 时再触发激活恢复。",
        ],
    },
    2: {
        "ref_img": (REF_DIR / "exp2_dag.png", "并发进程前驱图与循环依赖对比示意图（引自 CSDN 操作系统教材图解）", 12.2),
        "webterm": SS_DIR / "webterm_exp2.png",
        "lab_img": SS_DIR / "lab_exp2.png",
        "lab_img_b": (SS_DIR / "lab_exp2_b.png", "「PV 同步大题」前驱图（DAG）点击解锁与偏序信号量同步实景截图", "在无锁竞态与互斥锁对照之外，通过前驱图（DAG）交互面板可以逐节点验证「每条有向边配置一个初值为 0 的同步信号量、前驱完成后 V、后继执行前 P」的通用建模法则，任何试图越过未完成前驱节点的非法执行都会被阻塞拦截。"),
        "app_name": "os_pv_sync（无锁竞态 vs Mutex 互斥）",
        "keep_ds_table": False,
        "innov_desc": "在完成常规多线程命令行实验的基础上，在 MuyokOS「OS 实验室」的 os_pv_sync 插件中扩展了「无锁竞态 vs Mutex 互斥」对照面板。一键触发 5 线程并发各累加 1000 次，左侧实时捕捉非原子读-改-写交错覆盖丢写现场与丢写率，右侧展示 Mutex 互斥锁保护下严格 5000/5000 零丢失的原子一致性。",
        "pseudo": (
            "// 共享计数器临界区保护（Mutex 互斥）\n"
            "worker_thread(rounds=1000):\n"
            "    for i in 1..rounds:\n"
            "        P(mutex)          // 进入区：原子获取互斥锁\n"
            "        tmp = counter     // 临界区：LOAD -> ADD -> STORE\n"
            "        counter = tmp + 1\n"
            "        V(mutex)          // 退出区：释放锁并唤醒等待队列\n\n"
            "// 有向无环图 (DAG) 通用前驱同步规则\n"
            "对每条有向边 (u -> v) 设信号量 S_uv = 0：\n"
            "    节点 u 结束时执行 V(S_uv)；节点 v 启动前执行 P(S_uv)。"
        ),
        "complexity": "单次互斥加锁/解锁操作在无竞争快路径（Fast Path，如 Linux Futex 原子 CAS）下时间复杂度为 O(1)；DAG 前驱同步需为 E 条依赖边维护 E 个初值为 0 的信号量，总同步操作次数严格为 2E（每条边 1 次 V 与 1 次 P），空间复杂度 O(V + E)。",
        "extra_analysis": [
            "非原子操作丢写机理剖析：高级语言中的单行语句 counter += 1 在汇编层面实际拆分为 LOAD（内存读入寄存器）、ADD（寄存器自增）与 STORE（写回内存）三条独立指令。当 5 个线程无锁并发执行时，若线程 T1 完成 LOAD 读到 100 后被时钟中断切走，线程 T2 期间将 counter 累加至 105，随后 T1 恢复执行 STORE 写回 101，便一次性抹掉了 5 次合法更新。实验实测无锁丢写率常达 30%~70%，充分印证了互斥同步的必要性。",
            "锁粒度与性能的工程权衡：加锁虽然保证了 100% 原子一致性，但也引入了临界区串行化与线程上下文切换开销。在真实高并发系统（如 Linux 内核统计计数或 Redis/MySQL）中，工程上通常采用细粒度分段锁、CPU 硬件原子指令（x86 LOCK XADD / ARM LDXR-STXR）或 Per-CPU 本地计数器汇总来替代粗粒度全局互斥锁。",
        ],
    },
    3: {
        "ref_img": (REF_DIR / "exp3_dp.png", "经典哲学家进餐问题圆桌资源竞争示意图（引自 Wikimedia Commons）", 8.6),
        "webterm": SS_DIR / "webterm_exp3.png",
        "lab_img": SS_DIR / "lab_exp3.png",
        "lab_img_b": (SS_DIR / "lab_exp3_b.png", "「PV 同步大题」哲学家进餐圆桌防死锁（奇偶破环与资源限制）实景截图", "除生产者-消费者循环缓冲与颠倒 P 操作死锁复现外，哲学家进餐视图直观展示了 5 名哲学家对 5 支筷子的环形竞争，通过对比「朴素全拿左筷死锁」与「奇偶分序破环 / 最多 4 人同时拿筷」，验证了破坏死锁四大必要条件中「循环等待」的有效性。"),
        "app_name": "os_pv_sync（经典同步问题可视化套件）",
        "keep_ds_table": True,
        "innov_desc": "将常规命令行验证的生产者-消费者、读者-写者与哲学家进餐三大经典同步问题，统一沉淀为 MuyokOS「OS 实验室」交互式教学套件 os_pv_sync。支持实时观察信号量数值变化、环形缓冲槽指针移动、单步触发颠倒 P 操作诱发死锁的经典错题演示，并内置 408 历年 PV 真题填空自测。",
        "pseudo": (
            "// 生产者-消费者（必须先同步 P，后互斥 P！）\n"
            "Producer:  P(empty); P(mutex); put(item); V(mutex); V(full);\n"
            "Consumer:  P(full);  P(mutex); get(item); V(mutex); V(empty);\n\n"
            "// 读写公平法（引入排队信号量 rw_queue 阻断新读者插队）\n"
            "Reader: P(rw_queue); P(r_mutex); if(++rc==1) P(rw); V(r_mutex); V(rw_queue); read(); ...\n"
            "Writer: P(rw_queue); P(rw); write(); V(rw); V(rw_queue);"
        ),
        "complexity": "生产者-消费者循环缓冲区通过 (in + 1) % N 指针实现 O(1) 存取，空间复杂度 O(N)；读写者问题仅需 O(1) 计数变量与 3 个信号量即可实现多读并发与写者独占；哲学家进餐奇偶分序法无需额外全局串行锁，最大并发进餐数可达 floor(N/2)。",
        "extra_analysis": [
            "为何同步 P 与互斥 P 顺序绝不可颠倒：若生产者先执行 P(mutex) 再执行 P(empty)，当缓冲区已满（empty=0）时，生产者持有 mutex 锁不放并在 P(empty) 上永久阻塞；此时消费者虽想取出数据释放空位，却在入口 P(mutex) 上被阻塞，双方形成典型的「请求与保持 + 循环等待」死锁。而 V 操作不会引起阻塞，因此 V(mutex) 与 V(full) 互换不会导致死锁，但先释放互斥锁 V(mutex) 可缩短临界区持有时间。",
            "读者优先导致写者饥饿的消除：在基础读者-写者模型中，只要临界区内始终有至少 1 个读者，新到达的读者即可源源不断绕过 rw 锁直接进入，导致等待中的写者无限期饥饿。引入公平排队信号量 rw_queue=1 后，一旦有写者到达并在 rw_queue 上排队，后续新读者会被挡在 rw_queue 之外，待当前已在室内的读者全部退出后写者立即获得独占权，兼顾并发度与公平性。",
        ],
    },
    4: {
        "ref_img": (REF_DIR / "exp4_pip.png", "实时调度中的优先级倒置现象时序示意图（引自 Wikimedia Commons）", 12.0),
        "webterm": SS_DIR / "webterm_exp4.png",
        "lab_img": SS_DIR / "lab_exp4.png",
        "lab_img_b": (SS_DIR / "lab_exp4_b.png", "「实时调度与 PIP」MLFQ / EDF / LLF 三算法调度甘特图与截止期满足率对比截图", "与优先级倒置 PIP 动画相辅相成，标签一支持在线编辑任意任务到达时间、运行时间与截止期，一键同台输出 MLFQ、EDF 与 LLF 三种调度器的甘特图、平均周转时间、响应时间与截止期满足率，清晰呈现实时算法在紧迫截止期下的抢占优势。"),
        "app_name": "os_rt_sched（实时调度与优先级继承 PIP）",
        "keep_ds_table": False,
        "innov_desc": "在常规命令行调度基准测试之外，独立构建了 MuyokOS「OS 实验室」交互式插件 os_rt_sched。标签一支持在线编辑任务表并一键生成 MLFQ/EDF/LLF 三算法甘特图与截止期满足率对比；标签二提供逐 Tick 动画同屏对比无保护（高优任务 H 阻塞 8 ticks）与开启优先级继承 PIP（高亮 L 临时继承 H 优先级区间，H 阻塞降至 3 ticks，缩短 62.5%）。",
        "pseudo": (
            "// EDF (最早截止期优先) 与 LLF (最低松弛度优先) 择优准则\n"
            "EDF:  pick argmin_{t in Ready} (t.deadline)\n"
            "LLF:  pick argmin_{t in Ready} (t.deadline - now - t.remaining)\n\n"
            "// 优先级继承协议 (PIP) 核心触发逻辑\n"
            "on_lock_blocked(high_task H, lock R):\n"
            "    owner L = R.holder\n"
            "    if L.effective_prio < H.effective_prio:\n"
            "        L.effective_prio = H.effective_prio  // L 临时继承 H 优先级，阻断中优 M 抢占\n"
            "on_lock_release(owner L, lock R):\n"
            "    L.effective_prio = L.base_prio           // 释放锁后立即恢复原始优先级"
        ),
        "complexity": "MLFQ 使用固定 K=3 级 FIFO 队列，入队与调度选择均为 O(1)；EDF/LLF 在采用最小堆维护就绪队列时单次择优为 O(log N)，但 LLF 在多个任务松弛度同时归零或交替最小时会触发频繁的上下文切换抖动，工程开销高于 EDF。",
        "extra_analysis": [
            "EDF 与 LLF 的调度可行性与切换开销对比：在单处理器可抢占周期实时任务集中，只要总 CPU 利用率 U = Σ(Ci/Ti) <= 1，EDF 与 LLF 在理论上均能保证 100% 满足全部截止期（优于静态优先级 RMS 的 ln2 ≈ 69.3% 上界）。但实测甘特图清晰反映出 LLF 容易在多个松弛度相等的任务间逐 Tick 乒乓切换，而 EDF 仅在有更早截止期新任务到达时才抢占，上下文切换次数更少、缓存局部性更好。",
            "优先级倒置的工程危害与 PIP/PCP 防护：著名的 1997 年火星探路者号（Mars Pathfinder）频繁系统重启故障正是源于无界优先级倒置。本实验实测无保护时中优任务 M 抢占持锁低优任务 L，使高优任务 H 被迫阻塞 8 个 Tick；开启 PIP 后，L 在 t=1~3 临时继承 H 优先级迅速跑完临界区放锁，H 阻塞缩短至 3 个 Tick（降幅 62.5%），彻底消除中优任务的无界干扰。",
        ],
    },
    5: {
        "ref_img": None,
        "webterm": SS_DIR / "webterm_exp5.png",
        "lab_img": SS_DIR / "lab_exp5.png",
        "lab_img_b": (SS_DIR / "lab_exp5_b.png", "「银行家算法」动态资源请求试探、安全性序列演化与回滚检验实景截图", "在初始安全状态校验的基础上，发起高风险动态资源请求试探后，界面实时展示 4 步检验过程、Work 向量累加轨迹与安全序列结果；若试探状态无法使所有进程 Finish=True，系统立即判定不安全并撤销试探分配，确保系统永不踏入死锁陷阱。"),
        "app_name": "os_banker（银行家算法可视化实验室）",
        "keep_ds_table": True,
        "innov_desc": "将常规命令行银行家安全性检测进一步升级为 MuyokOS「OS 实验室」中的交互式可视化插件 os_banker。支持动态编辑进程资源请求矩阵、分步播放安全性序列搜索动画、高亮展示 Work 向量累加演化过程，并在试探分配进入不安全状态时即时触发回滚告警。",
        "pseudo": (
            "function request_resources(pid i, Req):\n"
            "    if Req > Need[i]: return ERROR (超过声明最大需求)\n"
            "    if Req > Available: return WAIT (当前可用资源不足)\n"
            "    // 试探性分配\n"
            "    Available -= Req; Allocation[i] += Req; Need[i] -= Req\n"
            "    if is_safe(Available, Allocation, Need):\n"
            "        return GRANTED\n"
            "    else:\n"
            "        // 状态不安全，原子回滚\n"
            "        Available += Req; Allocation[i] -= Req; Need[i] += Req\n"
            "        return DENIED_UNSAFE"
        ),
        "complexity": "设系统有 n 个并发进程与 m 类可复用资源，安全性检查算法每轮最多扫描 n 个未完成进程、每个进程做 m 维向量比较，至多进行 n 轮，因此最坏时间复杂度为 O(m * n^2)，维护 Max/Allocation/Need 矩阵的空间复杂度为 O(m * n)。",
        "extra_analysis": [
            "安全状态、不安全状态与死锁的严格逻辑边界：安全状态一定不会发生死锁，因为系统至少存在一条可执行到底的安全序列；但处于不安全状态并不等同于立刻死锁，它仅意味着「系统已丧失避免死锁的主动权」，一旦后续进程按最坏情况同时申领剩余最大需求就会陷入死锁。银行家算法的本质是通过保守拒绝一切导致不安全状态的请求，将系统永久约束在安全子空间内。",
            "为何通用商业操作系统很少直接采用银行家算法：第一，银行家算法要求每个进程在启动前必须准确声明整个生命周期对所有资源的最大需求量 Max，而现实通用程序（如浏览器、数据库）的资源申请是高度动态不可预知的；第二，O(m * n^2) 的全局检查开销在数千进程并发的场景下延迟过高。因此 Linux/Windows 多采用「死锁预防（如按锁地址序加锁）」或「鸵鸟策略 + 看门狗/数据库等待图死锁检测」。",
        ],
    },
    6: {
        "ref_img": None,
        "webterm": SS_DIR / "webterm_exp6.png",
        "lab_img": SS_DIR / "lab_exp6.png",
        "lab_img_b": (SS_DIR / "lab_exp6_b.png", "「内存与页表」动态分区 BF（最佳适应）多次分配后的外部碎片演化对比截图", "与循环首次适应（NF）将分配负载均匀分散至高地址区不同，最佳适应（BF）每次挑选容量最接近请求大小的最小空闲块，虽然保留了高地址大块连续空间，却在低中地址留下了大量难以再次利用的微小外部碎片，直观印证了 408 教材中「FF 综合性能最优、BF 易产微小碎片」的经典结论。"),
        "app_name": "os_mem_408（动态分区 FF/NF/BF/WF 碎片可视化）",
        "keep_ds_table": False,
        "innov_desc": "在常规命令行仿真之后，借助 MuyokOS「OS 实验室」的 os_mem_408 插件动态分区标签页，将 512KB 连续物理内存以比例色块直观呈现。支持在 FF（首次适应）、NF（循环首次适应）、BF（最佳适应）与 WF（最坏适应）四种策略间随时切换分配，点击任意已占区块即可一键释放并观察相邻空闲分区自动合并过程。",
        "pseudo": (
            "// 四种动态分区分配核心选择策略（空闲区列表按地址递增维护）\n"
            "FF (First Fit):  从低地址 0 顺序查找第一个 size >= req 的空闲块\n"
            "NF (Next Fit):   从上次分配结束指针 cursor 环形查找第一个 size >= req 的空闲块\n"
            "BF (Best Fit):   在所有满足 size >= req 的空闲块中选 argmin(size)\n"
            "WF (Worst Fit):  在所有满足 size >= req 的空闲块中选 argmax(size)\n\n"
            "// 内存释放与四类相邻合并\n"
            "释放区间 [start, end] 后，检查左右相邻分区：若均空闲则三合一，单侧空闲则二合一。"
        ),
        "complexity": "设当前空闲分区链表长度为 k，四种算法单次查找的最坏时间复杂度均为 O(k)；其中 FF 与 NF 平均查找长度远小于需遍历全局的 BF/WF（若 BF/WF 按容量维护红黑树或平衡堆可降至 O(log k)，但释放合并时需同步维护地址序索引）。",
        "extra_analysis": [
            "四种连续分配策略的碎片特征量化对比：FF 倾向于将小碎片聚集在低地址端、自然保留高地址大空闲块，综合吞吐量与大作业成功率最高；NF 通过环形指针避免每次重复扫描低地址碎片，加快查找速度，但往往提前切碎高地址大空闲区；BF 留下最多极小外部碎片；WF 虽减少微小碎片，却迅速消耗最大连续空闲块，导致后续大作业频繁分配失败。",
            "外部碎片消除与现代内核内存分配器演进：连续分配虽可通过「内存紧缩（Compaction）」搬移已占分区合并碎片，但需要硬件重定位寄存器支持且内存拷贝开销极大。现代 Linux 内核因此采用分层机制：页框级用伙伴系统（Buddy Allocator）按 2^k 页快速分裂与 O(1) 合并，小对象级用 Slab/SLUB 分配器按固定对象大小缓存，兼顾零外碎片与纳秒级分配。",
        ],
    },
    7: {
        "ref_img": (REF_DIR / "exp7_tlb.png", "虚拟页数组访问的空间局部性与 TLB 命中原理示意图（引自博客园 OSTEP 图解）", 9.6),
        "webterm": SS_DIR / "webterm_exp7.png",
        "lab_img": SS_DIR / "lab_exp7.png",
        "lab_img_b": (SS_DIR / "lab_exp7_b.png", "「内存与页表」32 位虚拟地址二级页表二进制拆位与三次访存推导截图", "与 TLB 容量扫描双轴 EAT 曲线相互印证，标签一完整拆解 32 位虚拟地址为 10 位页目录号 PDX、10 位二级页表号 PTX 与 12 位页内偏移 Offset，并逐步列出无 TLB 时查页目录、查二级页表与访问目标数据共三次主存访存的精确物理地址公式。"),
        "app_name": "os_mem_408（二级页表拆分与 TLB 容量扫描）",
        "keep_ds_table": True,
        "innov_desc": "在常规离散页式内存管理实验基础上，在 MuyokOS「OS 实验室」的 os_mem_408 插件中配套实现了 32 位虚拟地址二级页表位拆分计算器与「TLB 容量扫描与 EAT 曲线」双轴可视化工具。支持动态调整 TLB 查找耗时与主存访问耗时，实时扫描 TLB=0/2/4/8/16 项的命中率、有效访问时间（EAT）与相对无 TLB 加速比。",
        "pseudo": (
            "function translate_va(va):\n"
            "    vpn = va >> OFFSET_BITS;  offset = va & ((1 << OFFSET_BITS) - 1)\n"
            "    if vpn in TLB:\n"
            "        pfn = TLB.lookup_and_touch_lru(vpn)   // 仅 1 次主存访存，耗时 t_tlb + t_mem\n"
            "    else:\n"
            "        pde = MEM[CR3 + pdx(vpn) * 4]         // 查一级页目录\n"
            "        pte = MEM[pde.base + ptx(vpn) * 4]    // 查二级页表\n"
            "        TLB.insert_lru(vpn, pte.pfn)          // 回填快表\n"
            "        pfn = pte.pfn\n"
            "    return (pfn << OFFSET_BITS) | offset"
        ),
        "complexity": "TLB 在硬件上由高速相联存储器（CAM）并行比对实现 O(1) 纳秒级查找；多级页表将 32 位系统原本必须连续占用的 4MB 单级页表按需离散化，进程仅需常驻 4KB 页目录与实际用到的少量二级页表，大幅节约内核内存空间，代价是 TLB 未命中时访存次数随页表级数线性增加。",
        "extra_analysis": [
            "TLB 容量拐点与有效访问时间（EAT）敏感性分析：由 EAT = h*(t_tlb + t_mem) + (1-h)*(t_tlb + 2*t_mem)（二级页表未命中则为 3*t_mem）可知，当 TLB 容量小于程序热点工作集页数时，命中率极低、EAT 居高不下；一旦 TLB 容量跨过工作集拐点（如 80/20 热点访存下 TLB=4 项），命中率骤升至 80% 以上，EAT 从无 TLB 的 200ns 断崖式下降至 120ns 左右，加速比达 1.6×~1.8×，继续扩大 TLB 容量则进入边际收益递减区。",
            "进程切换与 PCID/ASID 硬件优化：传统架构在进程上下文切换修改 CR3 寄存器时必须清空整个 TLB（防止新进程误命中旧进程的虚拟页映射），导致切换后短期内出现大量 TLB 冷启动未命中。现代 x86-64（PCID）与 ARM64（ASID）通过在每条 TLB 表项中附加进程地址空间标识符，实现了多进程共享 TLB 而无需全量冲刷。",
        ],
    },
    8: {
        "ref_img": None,
        "webterm": SS_DIR / "webterm_exp8.png",
        "lab_img": SS_DIR / "lab_exp8.png",
        "lab_img_b": (SS_DIR / "lab_exp8_b.png", "「页面置换与 Belady」局部性工作集序列下 OPT/FIFO/LRU/Clock 对比实景截图", "与 Belady 异常对抗序列形成鲜明对照，在具有强局部性的工作集序列（7,0,1,2,0,3,0,4,2,3,0,3,2,1,2,0,1,7,0,1）下，3~6 帧四条缺页率曲线均平滑单调下降，且 Clock 近似算法与 LRU 几乎贴近理论最优下界 OPT，展现出优异的工程性价比。"),
        "app_name": "os_page_replace（页面置换与 Belady 异常复现）",
        "keep_ds_table": False,
        "innov_desc": "在常规命令行页面置换对比的基础上，在 MuyokOS「OS 实验室」中研发了专题交互插件 os_page_replace。支持自定义页面访问序列与 3~6 物理帧数，同屏对比 OPT、FIFO、LRU 与 Clock 四种算法的缺页次数、置换次数与 3~6 帧缺页率折线图，并提供「一键复现 FIFO Belady 异常」按钮，直观呈现 FIFO 3 帧缺页 9 次增至 4 帧 10 次的反常现象及栈算法 LRU（10 次降至 8 次）的免疫对照。",
        "pseudo": (
            "// 改进型 Clock（二次机会）置换扫描核心循环\n"
            "function clock_evict():\n"
            "    loop:\n"
            "        // 第 1/3 轮：优先寻找 (R=0, D=0) 既未访问又干净的页，直接零 I/O 淘汰\n"
            "        // 第 2/4 轮：寻找 (R=0, D=1) 脏页，同时将扫过的页访问位 R 置 0\n"
            "        if frame[hand].R == 0:\n"
            "            victim = hand; hand = (hand + 1) % CAP; return victim\n"
            "        frame[hand].R = 0\n"
            "        hand = (hand + 1) % CAP"
        ),
        "complexity": "FIFO 与 Clock 仅需环形指针与 1~2 位硬件标志位，单次命中 O(1)、淘汰摊还 O(1)；精确 LRU 在软件实现上需哈希表+双向链表（每次访存均需调整链表，硬件开销过大）；OPT 需预知未来完整访问序列，单次淘汰 O(F*L)，仅作理论下界标尺。",
        "extra_analysis": [
            "FIFO 发生 Belady 异常的数学根源与栈算法包含性质：在序列 1,2,3,4,1,2,5,1,2,3,4,5 上，FIFO 3 帧缺页 9 次而 4 帧反升至 10 次。根本原因在于 FIFO 不满足「包含性质（Inclusion Property）」——即任意时刻分配 k 帧时驻留内存的页面集合 B(t, k) 未必是分配 k+1 帧时页面集合 B(t, k+1) 的子集。相反，OPT 与 LRU 均属于栈算法（Stack Algorithm），严格保证 B(t, k) ⊆ B(t, k+1)，因此物理帧数增加时命中次数单调不减，在数学上永久免疫 Belady 异常。",
            "抖动（Thrashing）防范与工作集模型：当并发进程数过多、每个进程分得的物理帧数低于其当前局部性工作集窗口 W(t, Δ) 大小时，系统将陷入“刚淘汰的页立刻再次缺页”的恶性循环，磁盘 Swap 忙于换入换出而 CPU 利用率骤降。现代内核（如 Linux 双链表 active/inactive LRU 近似 Clock 算法 + 缺页率反馈控制 PFF）通过动态监控各进程缺页率并适时挂起低优进程，将系统稳定维持在无抖动高效区。",
        ],
    },
}


def _clean_text(s: str) -> str:
    s = str(s).replace("✓", "").replace("✔", "").replace("✗", "未通过")
    s = re.sub(r"^\s*【([^】]+)】\s*", r"\1：", s)
    return s.strip()


def _set_run_font(
    run,
    east_asia: str = "宋体",
    ascii_font: str = "Times New Roman",
    size_pt: float = 12.0,
    bold: bool = False,
) -> None:
    run.font.name = ascii_font
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = False
    run.font.color.rgb = BLACK
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:eastAsia"), east_asia)
    rFonts.set(qn("w:cs"), ascii_font)


def _cell_margins(cell, top: int = 80, bottom: int = 80, left: int = 100, right: int = 100) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is not None:
        tcPr.remove(tcMar)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_cell_width_cm(cell, width_cm: float) -> None:
    cell.width = Cm(width_cm)
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = tcPr.find(qn("w:tcW"))
    if tcW is None:
        tcW = OxmlElement("w:tcW")
        tcPr.append(tcW)
    tcW.set(qn("w:w"), str(int(round(width_cm * 567))))
    tcW.set(qn("w:type"), "dxa")


def _apply_three_line_borders(tbl) -> None:
    tblPr = tbl._tbl.tblPr
    for tag in ("w:tblBorders", "w:tblLayout", "w:shd"):
        old = tblPr.find(qn(tag))
        if old is not None:
            tblPr.remove(old)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)

    tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
            '<w:left w:val="none"/>'
            '<w:right w:val="none"/>'
            '<w:insideH w:val="none"/>'
            '<w:insideV w:val="none"/>'
            "</w:tblBorders>"
        )
    )
    for cell in tbl.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        old_b = tcPr.find(qn("w:tcBorders"))
        if old_b is not None:
            tcPr.remove(old_b)
        tcPr.append(
            parse_xml(
                f'<w:tcBorders {nsdecls("w")}>'
                '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                "</w:tcBorders>"
            )
        )


def _auto_col_widths(headers: Sequence[str], rows: Sequence[Sequence[str]], total_cm: float = 14.6) -> List[float]:
    ncols = len(headers)
    weights = []
    for c in range(ncols):
        lens = [len(str(headers[c]))] + [max((len(x) for x in str(r[c]).split("\n")), default=1) for r in rows if c < len(r)]
        avg_len = sum(lens) / max(1, len(lens))
        max_len = max(lens)
        w = max(4.0, min(42.0, 0.55 * avg_len + 0.45 * max_len))
        weights.append(w)
    s = sum(weights) or 1.0
    widths = [round(total_cm * w / s, 2) for w in weights]
    diff = round(total_cm - sum(widths), 2)
    widths[-1] = round(widths[-1] + diff, 2)
    return widths


def _add_page_field(para) -> None:
    r1 = para.add_run("第 ")
    _set_run_font(r1, east_asia="宋体", size_pt=9.0)
    for ftype, instr_txt in (("begin", None), (None, " PAGE "), ("separate", None), ("end", None)):
        r = para.add_run()
        _set_run_font(r, east_asia="宋体", size_pt=9.0)
        if ftype:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), ftype)
            r._r.append(el)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = instr_txt
            r._r.append(el)
    r2 = para.add_run(" 页")
    _set_run_font(r2, east_asia="宋体", size_pt=9.0)


class AcademicLabDoc:
    def __init__(self, title: str, header_text: str):
        self.doc = Document()
        self.sec = self.doc.sections[0]
        self.sec.page_width = Cm(21.0)
        self.sec.page_height = Cm(29.7)
        self.sec.top_margin = Cm(2.5)
        self.sec.bottom_margin = Cm(2.5)
        self.sec.left_margin = Cm(3.2)
        self.sec.right_margin = Cm(3.2)
        self.sec.different_first_page_header_footer = True
        self.fig_idx = 0
        self.tbl_idx = 0

        hdr = self.sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hr = hp.add_run(header_text)
        _set_run_font(hr, east_asia="宋体", size_pt=9.0)
        pPr = hp._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bot = OxmlElement("w:bottom")
        bot.set(qn("w:val"), "single")
        bot.set(qn("w:sz"), "6")
        bot.set(qn("w:space"), "2")
        bot.set(qn("w:color"), "000000")
        pBdr.append(bot)
        pPr.append(pBdr)

        fp = self.sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_page_field(fp)

        normal = self.doc.styles["Normal"]
        normal.font.name = "Times New Roman"
        normal.font.size = Pt(12)
        normal.font.color.rgb = BLACK
        normal._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")

        for lv, sz, sb, sa in ((1, 15.0, 12, 6), (2, 13.0, 8, 4), (3, 12.0, 6, 3)):
            st = self.doc.styles[f"Heading {lv}"]
            st.font.name = "Times New Roman"
            st.font.size = Pt(sz)
            st.font.bold = True
            st.font.color.rgb = BLACK
            st._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
            st.paragraph_format.space_before = Pt(sb)
            st.paragraph_format.space_after = Pt(sa)
            st.paragraph_format.keep_with_next = True

        self._build_nuist_header(title)

    def _build_nuist_header(self, title: str) -> None:
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(10)
        r = p.add_run("南京信息工程大学  实验（实习）报告")
        _set_run_font(r, east_asia="黑体", size_pt=18.0, bold=True)

        p1 = self.doc.add_paragraph()
        p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after = Pt(4)
        p1.paragraph_format.line_spacing = 1.25
        for txt, bold in [
            ("实验(实习)名称 ", True),
            (f" {title} ", False),
            ("   日期 ", True),
            (" 2026年12月 ", False),
            ("   得分 ", True),
            ("      ", False),
            ("   指导教师 ", True),
            ("          ", False),
        ]:
            rr = p1.add_run(txt)
            _set_run_font(rr, east_asia="宋体", size_pt=10.5, bold=bold)
            if not bold:
                rr.underline = True

        p2 = self.doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(6)
        p2.paragraph_format.line_spacing = 1.25
        for txt, bold in [
            ("学院 ", True), ("              ", False),
            ("  专业 ", True), ("            ", False),
            ("  年级 ", True), ("      ", False),
            ("  班次 ", True), ("      ", False),
            ("  姓名 ", True), ("        ", False),
            ("  学号 ", True), ("            ", False),
        ]:
            rr = p2.add_run(txt)
            _set_run_font(rr, east_asia="宋体", size_pt=10.5, bold=bold)
            if not bold:
                rr.underline = True

        pPr = p2._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bot = OxmlElement("w:bottom")
        bot.set(qn("w:val"), "single")
        bot.set(qn("w:sz"), "12")
        bot.set(qn("w:space"), "6")
        bot.set(qn("w:color"), "000000")
        pBdr.append(bot)
        pPr.append(pBdr)

    def h1(self, text: str, new_page: bool = False) -> None:
        if new_page:
            self.doc.add_page_break()
        p = self.doc.add_paragraph(style="Heading 1")
        p.paragraph_format.first_line_indent = Pt(0)
        r = p.add_run(_clean_text(text))
        _set_run_font(r, east_asia="黑体", size_pt=15.0, bold=True)

    def h2(self, text: str) -> None:
        p = self.doc.add_paragraph(style="Heading 2")
        p.paragraph_format.first_line_indent = Pt(0)
        r = p.add_run(_clean_text(text))
        _set_run_font(r, east_asia="黑体", size_pt=13.0, bold=True)

    def p(self, text: str, bold_prefix: str = "", indent: bool = True) -> None:
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.35
        if indent:
            p.paragraph_format.first_line_indent = Pt(24)
        if bold_prefix:
            rb = p.add_run(_clean_text(bold_prefix))
            _set_run_font(rb, east_asia="宋体", size_pt=12.0, bold=True)
        rt = p.add_run(_clean_text(text))
        _set_run_font(rt, east_asia="宋体", size_pt=12.0, bold=False)

    def bullets(self, items: Sequence[str]) -> None:
        for idx, raw in enumerate(items, 1):
            item = _clean_text(raw)
            p = self.doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.35
            p.paragraph_format.first_line_indent = Pt(24)
            if "：" in item[:28]:
                head, rest = item.split("：", 1)
                r1 = p.add_run(f"（{idx}）{head}：")
                _set_run_font(r1, east_asia="宋体", size_pt=12.0, bold=True)
                r2 = p.add_run(rest)
                _set_run_font(r2, east_asia="宋体", size_pt=12.0, bold=False)
            else:
                r = p.add_run(f"（{idx}）{item}")
                _set_run_font(r, east_asia="宋体", size_pt=12.0, bold=False)

    def three_line_table(
        self,
        title: str,
        headers: Sequence[str],
        rows: Sequence[Sequence[str]],
        col_widths_cm: Optional[Sequence[float]] = None,
    ) -> None:
        self.tbl_idx += 1
        cp = self.doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(3)
        cp.paragraph_format.line_spacing = 1.2
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(f"表 {self.tbl_idx}  {_clean_text(title)}")
        _set_run_font(cr, east_asia="黑体", size_pt=10.5, bold=True)

        widths = list(col_widths_cm) if col_widths_cm else _auto_col_widths(headers, rows, 14.6)
        tbl = self.doc.add_table(rows=1 + len(rows), cols=len(headers))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        _apply_three_line_borders(tbl)

        hdr_row = tbl.rows[0]
        trPr0 = hdr_row._tr.get_or_add_trPr()
        trPr0.append(OxmlElement("w:cantSplit"))
        trPr0.append(OxmlElement("w:tblHeader"))
        for ci, htxt in enumerate(headers):
            cell = hdr_row.cells[ci]
            _set_cell_width_cm(cell, widths[ci])
            _cell_margins(cell, 80, 80, 100, 100)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            r = p.add_run(_clean_text(htxt))
            _set_run_font(r, east_asia="宋体", size_pt=9.5, bold=True)

        for ri, row_data in enumerate(rows):
            row = tbl.rows[ri + 1]
            trPr = row._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            for ci, val in enumerate(row_data):
                cell = row.cells[ci]
                _set_cell_width_cm(cell, widths[ci])
                _cell_margins(cell, 80, 80, 100, 100)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                align = WD_ALIGN_PARAGRAPH.CENTER if widths[ci] <= 2.6 else WD_ALIGN_PARAGRAPH.LEFT
                lines = _clean_text(val).split("\n")
                for li, line_txt in enumerate(lines):
                    p = cell.paragraphs[0] if li == 0 else cell.add_paragraph()
                    p.alignment = align
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.15
                    r = p.add_run(line_txt)
                    _set_run_font(r, east_asia="宋体", size_pt=9.0, bold=False)

        sp = self.doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
        sp.paragraph_format.line_spacing = 1.0

    def figure(self, path: Path, caption_body: str, explain: str = "", width_cm: float = 13.8) -> None:
        if not path.is_file():
            return
        self.fig_idx += 1
        with Image.open(path) as im:
            w_px, h_px = im.size
        h_cm = width_cm * (h_px / max(1, w_px))
        if h_cm > 12.8:
            width_cm *= 12.8 / h_cm

        ip = self.doc.add_paragraph()
        ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ip.paragraph_format.space_before = Pt(6)
        ip.paragraph_format.space_after = Pt(2)
        ip.paragraph_format.keep_with_next = True
        ip.add_run().add_picture(str(path), width=Cm(width_cm))

        cp = self.doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(0)
        cp.paragraph_format.space_after = Pt(6)
        cp.paragraph_format.line_spacing = 1.2
        cr = cp.add_run(f"图 {self.fig_idx}  {_clean_text(caption_body)}")
        _set_run_font(cr, east_asia="宋体", size_pt=10.5, bold=False)

        if explain:
            self.p(explain)

    def code_block(self, heading: str, code_text: str) -> None:
        self.h2(heading)
        for line in code_text.splitlines():
            p = self.doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.08
            p.paragraph_format.left_indent = Pt(10)
            clean_line = line.replace("\t", "    ").replace("✓", "[OK]").replace("✔", "[OK]")
            r = p.add_run(clean_line)
            _set_run_font(r, east_asia="宋体", ascii_font="Courier New", size_pt=8.5, bold=False)

    def save(self, filename: str) -> Path:
        out = DOCX_DIR / filename
        self.doc.save(str(out))
        return out


def build_standard_lab(
    filename: str,
    title: str,
    abstract: str,
    purposes: Sequence[str],
    theory_paras: Sequence[str],
    design_paras: Sequence[str],
    ds_headers: Sequence[str],
    ds_rows: Sequence[Sequence[str]],
    arch_chart: Tuple[Path, str] | None,
    test_headers: Sequence[str],
    test_rows: Sequence[Sequence[str]],
    trace_headers: Sequence[str],
    trace_rows: Sequence[Sequence[str]],
    trace_explain: str,
    term_ss: Tuple[Path, str],
    gui_ss: Tuple[Path, str] | None,
    perf_chart: Tuple[Path, str] | None,
    analysis_bullets: Sequence[str],
    deep_discussion: Sequence[str],
    os_mapping: str,
    exam408_tips: Sequence[str],
    code_file: Path,
    out_file: Path,
) -> Tuple[Path, int]:
    m = re.match(r"(\d+)_", filename)
    exp_num = int(m.group(1)) if m else 1
    prof = LAB_PROFILE[exp_num]

    code_text = code_file.read_text(encoding="utf-8")
    out_text = out_file.read_text(encoding="utf-8")

    r = AcademicLabDoc(title, f"南京信息工程大学操作系统实验报告 · {title}")

    # ========== 一、实验目的与基本原理（守正） ==========
    r.h1("一、实验目的与基本原理")
    r.h2("1.1 实验目的")
    r.bullets(purposes)
    r.h2("1.2 核心原理分析")
    for para in theory_paras:
        r.p(para)
    if prof["ref_img"] and prof["ref_img"][0].is_file():
        img_p, img_cap, img_w = prof["ref_img"]
        r.figure(img_p, img_cap, width_cm=img_w)
    if exp_num == 1:
        r.p("对应图 1 所示含挂起状态的进程七状态模型，本设计共定义 13 条合法状态转换边及其触发条件如下：", bold_prefix="状态转换图与全部触发条件设计：")
        r.bullets([
            "创建 -> 活动就绪：系统许可且当前物理内存余量充足（used_mem + req <= 512MB），直接装入主存就绪队列。",
            "创建 -> 静止就绪：系统许可但当前物理内存已满，新进程直接置入外存对换区等待后续激活。",
            "活动就绪 -> 执行：处理器调度器分派（Dispatch）CPU 给高优先级活动就绪进程。",
            "执行 -> 活动就绪：运行进程时间片耗尽或被更高优先级就绪进程抢占。",
            "执行 -> 活动阻塞：运行进程主动发起磁盘/网络 I/O 请求或等待同步信号量。",
            "执行 -> 静止就绪 / 终止：运行进程被系统强制挂起换出至外存，或指令执行完毕正常释放内存退出。",
            "活动阻塞 -> 活动就绪：进程等待的 I/O 事件完成或中断到达，由阻塞态唤醒回主存就绪队列。",
            "活动就绪/活动阻塞 <-> 静止就绪/静止阻塞：内存紧张时触发挂起（换出至外存释放物理页框）；内存恢复充足时触发激活（按优先级换入主存）。",
            "静止阻塞 -> 静止就绪：已挂起在外存的阻塞进程所等待的外部事件完成，状态先转为静止就绪，待内存充足后再激活。",
        ])

    # ========== 二、常规程序设计思路与实现（守正） ==========
    r.h1("二、常规程序设计思路与实现")
    r.h2("2.1 模块划分与核心数据结构")
    for para in design_paras:
        r.p(para)
    if exp_num == 1:
        r.p(
            "程序严格实现指导书要求的全部 8 项核心功能：1) create_process() 创建新进程并按 512MB 水位自动判定入主存或外存；2) display() 格式化输出所有进程 PCB 与内存占用；3) transition() 查表校验 13 条合法迁移边并拒绝非法跃迁；4) simulate_memory_pressure() 模拟内存紧张触发挂起换出；5) simulate_memory_recovery() 模拟内存充足触发激活换入；6~8) interactive_cli() 提供完整命令行交互菜单，支持用户手动输入 PID 与目标状态编号触发状态转换，也可一键选择「6. 自动模拟状态转换序列」完整演示七状态闭环。",
            bold_prefix="指导书 8 项功能逐条实现说明：",
        )

    if prof["keep_ds_table"]:
        r.three_line_table("本实验核心数据结构与规则定义", ds_headers, ds_rows)
    else:
        # Express data structure cleanly in natural prose instead of forcing another table
        items = [f"{_clean_text(row[0])}：{'；'.join(_clean_text(c) for c in row[1:] if str(c).strip())}" for row in ds_rows]
        r.bullets(items)

    # Summarize key functions naturally in prose (no boilerplate function table)
    funcs = legacy._extract_functions(code_text)
    func_names = "、".join(f[1].split("(")[0] for f in funcs[:8])
    r.p(
        f"程序 {code_file.name} 基于 Python 3.12 标准库独立编写（零第三方依赖），主要封装了 {func_names} 等核心类与函数接口，支持在 Mac mini 本机与玩客云 Armbian (ARMv7) 等异构终端上直接以命令行方式运行验证。",
        bold_prefix="代码模块组织：",
    )

    r.h2("2.2 核心算法伪代码与复杂度分析")
    r.code_block("核心算法逻辑伪代码", prof["pseudo"])
    r.p(prof["complexity"], bold_prefix="时间与空间复杂度分析：")

    r.h2("2.3 测试场景设计")
    test_items = [
        f"{_clean_text(row[0])}（{_clean_text(row[1])}）—— {'；'.join(_clean_text(c) for c in row[2:] if str(c).strip())}"
        for row in test_rows
    ]
    r.bullets(test_items)

    # ========== 三、命令行运行结果与实验分析（守正） ==========
    r.h1("三、命令行运行结果与实验分析", new_page=True)
    r.h2("3.1 常规命令行实测输出（基于自研三机运维终端运行）")
    r.p(
        f"常规命令行程序直接在自研 MuyokOS 的「运维终端」（内置真实 PTY 与本地化 xterm.js，支持 Mac mini 本机、玩客云 ARMv7 节点与 Cudy TR1200 OpenWrt 路由器三机一键免密切换）中执行 .venv/bin/python reports/code/{code_file.name}，真实运行结果如图 {r.fig_idx + 1} 所示。"
    )
    r.figure(
        prof["webterm"] if prof["webterm"].is_file() else term_ss[0],
        f"在 MuyokOS 三机运维终端中运行 {code_file.name} 的真实命令行输出实景",
    )

    r.h2("3.2 核心执行过程推演与数据分析")
    r.p(trace_explain)
    r.three_line_table("关键执行路径逐步状态演进与实测数据", trace_headers, trace_rows)
    r.bullets(analysis_bullets)

    r.h2("3.3 深度原理讨论、商用 OS 映射与思考题解析")
    for extra_p in prof["extra_analysis"]:
        r.p(extra_p)
    r.bullets(deep_discussion)
    r.p(os_mapping, bold_prefix="与商用操作系统的工程映射：")
    r.bullets(exam408_tips)

    # ========== 四、创新拓展：MuyokOS 可视化实验工作台（出奇） ==========
    r.h1("四、创新拓展：MuyokOS「OS 实验室」可视化工作台", new_page=True)
    r.p(
        f"在严格完成上述常规命令行编程与定量分析的基础上，为使抽象的调度队列、内存碎片或异常拐点一目了然，本人将本实验进一步工程化并集成进自研 MuyokOS 个人桌面的「OS 实验室」文件夹中，对应专题应用为 {prof['app_name']}。"
    )
    r.p(prof["innov_desc"])
    r.figure(
        prof["lab_img"] if prof["lab_img"].is_file() else SS_DIR / "ss_muyokos.png",
        f"MuyokOS「OS 实验室」{prof['app_name']} 主视图运行实景",
    )
    if prof.get("lab_img_b") and prof["lab_img_b"][0].is_file():
        b_path, b_cap, b_exp = prof["lab_img_b"]
        r.figure(b_path, b_cap, b_exp)
    r.p(
        f"通过「常规命令行定量复现 + 三机运维终端跨机验证 + 桌面图形双视角交互」的递进实践，不仅扎实落地了课程指导书的全部基础要求，也使本实验自然融入了完整的分布式操作系统演示生态。"
    )

    # ========== 五、附录：完整实现代码与运行日志 ==========
    r.h1("五、附录：完整实现代码与原始运行日志", new_page=True)
    r.code_block(f"5.1 核心实现源代码（{code_file.name}）", code_text)
    r.doc.add_page_break()
    r.code_block(f"5.2 命令行原始运行输出（{out_file.name}）", out_text)

    out_path = r.save(filename)
    return out_path, 0


def main() -> None:
    legacy.build_rich_lab = build_standard_lab
    for fn in (
        legacy.build_lab1,
        legacy.build_lab2,
        legacy.build_lab3,
        legacy.build_lab4,
        legacy.build_lab5,
        legacy.build_lab6,
        legacy.build_lab7,
        legacy.build_lab8,
    ):
        path, _ = fn()
        print(f"BUILT: {path.name} ({path.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main()
