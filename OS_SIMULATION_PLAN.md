# 分布式模拟操作系统（OS-Sim）工程蓝图

## 1. 项目概述

本项目旨在实现一个满足课程实践要求的模拟操作系统，并结合三台现有 Linux 设备，将传统的单机控制台模拟升级为“前后端分离 + 真实网络 I/O 中断 + 实时可视化内核监控”的准工业级演示系统。

### 1.1 课程核心指标对照

- **进程管理**：至少 5 个并发进程，支持 `运行 (Running)`、`就绪 (Ready)`、`阻塞 (Blocked)` 三态转换（及 `Terminated` 终止态）。
- **指令模拟**：支持 `读内存 (READ)`、`写内存 (WRITE)`、`输入 (INPUT)`、`输出 (OUTPUT)` 指令。
- **处理器调度**：实现 **多级反馈队列 (MLFQ)**（并支持对比 **抢占式动态优先级调度**）。
- **请求页式存储**：
  - 进程拥有独立**页表 (Page Table)**，全局模拟**快表 (TLB)**。
  - 自行设计指令序列，单次运行至少访问 10 个页面，触发 $\ge 5$ 次缺页中断、$\ge 3$ 次页面置换。
  - 页面置换算法实现 **LRU**、**FIFO**、**改进型 Clock**，支持同序列横向对比。
- **高分扩展项**：真实外部 I/O 中断闭环（设备管理）+ 虚拟磁盘 Swap 分区（文件系统 `virtual_disk.img`）。

## 2. 硬件拓扑与角色分工

| 设备节点 | 扮演角色 | 运行组件 | 核心职责 |
| --- | --- | --- | --- |
| **Ubuntu SSH 服务器** | **OS 内核主机 (Kernel)** | `kernel/` (Python FastAPI + Asyncio) | 运行核心调度器、MMU（TLB + 页表）、缺页中断处理、虚拟磁盘 `virtual_disk.img` 读写，对外提供 WebSocket 状态推送与 TCP 中断监听。 |
| **Linux 路由器** | **真实外部 I/O 设备** | `io_device/` (零依赖 Python 标准库 Socket) | 模拟真实外设（打印机/磁盘/传感器）。接收内核的 I/O 请求，模拟耗时或手动触发后，向内核发回 `IRQ` 中断包以唤醒阻塞进程。 |
| **Linux 原生小主机** | **控制台与监控大屏** | `monitor_ui/` (纯静态 Web 前端 + 轻量静态服务) | 提供交互式控制（启动/暂停/**单步执行 Step-by-Step**），实时可视化展示调度队列、物理内存帧、TLB 命中状态、缺页日志、进程甘特图与多算法对比报告。 |

## 3. 快速部署与运行指南

### 3.1 Ubuntu 内核主机

```bash
# 1. 安装依赖 (推荐使用 uv 或 pip)
pip install -r requirements.txt

# 2. 启动内核 (默认 HTTP/WS 8000 端口, IRQ TCP 监听 9001 端口)
# 将 <ROUTER_IP> 替换为 Linux 路由器 IP（本地单机演示可留空或用 127.0.0.1）
OS_SIM_ROUTER_HOST=<ROUTER_IP> OS_SIM_ROUTER_PORT=9000 \
OS_SIM_IRQ_HOST=0.0.0.0 OS_SIM_IRQ_PORT=9001 \
uvicorn kernel.main:app --host 0.0.0.0 --port 8000
```

### 3.2 Linux 路由器 (外部 I/O 设备)

仅需 Python 3 标准库，无需安装任何第三方包：

```bash
# 自动延迟模式（收到 IO_REQ 后延迟 1.5s 回发 IRQ_DONE）
python3 io_device/router_io_daemon.py --host 0.0.0.0 --port 9000 --kernel-host <UBUNTU_IP> --kernel-port 9001 --delay 1.5

# 手动确认模式（收到 IO_REQ 后在终端按回车触发硬件中断）
python3 io_device/router_io_daemon.py --host 0.0.0.0 --port 9000 --kernel-host <UBUNTU_IP> --kernel-port 9001 --manual
```

### 3.3 Linux 小主机 (监控大屏)

```bash
python3 monitor_ui/serve.py --port 8080
# 浏览器打开 http://<MINI_HOST_IP>:8080/?ws=ws://<UBUNTU_IP>:8000/ws/monitor
```
