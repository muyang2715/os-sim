"""MuyokOS AI Agent Plugin: OpenAI/AgentAPI compatible + real local OS/Hardware Tool Calling."""
from __future__ import annotations

import json
import os
import re
import urllib.request
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import APIRouter
from pydantic import BaseModel

router = APIRouter()

CFG_FILE = Path(__file__).resolve().parent.parent.parent / "data" / "ai_agent_config.json"
AGENT_MD_FILE = Path(__file__).resolve().parent.parent.parent.parent / "AGENT.md"
WEBOS_BASE = "http://127.0.0.1:8088"
OSSIM_BASE = "http://127.0.0.1:8000"
_LOCAL_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


class AgentConfig(BaseModel):
    api_base: str = "https://api.deepseek.com/v1"
    api_key: str = ""
    model: str = "deepseek-chat"
    system_prompt: str = (
        "你是 MuyokOS 分布式操作系统的内置 AI Agent 助手。你运行在 Mac mini 上，"
        "协同管理玩客云 128G NAS、Cudy TR1200 OpenWrt 路由器、ESP32-S3 物理硬件和 OS-Sim 内核。"
        "请用简洁、专业、面向课堂答辩展示的中文回答。"
    )


class ChatRequest(BaseModel):
    message: str
    history: List[Dict[str, str]] = []


def _load_cfg() -> Dict[str, Any]:
    default = AgentConfig().model_dump()
    if CFG_FILE.is_file():
        try:
            saved = json.loads(CFG_FILE.read_text(encoding="utf-8"))
            default.update({k: v for k, v in saved.items() if k in default})
        except Exception:
            pass
    # Allow env var override if not set in file
    if not default["api_key"] and os.getenv("AGENT_API_KEY"):
        default["api_key"] = os.getenv("AGENT_API_KEY", "")
    if os.getenv("AGENT_API_BASE"):
        default["api_base"] = os.getenv("AGENT_API_BASE", default["api_base"])
    return default


def _save_cfg(cfg: Dict[str, Any]) -> None:
    CFG_FILE.parent.mkdir(parents=True, exist_ok=True)
    CFG_FILE.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def _local_json(url: str, method: str = "GET", payload: Optional[Dict[str, Any]] = None, timeout: float = 4.0) -> Any:
    from webos.auth import INTERNAL_TOKEN
    data = json.dumps(payload).encode("utf-8") if payload is not None else None
    headers = {"X-Muyok-Internal": INTERNAL_TOKEN}
    if payload is not None:
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with _LOCAL_OPENER.open(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


# ==================== Real OS & Hardware Tools ====================
def tool_inspect_cluster() -> Dict[str, Any]:
    nodes = _local_json(f"{WEBOS_BASE}/api/system/nodes")
    esp = _local_json(f"{WEBOS_BASE}/api/plugins/esp32_hub/status")
    ossim = _local_json(f"{OSSIM_BASE}/api/state")
    return {
        "onecloud": nodes.get("onecloud", {}),
        "tr1200_router": nodes.get("router", {}),
        "esp32": {
            "online": esp.get("online", False),
            "temp_c": esp.get("temp_c"),
            "free_kb": esp.get("free_kb"),
            "rgb": esp.get("rgb"),
            "irq_count": esp.get("irq_count", 0),
        },
        "ossim_kernel": {
            "tick": ossim.get("tick"),
            "running": ossim.get("running"),
            "policy": (ossim.get("scheduler") or {}).get("policy"),
            "algorithm": (ossim.get("mmu") or {}).get("algorithm"),
            "summary": ossim.get("summary", {}),
        },
    }


def tool_ossim_compare() -> Dict[str, Any]:
    return _local_json(f"{OSSIM_BASE}/api/compare")


def tool_ossim_spawn_and_step(name: str = "AI-Agent-Task", steps: int = 2) -> Dict[str, Any]:
    spawn = _local_json(
        f"{OSSIM_BASE}/api/process/spawn",
        method="POST",
        payload={
            "name": name,
            "priority": 1,
            "instructions": [
                {"op": "READ", "arg": "0x0110"},
                {"op": "WRITE", "arg": "0x0220"},
                {"op": "OUTPUT", "arg": "printer", "data": "AI_AGENT_JOB"},
                {"op": "READ", "arg": "0x0110"},
            ],
        },
    )
    last_state = None
    for _ in range(max(1, min(steps, 10))):
        last_state = _local_json(f"{OSSIM_BASE}/api/control/step", method="POST", payload={})
    return {
        "spawned": spawn,
        "steps_executed": steps,
        "new_tick": (last_state or {}).get("tick"),
        "running_pid": ((last_state or {}).get("scheduler") or {}).get("running_pid"),
    }


def tool_esp32_rgb(r: int, g: int, b: int) -> Dict[str, Any]:
    st = _local_json(f"{WEBOS_BASE}/api/plugins/esp32_hub/status")
    res = _local_json(
        f"{WEBOS_BASE}/api/plugins/esp32_hub/command",
        method="POST",
        payload={"cmd": "rgb", "r": r, "g": g, "b": b},
    )
    res["device_online"] = bool(st.get("online", False))
    res["via"] = st.get("via", "未连接")
    return res


def tool_tr1200_blink() -> Dict[str, Any]:
    return _local_json(f"{WEBOS_BASE}/api/router/led", method="POST", payload={})


def _dispatch_tools(text: str) -> List[Dict[str, Any]]:
    """Lightweight deterministic tool router so classroom demos NEVER fail."""
    t = text.lower()
    calls: List[Dict[str, Any]] = []

    if any(k in t for k in ("巡检", "状态", "健康", "设备", "集群", "温度", "硬盘", "status")):
        calls.append({"tool": "inspect_cluster", "args": {}, "result": tool_inspect_cluster()})

    if any(k in t for k in ("对比", "fifo", "lru", "clock", "算法", "compare")):
        calls.append({"tool": "ossim_compare", "args": {}, "result": tool_ossim_compare()})

    if any(k in t for k in ("注入", "新建进程", "创建进程", "spawn", "推进", "单步")):
        m = re.search(r"(\d+)\s*(?:个|步|tick)", t)
        steps = int(m.group(1)) if m else 3
        calls.append({"tool": "ossim_spawn_and_step", "args": {"name": "AI-Agent-Task", "steps": steps}, "result": tool_ossim_spawn_and_step("AI-Agent-Task", steps)})

    if any(k in t for k in ("灯", "rgb", "led", "esp32", "变红", "变绿", "变蓝", "变紫", "变黄", "关灯")):
        if any(k in t for k in ("路由", "tr1200")):
            calls.append({"tool": "tr1200_blink", "args": {}, "result": tool_tr1200_blink()})
        else:
            color_map = [
                (("红", "red", "告警"), (239, 68, 68), "红色"),
                (("绿", "green", "正常"), (34, 197, 94), "绿色"),
                (("蓝", "blue", "运行"), (59, 130, 246), "蓝色"),
                (("黄", "yellow", "橙", "警告"), (234, 179, 8), "琥珀黄"),
                (("紫", "purple"), (168, 85, 247), "紫色"),
                (("白", "white"), (220, 220, 220), "白色"),
                (("关", "灭", "off"), (0, 0, 0), "关闭"),
            ]
            chosen = ((59, 130, 246), "科技蓝")
            for keys, rgb, cname in color_map:
                if any(k in t for k in keys):
                    chosen = (rgb, cname)
                    break
            rgb, cname = chosen
            calls.append({
                "tool": "esp32_rgb",
                "args": {"r": rgb[0], "g": rgb[1], "b": rgb[2], "color": cname},
                "result": tool_esp32_rgb(*rgb),
            })

    return calls


class AgentMdPayload(BaseModel):
    content: str


def _load_agent_md() -> str:
    if AGENT_MD_FILE.is_file():
        try:
            return AGENT_MD_FILE.read_text(encoding="utf-8").strip()
        except Exception:
            pass
    return ""


def _build_system_prompt(cfg: Dict[str, Any]) -> str:
    base_prompt = (cfg.get("system_prompt") or "").strip()
    tool_rule = (
        "【重要工具调用规则】你挂载在 MuyokOS 真实后端上，所有 [Tool Call] 返回的数据都是真实执行结果（绝非模拟或幻觉），"
        "请勿声称自己“无法控制真实硬件”。如果返回中 `device_online` 为 `false`，请如实说明指令已写入队列但硬件桥接当前离线，"
        "并提示检查串口桥接脚本是否正在运行。"
    )
    md = _load_agent_md()
    if md:
        return f"{base_prompt}\n\n{tool_rule}\n\n以下是本项目的最新预设知识库与答辩设定（AGENT.md），请严格以此为事实依据作答：\n\n{md}"
    return f"{base_prompt}\n\n{tool_rule}"


def _call_external_llm(cfg: Dict[str, Any], user_msg: str, history: List[Dict[str, str]], tool_calls: List[Dict[str, Any]]) -> Optional[str]:
    base = (cfg.get("api_base") or "").strip().rstrip("/")
    key = (cfg.get("api_key") or "").strip()
    model = (cfg.get("model") or "deepseek-chat").strip()
    # Allow key-less local endpoints (e.g. Ollama / local AgentAPI on localhost/127.0.0.1/192.168.*)
    is_local = any(h in base for h in ("127.0.0.1", "localhost", "192.168."))
    if not base or (not key and not is_local):
        return None

    url = base if base.endswith("/chat/completions") else f"{base}/chat/completions"
    messages: List[Dict[str, str]] = [{"role": "system", "content": _build_system_prompt(cfg)}]
    for h in history[-6:]:
        if h.get("role") in ("user", "assistant") and h.get("content"):
            messages.append({"role": h["role"], "content": h["content"]})

    prompt = user_msg
    if tool_calls:
        prompt += "\n\n[系统已自动执行底层 OS 工具调用，真实返回数据如下，请基于这些真实数据简洁作答]:\n" + json.dumps(tool_calls, ensure_ascii=False)
    messages.append({"role": "user", "content": prompt})

    body = json.dumps({"model": model, "messages": messages, "temperature": 0.4}).encode("utf-8")
    headers = {"Content-Type": "application/json"}
    if key:
        headers["Authorization"] = f"Bearer {key}"

    req = urllib.request.Request(url, data=body, headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=18) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            return data["choices"][0]["message"]["content"]
    except Exception as exc:
        return f"（外部 AgentAPI 调用失败：{exc}，已自动回退至本地 OS Agent 摘要）\n\n" + _local_summary(user_msg, tool_calls)


def _match_agent_md_section(user_msg: str) -> Optional[str]:
    md = _load_agent_md()
    if not md:
        return None
    t = user_msg.lower()
    sections = re.split(r"(?m)^##\s+", md)
    rules = [
        (("亮点", "介绍", "开场", "是什么", "项目", "定位", "总结"), "2."),
        (("四台", "架构", "硬件", "玩客云", "tr1200", "路由器", "esp32", "为什么"), "2."),
        (("内核", "mlfq", "clock", "tlb", "swap", "测试", "数据", "缺页"), "3."),
        (("实验室", "实验", "belady", "倒置", "pip", "银行家", "桌面", "插件"), "4."),
        (("答辩", "老师", "教室", "端口转发", "dnat", "校园网"), "5."),
    ]
    for keys, prefix in rules:
        if any(k in t for k in keys):
            for sec in sections:
                if sec.strip().startswith(prefix):
                    return f"**（已检索项目知识库 AGENT.md）**\n\n## {sec.strip()}"
    return None


def _local_summary(user_msg: str, tool_calls: List[Dict[str, Any]]) -> str:
    if not tool_calls:
        matched = _match_agent_md_section(user_msg)
        if matched:
            return matched
        return (
            "你好！我是 **MuyokOS 内置 AI Agent**（已加载根目录 `AGENT.md` 项目知识库）。当前运行在「本地免 Key 演示模式」，可直接通过自然语言操控底层内核与真实硬件：\n\n"
            "• 输入 **「介绍本项目亮点」** —— 直接按 `AGENT.md` 汇报四机架构、实测数据与答辩要点\n"
            "• 输入 **「巡检四台设备状态」** —— 实时读取玩客云 128G 磁盘/温度、TR1200、ESP32 与 OS-Sim 内核指标\n"
            "• 输入 **「把 ESP32 灯改成红色」** 或 **「闪烁 TR1200 路由指示灯」** —— 现场驱动真实物理硬件\n"
            "• 输入 **「注入一个新进程并推进 3 个 Tick」** —— 自然语言操控 OS-Sim 调度器与 MMU\n\n"
            "点击右上角 **「📄 AGENT.md」** 可随时在线修改我的预设人设与答辩知识库，保存即生效！"
        )

    lines: List[str] = []
    for c in tool_calls:
        name = c["tool"]
        res = c["result"]
        if name == "inspect_cluster":
            oc = res.get("onecloud", {})
            rt = res.get("tr1200_router", {})
            esp = res.get("esp32", {})
            os_k = res.get("ossim_kernel", {})
            lines.append("**四机异构集群实时巡检报告**")
            lines.append(
                f"• **玩客云 128G NAS**：{'在线' if oc.get('ok') else '离线'}"
                + (f"（已用 {oc.get('disk_used_gb')}G / {oc.get('disk_total_gb')}G，芯片 {oc.get('temp_c')}°C，负载 {oc.get('load')}）" if oc.get("ok") else "")
            )
            lines.append(f"• **Cudy TR1200 路由器**：{'在线' if rt.get('online') else '离线'}（{rt.get('host', '192.168.1.150:9000')}）")
            lines.append(
                f"• **ESP32-S3 物理外设**：{'在线' if esp.get('online') else '待机'}"
                + (f"（温度 {esp.get('temp_c')}°C，空闲堆 {esp.get('free_kb')} KB，累计中断 {esp.get('irq_count')} 次）" if esp.get("online") else "")
            )
            lines.append(f"• **OS-Sim 分布式内核**：当前 Tick={os_k.get('tick')}，调度={os_k.get('policy')}，置换={os_k.get('algorithm')}")
        elif name == "ossim_compare":
            results = res.get("results", {})
            lines.append("**OS-Sim 同负载多页面置换算法实测对比**")
            for algo in ("FIFO", "LRU", "CLOCK"):
                m = results.get(algo)
                if m:
                    lines.append(f"• **{algo}**：缺页 {m.get('page_faults')} 次（缺页率 {m.get('page_fault_rate')}%）、置换 {m.get('page_replacements')} 次、脏页写回 {m.get('dirty_writebacks')} 次、TLB 命中率 {m.get('tlb_hit_rate')}%")
        elif name == "ossim_spawn_and_step":
            lines.append(
                f"**OS-Sim 内核操控完成**：已注入进程 `{c['args']['name']}` 并推进 {c['args']['steps']} 个 Tick，"
                f"当前系统时钟 Tick = **{res.get('new_tick')}**，正在运行 PID = **{res.get('running_pid')}**。"
            )
        elif name == "esp32_rgb":
            ok = res.get("ok", False)
            lines.append(f"**ESP32-S3 物理灯光控制**：已下发 **{c['args']['color']}** `RGB({c['args']['r']}, {c['args']['g']}, {c['args']['b']})`（状态：{'指令已入队执行' if ok else '下发失败'}）。")
        elif name == "tr1200_blink":
            ok = res.get("ok", False)
            lines.append(f"**Cudy TR1200 物理 LED 触发**：{'已向路由器发送真实 TCP 闪烁指令！' if ok else '路由器未响应：' + str(res.get('error', ''))}")
    return "\n".join(lines)


@router.get("/config")
async def get_config():
    cfg = _load_cfg()
    masked = dict(cfg)
    k = masked.get("api_key", "")
    masked["has_key"] = bool(k)
    masked["api_key_masked"] = (k[:4] + "••••" + k[-4:]) if len(k) > 10 else ("已配置" if k else "")
    masked.pop("api_key", None)
    return masked


@router.post("/config")
async def update_config(req: AgentConfig):
    cur = _load_cfg()
    cur["api_base"] = req.api_base.strip()
    cur["model"] = req.model.strip()
    cur["system_prompt"] = req.system_prompt.strip()
    if req.api_key.strip():
        cur["api_key"] = req.api_key.strip()
    _save_cfg(cur)
    return {"ok": True, "has_key": bool(cur.get("api_key")), "model": cur["model"], "api_base": cur["api_base"]}


@router.delete("/config/key")
async def clear_key():
    cur = _load_cfg()
    cur["api_key"] = ""
    _save_cfg(cur)
    return {"ok": True}


@router.get("/agent-md")
async def get_agent_md():
    content = _load_agent_md()
    return {"ok": True, "path": str(AGENT_MD_FILE), "chars": len(content), "content": content}


@router.post("/agent-md")
async def save_agent_md(req: AgentMdPayload):
    AGENT_MD_FILE.write_text(req.content, encoding="utf-8")
    return {"ok": True, "chars": len(req.content)}


@router.post("/chat")
def agent_chat(req: ChatRequest):
    cfg = _load_cfg()
    tool_calls = _dispatch_tools(req.message)
    ext_reply = _call_external_llm(cfg, req.message, req.history, tool_calls)
    mode = "external_api" if ext_reply is not None else "local_agent"
    reply = ext_reply if ext_reply is not None else _local_summary(req.message, tool_calls)
    return {
        "ok": True,
        "mode": mode,
        "model": cfg["model"] if mode == "external_api" else "Muyok-OS-Agent (Local Tools)",
        "tool_calls": tool_calls,
        "reply": reply,
    }
