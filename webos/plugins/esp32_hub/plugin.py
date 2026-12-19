from __future__ import annotations

import json
import os
import time
import urllib.request
from collections import deque
from typing import Any, Deque, Dict, List, Optional

from fastapi import APIRouter
from pydantic import BaseModel

router = APIRouter()

OSSIM_URL = os.getenv("OS_SIM_KERNEL_URL", "http://127.0.0.1:8000")
_DIRECT_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))

STATE: Dict[str, Any] = {
    "last_seen": 0.0,
    "via": "未连接",
    "temp_c": None,
    "free_kb": None,
    "rgb": [0, 180, 90],
    "irq_count": 0,
    "link_ossim": True,
    "auto_led_sync": True,
    "btn_mode": "spawn",  # spawn | step | toggle
    "ossim": {
        "online": False,
        "tick": 0,
        "running": False,
        "running_pid": None,
        "blocked": 0,
        "page_faults": 0,
        "led_state": "idle",
    },
}
EVENTS: Deque[Dict[str, Any]] = deque(maxlen=45)
CMD_QUEUE: Deque[Dict[str, Any]] = deque(maxlen=32)
_LAST_SYNC_TS = 0.0
_LAST_LED_STATE = ""
_LAST_PAGE_FAULTS = -1


class CommandReq(BaseModel):
    cmd: str
    r: Optional[int] = None
    g: Optional[int] = None
    b: Optional[int] = None
    state: Optional[str] = None
    times: Optional[int] = 3


class ConfigReq(BaseModel):
    link_ossim: Optional[bool] = None
    auto_led_sync: Optional[bool] = None
    btn_mode: Optional[str] = None


def _log(kind: str, text: str) -> None:
    EVENTS.appendleft({
        "ts": time.strftime("%H:%M:%S"),
        "kind": kind,
        "text": text,
    })


def _ossim_get(path: str) -> Optional[Dict[str, Any]]:
    try:
        with _DIRECT_OPENER.open(f"{OSSIM_URL}{path}", timeout=1.2) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except Exception:
        return None


def _ossim_post(path: str, payload: Optional[Dict[str, Any]] = None) -> Optional[Dict[str, Any]]:
    try:
        data = json.dumps(payload or {}).encode("utf-8")
        req = urllib.request.Request(
            f"{OSSIM_URL}{path}",
            data=data,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with _DIRECT_OPENER.open(req, timeout=1.5) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except Exception:
        return None


def _sync_ossim_to_led(force: bool = False) -> None:
    global _LAST_SYNC_TS, _LAST_LED_STATE, _LAST_PAGE_FAULTS
    now = time.time()
    if not force and (now - _LAST_SYNC_TS) < 0.6:
        return
    _LAST_SYNC_TS = now

    snap = _ossim_get("/api/state")
    if not snap:
        STATE["ossim"]["online"] = False
        return

    sched = snap.get("scheduler") or {}
    mmu = snap.get("mmu") or {}
    pf = int(mmu.get("page_faults", 0))
    running_pid = sched.get("running_pid")
    blocked_cnt = len(sched.get("blocked_queue") or [])
    fault_just_happened = (_LAST_PAGE_FAULTS >= 0 and pf > _LAST_PAGE_FAULTS)
    _LAST_PAGE_FAULTS = pf

    if fault_just_happened:
        led_state = "fault"
    elif blocked_cnt > 0:
        led_state = "io"
    elif running_pid is not None:
        led_state = "running"
    else:
        led_state = "idle"

    STATE["ossim"] = {
        "online": True,
        "tick": int(snap.get("tick", 0)),
        "running": bool(snap.get("running", False)),
        "running_pid": running_pid,
        "blocked": blocked_cnt,
        "page_faults": pf,
        "led_state": led_state,
    }

    if STATE["auto_led_sync"] and (led_state != _LAST_LED_STATE or fault_just_happened):
        _LAST_LED_STATE = led_state
        palette = {"running": [0, 120, 255], "fault": [255, 30, 30], "io": [255, 180, 0], "idle": [0, 200, 90]}
        STATE["rgb"] = palette.get(led_state, [0, 200, 90])
        if fault_just_happened:
            CMD_QUEUE.append({"cmd": "blink", "r": 255, "g": 30, "b": 30, "times": 1})
        else:
            CMD_QUEUE.append({"cmd": "mode", "state": led_state})


def _handle_boot_irq_for_ossim() -> str:
    mode = STATE.get("btn_mode", "spawn")
    if mode == "spawn":
        n = STATE["irq_count"]
        # Inject a real hardware-triggered process into OS-Sim
        res = _ossim_post(
            "/api/process/spawn",
            {
                "name": f"ESP32-IRQ-{n}",
                "priority": 1,
                "instructions": [
                    {"op": "READ", "arg": f"0x{(0x100 + (n * 0x10) % 0xF00):04x}"},
                    {"op": "WRITE", "arg": f"0x{(0x200 + (n * 0x10) % 0xF00):04x}"},
                    {"op": "OUTPUT", "arg": "esp32_led", "data": f"ESP32_IRQ_{n}"},
                    {"op": "READ", "arg": f"0x{(0x100 + (n * 0x10) % 0xF00):04x}"},
                ],
            },
        )
        if res is not None:
            if not res.get("running"):
                _ossim_post("/api/control/step")
            return f" → 已向 OS-Sim 注入真实进程 ESP32-IRQ-{n}！"
        return "（OS-Sim 内核未启动）"
    elif mode == "step":
        res = _ossim_post("/api/control/step")
        if res is not None:
            return f" → 已推进 OS-Sim 至 Tick #{res.get('tick', '?')}"
        return "（OS-Sim 内核未启动）"
    elif mode == "toggle":
        snap = _ossim_get("/api/state")
        if not snap:
            return "（OS-Sim 内核未启动）"
        if snap.get("running"):
            _ossim_post("/api/control/pause")
            return " → 已暂停 OS-Sim 内核运行"
        _ossim_post("/api/control/start")
        return " → 已启动 OS-Sim 内核运行"
    return ""


@router.get("/status")
async def get_status():
    _sync_ossim_to_led(force=False)
    online = (time.time() - STATE["last_seen"]) < 8.0
    return {
        "online": online,
        **STATE,
        "pending_cmds": len(CMD_QUEUE),
        "events": list(EVENTS),
    }


@router.post("/ingest")
async def ingest_event(payload: Dict[str, Any]):
    STATE["last_seen"] = time.time()
    if payload.get("via"):
        STATE["via"] = str(payload["via"])
    ev = str(payload.get("event", ""))

    if ev == "telemetry":
        if payload.get("temp_c") is not None:
            STATE["temp_c"] = payload["temp_c"]
        if payload.get("free_kb") is not None:
            STATE["free_kb"] = payload["free_kb"]
        if isinstance(payload.get("rgb"), list) and len(payload["rgb"]) == 3:
            STATE["rgb"] = payload["rgb"]
    elif ev == "irq":
        STATE["irq_count"] += 1
        src = payload.get("source", "ESP32-S3 BOOT")
        extra = _handle_boot_irq_for_ossim() if STATE["link_ossim"] else ""
        _log("irq", f"硬件中断 #{STATE['irq_count']} ({src}){extra}")
        _sync_ossim_to_led(force=True)
    elif ev == "boot":
        _log("ok", f"ESP32-S3 已上线 ({payload.get('board', 'ESP32-S3-WROOM-1')})")
    elif ev == "ack":
        if isinstance(payload.get("rgb"), list) and len(payload["rgb"]) == 3:
            STATE["rgb"] = payload["rgb"]
        _log("info", f"ESP32-S3 已确认执行指令: {payload.get('cmd')}")
    return {"ok": True}


@router.get("/poll")
async def poll_commands():
    _sync_ossim_to_led(force=False)
    cmds: List[Dict[str, Any]] = []
    while CMD_QUEUE:
        cmds.append(CMD_QUEUE.popleft())
    return {"commands": cmds}


@router.post("/command")
async def send_command(req: CommandReq):
    # Manual LED control pauses auto sync briefly? Keep user's setting, just send command
    item: Dict[str, Any] = {"cmd": req.cmd}
    if req.cmd == "rgb":
        r, g, b = req.r or 0, req.g or 0, req.b or 0
        item.update({"r": r, "g": g, "b": b})
        STATE["rgb"] = [r, g, b]
        _log("info", f"手动下发 RGB 调色: ({r}, {g}, {b})")
    elif req.cmd == "mode":
        st = req.state or "idle"
        item["state"] = st
        palette = {"running": [0, 120, 255], "fault": [255, 30, 30], "io": [255, 180, 0], "idle": [0, 200, 90], "off": [0, 0, 0]}
        STATE["rgb"] = palette.get(st, [0, 200, 90])
        _log("info", f"手动切换硬件状态灯: {st}")
    elif req.cmd == "blink":
        item.update({"r": req.r or 255, "g": req.g or 80, "b": req.b or 0, "times": req.times or 3})
        _log("info", "下发 RGB 闪烁寻机指令")
    CMD_QUEUE.append(item)
    return {"ok": True, "queued": len(CMD_QUEUE)}


@router.post("/config")
async def update_config(req: ConfigReq):
    if req.link_ossim is not None:
        STATE["link_ossim"] = req.link_ossim
    if req.auto_led_sync is not None:
        STATE["auto_led_sync"] = req.auto_led_sync
    if req.btn_mode in ("spawn", "step", "toggle"):
        STATE["btn_mode"] = req.btn_mode
    _log("info", f"联动配置已更新：按键={STATE['btn_mode']} · 自动同步LED={'开' if STATE['auto_led_sync'] else '关'}")
    return {"ok": True, "link_ossim": STATE["link_ossim"], "auto_led_sync": STATE["auto_led_sync"], "btn_mode": STATE["btn_mode"]}
