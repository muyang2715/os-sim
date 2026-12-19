from __future__ import annotations

import os
import time
import urllib.request
from collections import deque
from typing import Any, Deque, Dict, List, Optional

from fastapi import APIRouter
from pydantic import BaseModel

router = APIRouter()

OSSIM_URL = os.getenv("OS_SIM_KERNEL_URL", "http://127.0.0.1:8000")

STATE: Dict[str, Any] = {
    "last_seen": 0.0,
    "via": "未连接",
    "temp_c": None,
    "free_kb": None,
    "rgb": [0, 180, 90],
    "irq_count": 0,
    "link_ossim": True,
}
EVENTS: Deque[Dict[str, Any]] = deque(maxlen=40)
CMD_QUEUE: Deque[Dict[str, Any]] = deque(maxlen=32)


class CommandReq(BaseModel):
    cmd: str
    r: Optional[int] = None
    g: Optional[int] = None
    b: Optional[int] = None
    state: Optional[str] = None
    times: Optional[int] = 3


class ConfigReq(BaseModel):
    link_ossim: bool


def _log(kind: str, text: str) -> None:
    EVENTS.appendleft({
        "ts": time.strftime("%H:%M:%S"),
        "kind": kind,
        "text": text,
    })


def _trigger_ossim_step() -> bool:
    try:
        req = urllib.request.Request(f"{OSSIM_URL}/api/step", data=b"{}", headers={"Content-Type": "application/json"}, method="POST")
        with urllib.request.urlopen(req, timeout=1.5) as resp:
            return resp.status == 200
    except Exception:
        return False


@router.get("/status")
async def get_status():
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
        stepped = _trigger_ossim_step() if STATE["link_ossim"] else False
        extra = " → 已联动推进 OS-Sim 内核 1 Tick！" if stepped else ""
        _log("irq", f"收到物理硬件中断 #{STATE['irq_count']} ({src}){extra}")
    elif ev == "boot":
        _log("ok", f"ESP32-S3 已上线 ({payload.get('board', 'ESP32-S3-WROOM-1')})")
    elif ev == "ack":
        if isinstance(payload.get("rgb"), list) and len(payload["rgb"]) == 3:
            STATE["rgb"] = payload["rgb"]
        _log("info", f"ESP32-S3 已确认执行指令: {payload.get('cmd')}")
    return {"ok": True}


@router.get("/poll")
async def poll_commands():
    cmds: List[Dict[str, Any]] = []
    while CMD_QUEUE:
        cmds.append(CMD_QUEUE.popleft())
    return {"commands": cmds}


@router.post("/command")
async def send_command(req: CommandReq):
    item: Dict[str, Any] = {"cmd": req.cmd}
    if req.cmd == "rgb":
        r, g, b = req.r or 0, req.g or 0, req.b or 0
        item.update({"r": r, "g": g, "b": b})
        STATE["rgb"] = [r, g, b]
        _log("info", f"下发 RGB 调色: ({r}, {g}, {b})")
    elif req.cmd == "mode":
        st = req.state or "idle"
        item["state"] = st
        palette = {"running": [0, 120, 255], "fault": [255, 30, 30], "io": [255, 180, 0], "idle": [0, 200, 90], "off": [0, 0, 0]}
        STATE["rgb"] = palette.get(st, [0, 200, 90])
        _log("info", f"切换硬件状态灯模式: {st}")
    elif req.cmd == "blink":
        item.update({"r": req.r or 255, "g": req.g or 80, "b": req.b or 0, "times": req.times or 3})
        _log("info", "下发 RGB 闪烁寻机指令")
    CMD_QUEUE.append(item)
    return {"ok": True, "queued": len(CMD_QUEUE)}


@router.post("/config")
async def update_config(req: ConfigReq):
    STATE["link_ossim"] = req.link_ossim
    _log("info", f"OS-Sim 硬件中断联动已{'开启' if req.link_ossim else '关闭'}")
    return {"ok": True, "link_ossim": STATE["link_ossim"]}
