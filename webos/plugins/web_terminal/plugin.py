from __future__ import annotations

import asyncio
import codecs
import fcntl
import json
import os
import pty
import signal
import struct
import subprocess
import termios
from pathlib import Path
from typing import Dict, List

from fastapi import APIRouter, HTTPException, WebSocket, WebSocketDisconnect
from pydantic import BaseModel

router = APIRouter()
PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent.parent
ONECLOUD_HOST = os.getenv("OS_SIM_SWAP_HOST", "192.168.1.158")
ROUTER_HOST = os.getenv("OS_SIM_ROUTER_HOST", "192.168.1.150")

PRESETS: Dict[str, List[str]] = {
    "disk": ["df", "-h"],
    "ports": ["lsof", "-nP", "-iTCP:8000,8088,9001", "-sTCP:LISTEN"],
    "ping_onecloud": ["ping", "-c", "3", ONECLOUD_HOST],
    "ping_router": ["ping", "-c", "3", ROUTER_HOST],
    "git_status": ["git", "status", "-sb"],
    "git_log": ["git", "log", "-n", "5", "--oneline"],
    "pytest": [str(PROJECT_ROOT / ".venv" / "bin" / "python"), "-m", "pytest", "-q"],
}


class RunReq(BaseModel):
    preset: str


@router.get("/presets")
async def get_presets():
    return {
        "presets": [
            {"id": "disk", "label": "磁盘空间 (df -h)"},
            {"id": "ports", "label": "监听端口 (8000/8088/9001)"},
            {"id": "ping_onecloud", "label": "Ping 玩客云 (.158)"},
            {"id": "ping_router", "label": "Ping TR1200 (.150)"},
            {"id": "git_status", "label": "Git 状态"},
            {"id": "git_log", "label": "最近 5 条提交"},
            {"id": "pytest", "label": "运行自动化测试 (pytest)"},
        ]
    }


@router.post("/run")
async def run_preset(req: RunReq):
    cmd = PRESETS.get(req.preset)
    if not cmd:
        raise HTTPException(status_code=400, detail="Unknown preset")
    try:
        proc = subprocess.run(cmd, cwd=str(PROJECT_ROOT), capture_output=True, text=True, timeout=15)
        return {
            "cmd": " ".join(cmd),
            "code": proc.returncode,
            "output": (proc.stdout + proc.stderr).strip() or "(无输出)",
        }
    except Exception as exc:
        return {"cmd": " ".join(cmd), "code": -1, "output": str(exc)}


def _set_winsize(fd: int, rows: int, cols: int) -> None:
    rows = max(5, min(200, rows))
    cols = max(20, min(400, cols))
    try:
        fcntl.ioctl(fd, termios.TIOCSWINSZ, struct.pack("HHHH", rows, cols, 0, 0))
    except OSError:
        pass


@router.websocket("/ws")
async def terminal_ws(ws: WebSocket, target: str = "local"):
    from webos.auth import COOKIE_NAME, verify_session_token
    if not verify_session_token(ws.cookies.get(COOKIE_NAME)):
        await ws.close(code=4401)
        return
    await ws.accept()
    loop = asyncio.get_running_loop()

    shell = os.environ.get("SHELL") or ("/bin/zsh" if Path("/bin/zsh").exists() else "/bin/bash")
    if target == "onecloud":
        cmd = ["ssh", "-tt", "-o", "StrictHostKeyChecking=no", "-o", "ConnectTimeout=6", f"root@{ONECLOUD_HOST}"]
    elif target == "router":
        cmd = ["ssh", "-tt", "-o", "StrictHostKeyChecking=no", "-o", "ConnectTimeout=6", f"root@{ROUTER_HOST}"]
    else:
        cmd = [shell, "-i"]

    env = os.environ.copy()
    env["TERM"] = "xterm-256color"
    env["COLORTERM"] = "truecolor"
    env.setdefault("LANG", "en_US.UTF-8")

    master_fd, slave_fd = pty.openpty()
    _set_winsize(slave_fd, 28, 96)
    proc = subprocess.Popen(
        cmd,
        cwd=str(PROJECT_ROOT),
        env=env,
        stdin=slave_fd,
        stdout=slave_fd,
        stderr=slave_fd,
        start_new_session=True,
        close_fds=True,
    )
    os.close(slave_fd)
    os.set_blocking(master_fd, False)

    out_queue: asyncio.Queue[bytes | None] = asyncio.Queue()

    def _on_pty_readable() -> None:
        try:
            data = os.read(master_fd, 4096)
            if data:
                out_queue.put_nowait(data)
            else:
                out_queue.put_nowait(None)
        except OSError:
            out_queue.put_nowait(None)

    loop.add_reader(master_fd, _on_pty_readable)

    async def _pty_to_ws() -> None:
        decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
        try:
            while True:
                chunk = await out_queue.get()
                if chunk is None:
                    tail = decoder.decode(b"", final=True)
                    if tail:
                        await ws.send_text(tail)
                    break
                text = decoder.decode(chunk, final=False)
                if text:
                    await ws.send_text(text)
        except Exception:
            pass

    sender_task = asyncio.create_task(_pty_to_ws())

    try:
        while True:
            raw = await ws.receive_text()
            if raw.startswith("{"):
                try:
                    msg = json.loads(raw)
                    mtype = msg.get("type")
                    if mtype == "resize":
                        _set_winsize(master_fd, int(msg.get("rows", 28)), int(msg.get("cols", 96)))
                        continue
                    if mtype == "input":
                        os.write(master_fd, str(msg.get("data", "")).encode("utf-8"))
                        continue
                except Exception:
                    pass
            os.write(master_fd, raw.encode("utf-8"))
    except WebSocketDisconnect:
        pass
    except Exception:
        pass
    finally:
        try:
            loop.remove_reader(master_fd)
        except Exception:
            pass
        sender_task.cancel()
        try:
            os.close(master_fd)
        except OSError:
            pass
        if proc.poll() is None:
            try:
                os.killpg(proc.pid, signal.SIGHUP)
            except Exception:
                pass
            try:
                proc.terminate()
                proc.wait(timeout=1.5)
            except Exception:
                try:
                    proc.kill()
                except Exception:
                    pass
