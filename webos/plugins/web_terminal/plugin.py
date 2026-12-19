from __future__ import annotations

import subprocess
from pathlib import Path
from typing import Dict, List

from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

router = APIRouter()
PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent.parent

PRESETS: Dict[str, List[str]] = {
    "disk": ["df", "-h"],
    "ports": ["lsof", "-nP", "-iTCP:8000,8088,9001", "-sTCP:LISTEN"],
    "ping_onecloud": ["ping", "-c", "3", "192.168.1.158"],
    "ping_router": ["ping", "-c", "3", "192.168.1.150"],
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
