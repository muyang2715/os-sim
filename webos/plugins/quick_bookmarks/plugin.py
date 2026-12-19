from __future__ import annotations

import json
import socket
import time
from pathlib import Path
from typing import Any, Dict, List
from urllib.parse import urlparse

from fastapi import APIRouter
from pydantic import BaseModel

router = APIRouter()
STORE_FILE = Path(__file__).resolve().parent.parent.parent / "data" / "bookmarks.json"

DEFAULT_BOOKMARKS = [
    {"id": 1, "name": "玩客云 CasaOS", "url": "http://192.168.1.158/", "icon": "☁️", "desc": "128G 私有云管理"},
    {"id": 2, "name": "Cudy TR1200 OpenWrt", "url": "http://192.168.1.150/", "icon": "📡", "desc": "路由器后台"},
    {"id": 3, "name": "云服务器 pscloud", "url": "http://103.236.91.127:8081/", "icon": "🌐", "desc": "公网 OS-Sim 节点"},
    {"id": 4, "name": "OS-Sim 内核监控", "url": "http://127.0.0.1:8000/", "icon": "🖥️", "desc": "本地内核监控台"},
    {"id": 5, "name": "GitHub 仓库", "url": "https://github.com/muyang2715/os-sim", "icon": "🐙", "desc": "os-sim 代码真源"},
]


class BookmarkIn(BaseModel):
    name: str
    url: str
    icon: str = "🔗"
    desc: str = ""


def _load() -> List[Dict[str, Any]]:
    if STORE_FILE.is_file():
        try:
            return json.loads(STORE_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return list(DEFAULT_BOOKMARKS)


def _save(items: List[Dict[str, Any]]) -> None:
    STORE_FILE.parent.mkdir(parents=True, exist_ok=True)
    STORE_FILE.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")


def _probe(url: str) -> Dict[str, Any]:
    parsed = urlparse(url)
    host = parsed.hostname
    port = parsed.port or (443 if parsed.scheme == "https" else 80)
    if not host:
        return {"online": False, "ms": None}
    t0 = time.monotonic()
    try:
        with socket.create_connection((host, port), timeout=1.0):
            return {"online": True, "ms": round((time.monotonic() - t0) * 1000, 1)}
    except Exception:
        return {"online": False, "ms": None}


@router.get("/list")
async def list_bookmarks(probe: bool = False):
    items = _load()
    if probe:
        for it in items:
            it = dict(it)
        out = [{**it, **_probe(it["url"])} for it in items]
        return {"bookmarks": out}
    return {"bookmarks": items}


@router.post("/add")
async def add_bookmark(bm: BookmarkIn):
    items = _load()
    items.append({"id": int(time.time() * 1000), "name": bm.name, "url": bm.url, "icon": bm.icon, "desc": bm.desc})
    _save(items)
    return {"ok": True}


@router.delete("/{bm_id}")
async def delete_bookmark(bm_id: int):
    items = [x for x in _load() if x.get("id") != bm_id]
    _save(items)
    return {"ok": True}
