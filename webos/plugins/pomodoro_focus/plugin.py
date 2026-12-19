from __future__ import annotations

import json
import time
from pathlib import Path
from typing import Any, Dict, List

from fastapi import APIRouter
from pydantic import BaseModel

router = APIRouter()
TODO_FILE = Path(__file__).resolve().parent.parent.parent / "data" / "todos.json"


class TodoIn(BaseModel):
    text: str


def _load() -> List[Dict[str, Any]]:
    if TODO_FILE.is_file():
        try:
            return json.loads(TODO_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return []


def _save(items: List[Dict[str, Any]]) -> None:
    TODO_FILE.parent.mkdir(parents=True, exist_ok=True)
    TODO_FILE.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")


@router.get("/todos")
async def get_todos():
    return {"todos": _load()}


@router.post("/todos")
async def add_todo(t: TodoIn):
    items = _load()
    items.insert(0, {"id": int(time.time() * 1000), "text": t.text, "done": False})
    _save(items)
    return {"ok": True}


@router.post("/todos/{tid}/toggle")
async def toggle_todo(tid: int):
    items = _load()
    for it in items:
        if it.get("id") == tid:
            it["done"] = not it.get("done", False)
    _save(items)
    return {"ok": True}


@router.delete("/todos/{tid}")
async def delete_todo(tid: int):
    _save([x for x in _load() if x.get("id") != tid])
    return {"ok": True}
