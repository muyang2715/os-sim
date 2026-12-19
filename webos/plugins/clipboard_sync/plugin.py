from __future__ import annotations

import json
import time
from pathlib import Path
from typing import List

from fastapi import APIRouter
from pydantic import BaseModel

router = APIRouter()
STORE_FILE = Path(__file__).resolve().parent.parent.parent / "data" / "clipboard.json"


class ClipItem(BaseModel):
    text: str
    sender: str = "WebOS"


def _load() -> List[dict]:
    if STORE_FILE.is_file():
        try:
            return json.loads(STORE_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return []


def _save(items: List[dict]) -> None:
    STORE_FILE.parent.mkdir(parents=True, exist_ok=True)
    STORE_FILE.write_text(json.dumps(items[-50:], ensure_ascii=False, indent=2), encoding="utf-8")


@router.get("/items")
async def get_items():
    return {"items": list(reversed(_load()))}


@router.post("/items")
async def add_item(item: ClipItem):
    items = _load()
    items.append(
        {
            "id": int(time.time() * 1000),
            "text": item.text,
            "sender": item.sender,
            "time": time.strftime("%m-%d %H:%M:%S"),
        }
    )
    _save(items)
    return {"ok": True}


@router.delete("/items/{item_id}")
async def delete_item(item_id: int):
    items = [x for x in _load() if x.get("id") != item_id]
    _save(items)
    return {"ok": True}
