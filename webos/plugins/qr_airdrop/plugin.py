from __future__ import annotations

import socket
from fastapi import APIRouter

router = APIRouter()


def _detect_lan_ip() -> str:
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("192.168.1.1", 80))
            return s.getsockname()[0]
    except Exception:
        return "127.0.0.1"


@router.get("/info")
async def airdrop_info():
    lan_ip = _detect_lan_ip()
    return {
        "lan_ip": lan_ip,
        "mobile_url": f"http://{lan_ip}:8088/plugins/qr_airdrop/mobile.html",
        "desktop_url": f"http://{lan_ip}:8088/",
    }
