from __future__ import annotations

import os
import socket
from fastapi import APIRouter, Request

router = APIRouter()

CAMPUS_ORIGIN = os.getenv("MUYOK_CAMPUS_ORIGIN", "http://10.44.95.85:8088").rstrip("/")


def _detect_lan_ip() -> str:
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("192.168.1.1", 80))
            return s.getsockname()[0]
    except Exception:
        return "127.0.0.1"


@router.get("/info")
async def airdrop_info(request: Request):
    lan_ip = _detect_lan_ip()
    lan_origin = f"http://{lan_ip}:8088"

    # Prefer request Host if accessed via campus IP; otherwise default to CAMPUS_ORIGIN
    req_host = (request.headers.get("host") or "").strip()
    if req_host and not req_host.startswith(("127.0.0.1", "localhost", "192.168.")):
        campus_origin = f"http://{req_host}"
    else:
        campus_origin = CAMPUS_ORIGIN

    return {
        "lan_ip": lan_ip,
        "campus_url": f"{campus_origin}/plugins/qr_airdrop/mobile.html",
        "lan_url": f"{lan_origin}/plugins/qr_airdrop/mobile.html",
        "mobile_url": f"{campus_origin}/plugins/qr_airdrop/mobile.html",
        "desktop_url": f"{campus_origin}/",
    }
