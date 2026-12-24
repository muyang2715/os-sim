from __future__ import annotations

import os
import time
import urllib.error
import urllib.request
from typing import Any, Dict

from fastapi import APIRouter, Request
from fastapi.responses import Response

router = APIRouter()

ONECLOUD_HOST = os.getenv("OS_SIM_SWAP_HOST", "192.168.1.158")
NGINX_PORT = int(os.getenv("MUYOK_SITE_PORT", "8090"))
SUB_PATH = "jinniuhu-3d"
NGINX_BASE = f"http://{ONECLOUD_HOST}:{NGINX_PORT}/{SUB_PATH}"

_NO_PROXY_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


@router.get("/status")
def site_status() -> Dict[str, Any]:
    t0 = time.perf_counter()
    try:
        req = urllib.request.Request(f"{NGINX_BASE}/", method="HEAD")
        with _NO_PROXY_OPENER.open(req, timeout=3) as resp:
            ms = round((time.perf_counter() - t0) * 1000, 1)
            return {
                "ok": resp.status < 400,
                "status_code": resp.status,
                "latency_ms": ms,
                "upstream": f"{NGINX_BASE}/",
            }
    except Exception as exc:
        return {
            "ok": False,
            "error": str(exc),
            "upstream": f"{NGINX_BASE}/",
        }


def _proxy_fetch(subpath: str, query: str) -> Response:
    clean = subpath.lstrip("/")
    target = f"{NGINX_BASE}/{clean}"
    if query:
        target = f"{target}?{query}"

    try:
        req = urllib.request.Request(target, headers={"User-Agent": "MuyokOS-Proxy/1.0"})
        with _NO_PROXY_OPENER.open(req, timeout=15) as resp:
            body = resp.read()
            ctype = resp.headers.get("Content-Type", "application/octet-stream")
            return Response(
                content=body,
                status_code=resp.status,
                media_type=ctype.split(";")[0].strip(),
                headers={"Cache-Control": "public, max-age=300"},
            )
    except urllib.error.HTTPError as e:
        return Response(content=e.read(), status_code=e.code, media_type="text/html")
    except Exception as exc:
        html = (
            "<!doctype html><html><body style='background:#16171a;color:#e5e7eb;"
            "font-family:-apple-system,sans-serif;padding:32px;'>"
            f"<h3>无法连接玩客云 Nginx ({NGINX_BASE}/)</h3>"
            f"<p style='color:#9ca3af;font-size:13px;'>{exc}</p>"
            "</body></html>"
        )
        return Response(content=html, status_code=502, media_type="text/html")


@router.get("/proxy")
def proxy_root(request: Request) -> Response:
    return _proxy_fetch("", request.url.query)


@router.get("/proxy/{subpath:path}")
def proxy_subpath(subpath: str, request: Request) -> Response:
    return _proxy_fetch(subpath, request.url.query)
