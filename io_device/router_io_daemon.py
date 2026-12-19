#!/usr/bin/env python3
"""
External I/O Device Simulator for Linux Router (zero third-party dependencies).
Listens for IO_REQ JSON packets from the OS-Sim Kernel, simulates hardware delay
or waits for manual confirmation, and sends back IRQ_DONE packets.
"""

from __future__ import annotations

import argparse
import json
import os
import socket
import threading
import time
from typing import Any, Dict, Optional


def read_router_load() -> str:
    """Read real Linux load average if running on Linux (/proc/loadavg)."""
    try:
        with open("/proc/loadavg", "r", encoding="utf-8") as f:
            return f.read().strip()
    except OSError:
        return f"pid={os.getpid()} (simulated-device)"


def send_irq_done(
    kernel_host: str,
    kernel_port: int,
    pid: int,
    device: str,
    status: str = "OK",
    payload: Optional[str] = None,
) -> None:
    packet = {
        "type": "IRQ_DONE",
        "pid": pid,
        "device": device,
        "status": status,
        "payload": payload or read_router_load(),
    }
    raw = (json.dumps(packet, ensure_ascii=False) + "\n").encode("utf-8")
    with socket.create_connection((kernel_host, kernel_port), timeout=5.0) as sock:
        sock.sendall(raw)
    print(f"[IRQ_DONE -> {kernel_host}:{kernel_port}] pid={pid} device={device} status={status}")


def process_request(
    req: Dict[str, Any],
    kernel_host: str,
    kernel_port: int,
    delay: float,
    manual: bool,
    manual_lock: threading.Lock,
) -> None:
    if req.get("type") != "IO_REQ":
        return

    pid = int(req["pid"])
    device = str(req.get("device", "router_dev"))
    op = str(req.get("op", "OUTPUT"))
    data = str(req.get("data", ""))

    print(f"[IO_REQ] pid={pid} device={device} op={op} data={data!r}")
    if manual:
        with manual_lock:
            input(f"  >>> Press [Enter] to fire IRQ_DONE for P{pid} ({device})...")
    elif delay > 0:
        time.sleep(delay)

    try:
        send_irq_done(kernel_host, kernel_port, pid=pid, device=device)
    except Exception as exc:
        print(f"[ERROR] Failed to send IRQ_DONE to {kernel_host}:{kernel_port}: {exc}")


def handle_connection(
    conn: socket.socket,
    addr: tuple[str, int],
    kernel_host: str,
    kernel_port: int,
    delay: float,
    manual: bool,
    manual_lock: threading.Lock,
) -> None:
    with conn:
        buf = b""
        while True:
            chunk = conn.recv(4096)
            if not chunk:
                break
            buf += chunk
            while b"\n" in buf:
                line, buf = buf.split(b"\n", 1)
                text = line.decode("utf-8", errors="replace").strip()
                if not text:
                    continue
                try:
                    req = json.loads(text)
                except json.JSONDecodeError:
                    print(f"[WARN] Invalid JSON from {addr}: {text}")
                    continue
                threading.Thread(
                    target=process_request,
                    args=(req, kernel_host, kernel_port, delay, manual, manual_lock),
                    daemon=True,
                ).start()


def run_daemon(
    host: str = "0.0.0.0",
    port: int = 9000,
    kernel_host: str = "127.0.0.1",
    kernel_port: int = 9001,
    delay: float = 1.2,
    manual: bool = False,
) -> None:
    manual_lock = threading.Lock()
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    srv.bind((host, port))
    srv.listen(32)
    mode_str = "MANUAL [Enter]" if manual else f"AUTO ({delay:.2f}s delay)"
    print(f"OS-Sim Router I/O Daemon listening on {host}:{port} -> Kernel IRQ {kernel_host}:{kernel_port} [{mode_str}]")
    try:
        while True:
            conn, addr = srv.accept()
            threading.Thread(
                target=handle_connection,
                args=(conn, addr, kernel_host, kernel_port, delay, manual, manual_lock),
                daemon=True,
            ).start()
    except KeyboardInterrupt:
        print("\nShutting down Router I/O Daemon.")
    finally:
        srv.close()


def main() -> None:
    parser = argparse.ArgumentParser(description="OS-Sim Linux Router External I/O Device Daemon")
    parser.add_argument("--host", default="0.0.0.0", help="Bind host for IO_REQ listener")
    parser.add_argument("--port", type=int, default=9000, help="Bind port for IO_REQ listener")
    parser.add_argument("--kernel-host", default="127.0.0.1", help="Ubuntu Kernel host for IRQ_DONE")
    parser.add_argument("--kernel-port", type=int, default=9001, help="Ubuntu Kernel IRQ TCP port")
    parser.add_argument("--delay", type=float, default=1.2, help="Simulated I/O latency in seconds")
    parser.add_argument("--manual", action="store_true", help="Wait for Enter key before firing IRQ_DONE")
    args = parser.parse_args()
    run_daemon(
        host=args.host,
        port=args.port,
        kernel_host=args.kernel_host,
        kernel_port=args.kernel_port,
        delay=args.delay,
        manual=args.manual,
    )


if __name__ == "__main__":
    main()
