"""
Classroom Windows <-> Studio MuyokOS USB Serial Bridge for ESP32-S3-WROOM-1.
Usage on Windows (classroom):
    pip install pyserial
    python esp32/win_bridge.py http://10.44.95.85:8088
Optional explicit COM port:
    python esp32/win_bridge.py http://10.44.95.85:8088 COM4
"""
from __future__ import annotations

import json
import sys
import threading
import time
import urllib.request

try:
    import serial
    import serial.tools.list_ports
except ImportError:
    print("请先安装串口库: pip install pyserial")
    sys.exit(1)


def find_esp32_port() -> str | None:
    ports = list(serial.tools.list_ports.comports())
    for p in ports:
        desc = f"{p.device} {p.description} {p.hwid}".lower()
        if any(k in desc for k in ("esp32", "usb", "jtag", "cp210", "ch340", "modem", "acm")):
            return p.device
    return ports[0].device if ports else None


_DIRECT_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def post_json(url: str, payload: dict) -> None:
    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(url, data=data, headers={"Content-Type": "application/json"}, method="POST")
    with _DIRECT_OPENER.open(req, timeout=3) as resp:
        resp.read()


def get_json(url: str) -> dict:
    with _DIRECT_OPENER.open(url, timeout=3) as resp:
        return json.loads(resp.read().decode("utf-8"))


def main() -> None:
    base = (sys.argv[1] if len(sys.argv) > 1 else "http://10.44.95.85:8088").rstrip("/")
    port = sys.argv[2] if len(sys.argv) > 2 else find_esp32_port()
    if not port:
        print("未检测到 ESP32-S3 串口，请确认 Type-C 数据线已插好。")
        sys.exit(1)

    print(f"[ESP32 Bridge] 串口: {port}  <-->  MuyokOS: {base}")
    ser = serial.Serial(port, 115200, timeout=0.2)
    stop_evt = threading.Event()

    def poll_commands() -> None:
        while not stop_evt.is_set():
            try:
                res = get_json(f"{base}/api/plugins/esp32_hub/poll")
                for cmd in res.get("commands", []):
                    line = json.dumps(cmd) + "\n"
                    ser.write(line.encode("utf-8"))
                    print(f"  -> 下发到 ESP32: {line.strip()}")
            except Exception as exc:
                print(f"  [poll 警告] {exc}")
            time.sleep(0.35)

    t = threading.Thread(target=poll_commands, daemon=True)
    t.start()

    try:
        while True:
            raw = ser.readline().decode("utf-8", errors="ignore").strip()
            if not raw or not raw.startswith("{"):
                continue
            try:
                ev = json.loads(raw)
                ev["via"] = f"bridge:{port}"
                post_json(f"{base}/api/plugins/esp32_hub/ingest", ev)
                if ev.get("event") == "irq":
                    print("  ★ 物理按键中断已上报至工作室 MuyokOS / OS-Sim！")
            except Exception as exc:
                print(f"  [上报警告] {exc}")
    except KeyboardInterrupt:
        print("\n已停止 ESP32 桥接。")
    finally:
        stop_evt.set()
        ser.close()


if __name__ == "__main__":
    main()
