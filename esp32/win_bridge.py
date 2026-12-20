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
        if any(k in desc for k in ("esp32", "usbmodem", "usbserial", "ttyacm", "ttyusb", "jtag", "cp210", "ch340", "com")):
            if "bluetooth" not in desc and "debug-console" not in desc:
                return p.device
    return None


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
    explicit_port = sys.argv[2] if len(sys.argv) > 2 else None
    print(f"[ESP32 Bridge] 自动热插拔监听已启动 -> MuyokOS: {base}")

    try:
        while True:
            port = explicit_port or find_esp32_port()
            if not port:
                time.sleep(2.0)
                continue

            try:
                ser = serial.Serial(port, 115200, timeout=0.2)
            except Exception:
                time.sleep(2.0)
                continue

            print(f"[ESP32 Bridge] 串口已连接: {port}  <-->  MuyokOS: {base}")
            stop_evt = threading.Event()

            def poll_commands() -> None:
                while not stop_evt.is_set():
                    try:
                        res = get_json(f"{base}/api/plugins/esp32_hub/poll")
                        for cmd in res.get("commands", []):
                            line = json.dumps(cmd) + "\n"
                            ser.write(line.encode("utf-8"))
                            print(f"  -> 下发到 ESP32: {line.strip()}")
                    except Exception:
                        pass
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
                    except Exception:
                        pass
            except Exception:
                print(f"[ESP32 Bridge] 串口已断开 ({port})，等待重新插入...")
            finally:
                stop_evt.set()
                try:
                    ser.close()
                except Exception:
                    pass
                time.sleep(1.5)
    except KeyboardInterrupt:
        print("\n已停止 ESP32 桥接。")


if __name__ == "__main__":
    main()
