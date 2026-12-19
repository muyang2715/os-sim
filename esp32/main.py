"""
MuyokOS / OS-Sim Hardware Peripheral Firmware for ESP32-S3-WROOM-1 (MicroPython)
- Onboard RGB WS2812 LED: GPIO 48 (DevKitC-1 v1.0) or GPIO 38 (v1.1)
- Onboard BOOT Button: GPIO 0 (active low) -> emits real Hardware IRQ JSON over USB Serial
- Reports MCU temperature & free heap every 2s
"""
import gc
import json
import sys
import time
import uselect
import esp32
from machine import Pin
from neopixel import NeoPixel

# Drive both GPIO48 (DevKitC-1 v1.0) and GPIO38 (v1.1 / YD-ESP32-S3) so RGB lights up on all revisions
RGB_PINS = (48, 38)
BOOT_PIN = 0

nps = [NeoPixel(Pin(p, Pin.OUT), 1) for p in RGB_PINS]
btn = Pin(BOOT_PIN, Pin.IN, Pin.PULL_UP)
cur_rgb = [0, 32, 16]


def set_rgb(r, g, b):
    global cur_rgb
    cur_rgb = [max(0, min(255, int(r))), max(0, min(255, int(g))), max(0, min(255, int(b)))]
    # Cap brightness slightly so it looks crisp on camera without blinding
    val = (cur_rgb[0] // 2, cur_rgb[1] // 2, cur_rgb[2] // 2)
    for np in nps:
        np[0] = val
        np.write()


def emit(obj):
    try:
        sys.stdout.write(json.dumps(obj) + "\n")
    except Exception:
        pass


def handle_cmd(line):
    try:
        msg = json.loads(line)
    except Exception:
        return
    cmd = msg.get("cmd")
    if cmd == "rgb":
        set_rgb(msg.get("r", 0), msg.get("g", 0), msg.get("b", 0))
    elif cmd == "mode":
        st = msg.get("state", "idle")
        palette = {
            "running": (0, 120, 255),
            "fault": (255, 30, 30),
            "io": (255, 180, 0),
            "idle": (0, 200, 90),
            "off": (0, 0, 0),
        }
        set_rgb(*palette.get(st, (0, 200, 90)))
    elif cmd == "blink":
        r, g, b = msg.get("r", 255), msg.get("g", 80), msg.get("b", 0)
        old = list(cur_rgb)
        for _ in range(int(msg.get("times", 3))):
            set_rgb(r, g, b)
            time.sleep_ms(120)
            set_rgb(0, 0, 0)
            time.sleep_ms(100)
        set_rgb(*old)
    emit({"event": "ack", "cmd": cmd, "rgb": cur_rgb})


# Boot flash: green
set_rgb(0, 180, 90)
emit({"event": "boot", "board": "ESP32-S3-WROOM-1", "rgb_pins": list(RGB_PINS)})

poller = uselect.poll()
poller.register(sys.stdin, uselect.POLLIN)

last_btn = 1
last_btn_ms = 0
last_tel_ms = time.ticks_ms()

while True:
    now = time.ticks_ms()

    # 1. Physical BOOT button -> Hardware IRQ
    val = btn.value()
    if last_btn == 1 and val == 0 and time.ticks_diff(now, last_btn_ms) > 280:
        last_btn_ms = now
        old = list(cur_rgb)
        set_rgb(255, 255, 255)
        emit({"event": "irq", "source": "ESP32-S3 BOOT", "uptime_s": now // 1000})
        time.sleep_ms(90)
        set_rgb(*old)
    last_btn = val

    # 2. Non-blocking USB Serial command input
    if poller.poll(20):
        line = sys.stdin.readline()
        if line:
            handle_cmd(line.strip())

    # 3. Telemetry every 2 seconds
    if time.ticks_diff(now, last_tel_ms) >= 2000:
        last_tel_ms = now
        try:
            temp_c = round(esp32.mcu_temperature(), 1)
        except Exception:
            temp_c = None
        emit({
            "event": "telemetry",
            "temp_c": temp_c,
            "free_kb": round(gc.mem_free() / 1024, 1),
            "rgb": cur_rgb,
        })
