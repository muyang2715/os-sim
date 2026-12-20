"""Capture 8 crisp, full-detail OS-Sim screenshots across ALL 5 UI tabs and kernel modes."""
from __future__ import annotations

import json
import subprocess
import time
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SS = ROOT / "reports" / "screenshots"
SS.mkdir(parents=True, exist_ok=True)
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))
BASE = "http://127.0.0.1:8000"


def post(path: str, payload: dict | None = None) -> dict:
    req = urllib.request.Request(
        f"{BASE}{path}",
        data=json.dumps(payload or {}).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with OPENER.open(req, timeout=5) as resp:
        return json.loads(resp.read().decode("utf-8"))


def snap(out_name: str, query: str = "", w: int = 1440, h: int = 980, wait_ms: int = 3000) -> None:
    url = f"{BASE}/" + (f"?{query}" if query else "")
    subprocess.run(
        [CHROME, "--headless=new", "--disable-gpu", f"--window-size={w},{h}", f"--virtual-time-budget={wait_ms}", f"--screenshot={SS / out_name}", url],
        stderr=subprocess.DEVNULL,
        check=True,
    )


# Clean up old broken crops
for old in ("ossim_1_mlfq_top.png", "ossim_2_mmu_tlb_frames.png", "ossim_3_pcb_gantt_logs.png", "ossim_5_thrash_fifo.png", "ossim_6_thrash_frames.png"):
    (SS / old).unlink(missing_ok=True)

# 1-5: Standard workload (MLFQ + CLOCK) after 18 ticks -> capture ALL 5 dedicated OS-Sim tabs!
post("/api/control/reset", {"workload_id": "default_workload", "algorithm": "CLOCK", "policy": "MLFQ"})
for _ in range(18):
    post("/api/control/step")
    time.sleep(0.04)

snap("ossim_1_overview_mlfq.png", "tab=overview", 1440, 1020, 3000)
snap("ossim_2_memory_tlb.png", "tab=memory", 1440, 1020, 3000)
snap("ossim_3_compare_gantt.png", "tab=compare&run_compare=1", 1440, 1020, 3800)
snap("ossim_4_kernel_logs.png", "tab=logs", 1440, 960, 3000)
snap("ossim_5_homelab_tools.png", "tab=homelab", 1440, 960, 3500)
print("Captured all 5 OS-Sim tabs (overview, memory/TLB, compare/gantt, logs, homelab)")

# 6: Dynamic Priority + LRU
post("/api/control/reset", {"workload_id": "default_workload", "algorithm": "LRU", "policy": "DYNAMIC_PRIORITY"})
for _ in range(12):
    post("/api/control/step")
    time.sleep(0.04)
snap("ossim_6_dynprio_lru.png", "tab=overview", 1440, 1000, 3000)

# 7: I/O Intensive workload (BLOCKED queue waiting on TR1200 Router TCP IRQ)
post("/api/control/reset", {"workload_id": "io_intensive_workload", "algorithm": "CLOCK", "policy": "MLFQ"})
for _ in range(7):
    post("/api/control/step")
    time.sleep(0.04)
snap("ossim_7_io_blocked_tr1200.png", "tab=overview", 1440, 1000, 3000)

# 8: ESP32-S3 Dynamic Process Spawn (PID #6 ESP32-IRQ-1)
post("/api/control/reset", {"workload_id": "default_workload", "algorithm": "CLOCK", "policy": "MLFQ"})
for _ in range(5):
    post("/api/control/step")
post(
    "/api/process/spawn",
    {
        "name": "ESP32-IRQ-1",
        "priority": 1,
        "instructions": [
            {"op": "READ", "arg": "0x0110"},
            {"op": "WRITE", "arg": "0x0220"},
            {"op": "OUTPUT", "arg": "esp32_led", "data": "ESP32_HW_IRQ"},
            {"op": "READ", "arg": "0x0110"},
        ],
    },
)
post("/api/control/step")
snap("ossim_8_esp32_spawn_pid6.png", "tab=overview", 1440, 1020, 3000)
print("Captured ossim_6, ossim_7, ossim_8")
