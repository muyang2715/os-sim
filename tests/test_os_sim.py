from __future__ import annotations

import asyncio
import json
import socket
import threading
import time
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from io_device.router_io_daemon import handle_connection
from io_device.swap_daemon import RemoteSwapStorage, handle_client as handle_swap_client
from kernel.disk import VirtualDisk
from kernel.engine import DEFAULT_WORKLOAD_PATH, KernelEngine, run_algorithm_comparison
from kernel.interrupt import InterruptController
from kernel.main import create_app
from kernel.models import ProcessState, ReplacementAlgorithm, SchedulerPolicy


@pytest.mark.parametrize(
    "algorithm",
    [ReplacementAlgorithm.FIFO, ReplacementAlgorithm.LRU, ReplacementAlgorithm.CLOCK],
)
def test_kernel_core_and_paging_requirements(tmp_path: Path, algorithm: ReplacementAlgorithm) -> None:
    disk_path = tmp_path / f"virtual_disk_{algorithm.value}.img"
    engine = KernelEngine(
        workload_path=DEFAULT_WORKLOAD_PATH,
        disk_path=disk_path,
        interrupt_controller=None,
        fallback_io_ticks=2,
        enable_external_io=False,
    )
    engine.load_workload(algorithm=algorithm, policy=SchedulerPolicy.MLFQ)

    assert len(engine.processes) >= 5

    saw_ready = False
    saw_running = False
    saw_blocked = False

    async def run_all() -> None:
        nonlocal saw_ready, saw_running, saw_blocked
        while not engine.all_terminated() and engine.tick < 300:
            snap = await engine.step()
            for p in snap["processes"]:
                if p["state"] == ProcessState.READY.value:
                    saw_ready = True
                elif p["state"] == ProcessState.RUNNING.value:
                    saw_running = True
                elif p["state"] == ProcessState.BLOCKED.value:
                    saw_blocked = True

    asyncio.run(run_all())

    assert engine.all_terminated()
    assert saw_ready and saw_running and saw_blocked

    distinct_pages = sum(len(p.page_table) for p in engine.processes.values())
    assert distinct_pages >= 10

    mmu_stats = engine.mmu.snapshot()["stats"]
    assert mmu_stats["page_faults"] >= 5
    assert mmu_stats["page_replacements"] >= 3
    assert mmu_stats["dirty_writebacks"] >= 1
    assert engine.disk.disk_writes >= 1
    assert disk_path.exists() and disk_path.stat().st_size > 0


def test_dynamic_priority_scheduler(tmp_path: Path) -> None:
    engine = KernelEngine(
        workload_path=DEFAULT_WORKLOAD_PATH,
        disk_path=tmp_path / "swap.img",
        enable_external_io=False,
    )
    engine.load_workload(algorithm=ReplacementAlgorithm.LRU, policy=SchedulerPolicy.DYNAMIC_PRIORITY)

    async def run_all() -> None:
        while not engine.all_terminated() and engine.tick < 300:
            await engine.step()

    asyncio.run(run_all())
    assert engine.all_terminated()
    assert engine.scheduler.policy == SchedulerPolicy.DYNAMIC_PRIORITY


def test_real_tcp_io_interrupt_roundtrip(tmp_path: Path) -> None:
    async def scenario() -> None:
        irq_ctrl = InterruptController(
            router_host="127.0.0.1",
            router_port=0,
            irq_host="127.0.0.1",
            irq_port=0,
        )
        engine = KernelEngine(
            workload_path=DEFAULT_WORKLOAD_PATH,
            disk_path=tmp_path / "swap_io.img",
            interrupt_controller=irq_ctrl,
            enable_external_io=True,
        )
        irq_ctrl.on_irq = engine.handle_irq
        await irq_ctrl.start()
        assert irq_ctrl.bound_port is not None

        # Start minimal router_io_daemon socket server on ephemeral port
        srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        srv.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        srv.bind(("127.0.0.1", 0))
        srv.listen(8)
        router_port = srv.getsockname()[1]
        irq_ctrl.router_port = router_port

        stop_flag = threading.Event()
        manual_lock = threading.Lock()

        def router_loop() -> None:
            srv.settimeout(0.2)
            while not stop_flag.is_set():
                try:
                    conn, addr = srv.accept()
                except socket.timeout:
                    continue
                threading.Thread(
                    target=handle_connection,
                    args=(conn, addr, "127.0.0.1", irq_ctrl.bound_port, 0.05, False, manual_lock),
                    daemon=True,
                ).start()

        t = threading.Thread(target=router_loop, daemon=True)
        t.start()

        try:
            # Step until at least one process executes INPUT/OUTPUT and blocks via real TCP
            blocked_pid = None
            for _ in range(15):
                await engine.step()
                if engine.scheduler.blocked_queue:
                    blocked_pid = engine.scheduler.blocked_queue[0]
                    break
            assert blocked_pid is not None
            assert irq_ctrl.last_io_mode == "EXTERNAL_TCP"

            # Wait for real IRQ_DONE over TCP to unblock the process
            deadline = time.monotonic() + 3.0
            while time.monotonic() < deadline:
                if engine.processes[blocked_pid].state != ProcessState.BLOCKED:
                    break
                await asyncio.sleep(0.05)

            assert engine.processes[blocked_pid].state == ProcessState.READY
        finally:
            stop_flag.set()
            srv.close()
            await irq_ctrl.stop()

    asyncio.run(scenario())


def test_fastapi_endpoints_and_websocket(tmp_path: Path) -> None:
    app = create_app(
        workload_path=DEFAULT_WORKLOAD_PATH,
        disk_path=tmp_path / "api_swap.img",
        enable_irq_server=False,
    )
    with TestClient(app) as client:
        res = client.get("/api/state")
        assert res.status_code == 200
        assert res.json()["tick"] == 0

        step_res = client.post("/api/control/step")
        assert step_res.status_code == 200
        assert step_res.json()["tick"] == 1

        cmp_res = client.get("/api/compare")
        assert cmp_res.status_code == 200
        algos = [r["algorithm"] for r in cmp_res.json()["results"]]
        assert algos == ["FIFO", "LRU", "CLOCK"]

        reset_res = client.post("/api/control/reset", json={"algorithm": "CLOCK", "policy": "MLFQ"})
        assert reset_res.status_code == 200
        assert reset_res.json()["tick"] == 0
        assert reset_res.json()["mmu"]["algorithm"] == "CLOCK"

        with client.websocket_connect("/ws/monitor") as ws:
            init_msg = ws.receive_json()
            assert init_msg["tick"] == 0
            ws.send_json({"action": "step"})
            next_msg = ws.receive_json()
            assert next_msg["tick"] == 1

        # New endpoints: workloads list, workload switch, and dynamic process spawn
        wl_res = client.get("/api/workloads")
        assert wl_res.status_code == 200
        wl_ids = {w["id"] for w in wl_res.json()["workloads"]}
        assert {"default_workload", "thrashing_workload", "io_intensive_workload"}.issubset(wl_ids)

        sw_res = client.post("/api/control/reset", json={"workload_id": "thrashing_workload", "algorithm": "LRU"})
        assert sw_res.status_code == 200
        assert sw_res.json()["workload_id"] == "thrashing_workload"

        sp_res = client.post(
            "/api/process/spawn",
            json={
                "name": "DynamicJob",
                "priority": 9,
                "instructions": [{"op": "WRITE", "arg": "0x1A00"}, {"op": "READ", "arg": "0x1A04"}],
            },
        )
        assert sp_res.status_code == 200
        assert any(p["name"] == "DynamicJob" for p in sp_res.json()["processes"])
        step_after_spawn = client.post("/api/control/step")
        assert step_after_spawn.status_code == 200
        frames = step_after_spawn.json()["mmu"]["frames"]
        assert any(f["valid"] and "preview" in f for f in frames)


def test_remote_swap_block_server_roundtrip(tmp_path: Path) -> None:
    remote_img = tmp_path / "onecloud_128g_swap.img"
    storage = RemoteSwapStorage(image_path=remote_img)

    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    srv.bind(("127.0.0.1", 0))
    srv.listen(8)
    port = srv.getsockname()[1]
    stop_flag = threading.Event()

    def serve_loop() -> None:
        srv.settimeout(0.2)
        while not stop_flag.is_set():
            try:
                conn, addr = srv.accept()
            except socket.timeout:
                continue
            threading.Thread(target=handle_swap_client, args=(conn, addr, storage), daemon=True).start()

    t = threading.Thread(target=serve_loop, daemon=True)
    t.start()
    try:
        disk = VirtualDisk(
            image_path=tmp_path / "fallback.img",
            remote_host="127.0.0.1",
            remote_port=port,
        )
        assert disk.storage_mode == "REMOTE_128G_TCP"
        slot = disk.allocate_swap_slot(pid=1, vpn=3)
        payload = b"DIRTY_PAGE_FROM_KERNEL_[W@t=9]"
        disk.write_page(slot, payload)
        read_back = disk.read_page(slot)
        assert read_back.startswith(payload)
        assert payload in remote_img.read_bytes()

        # Verify real Mini-NAS & SYS_INFO RPCs
        info = disk._rpc({"op": "SYS_INFO"})
        assert info is not None and info["ok"] is True
        import base64 as b64
        up = disk._rpc({"op": "FS_UPLOAD", "name": "hello.txt", "data": b64.b64encode(b"real_nas_data").decode()})
        assert up is not None and up["ok"] is True
        lst = disk._rpc({"op": "FS_LIST"})
        assert lst is not None and any(f["name"] == "hello.txt" for f in lst["files"])
        dl = disk._rpc({"op": "FS_DOWNLOAD", "name": "hello.txt"})
        assert dl is not None and b64.b64decode(dl["data"]) == b"real_nas_data"
        rm = disk._rpc({"op": "FS_DELETE", "name": "hello.txt"})
        assert rm is not None and rm["ok"] is True
    finally:
        stop_flag.set()
        srv.close()
