from __future__ import annotations

import asyncio
import base64
import logging
import os
import socket
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, HTTPException, WebSocket, WebSocketDisconnect
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, Response
from pydantic import BaseModel

from kernel.engine import (
    DEFAULT_WORKLOAD_PATH,
    KernelEngine,
    list_workloads,
    resolve_workload_path,
    run_algorithm_comparison,
)
from kernel.interrupt import InterruptController, IRQEvent
from kernel.models import ReplacementAlgorithm, SchedulerPolicy

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(name)s: %(message)s")
logger = logging.getLogger("os_sim.main")

PROJECT_ROOT = Path(__file__).resolve().parent.parent
MONITOR_INDEX = PROJECT_ROOT / "monitor_ui" / "index.html"


class ResetRequest(BaseModel):
    algorithm: Optional[ReplacementAlgorithm] = None
    policy: Optional[SchedulerPolicy] = None
    tick_interval_ms: Optional[int] = None
    workload_id: Optional[str] = None


class SpawnProcessRequest(BaseModel):
    name: str = "UserTask"
    priority: int = 6
    instructions: List[Dict[str, Any]]


class SpeedRequest(BaseModel):
    tick_interval_ms: int


class ManualIRQRequest(BaseModel):
    pid: int
    device: str = "manual"
    status: str = "OK"
    payload: Optional[str] = None


class KeyboardIORequest(BaseModel):
    text: str


class FileUploadRequest(BaseModel):
    name: str
    data_b64: str


def create_app(
    workload_path: Path = DEFAULT_WORKLOAD_PATH,
    disk_path: str | Path = PROJECT_ROOT / "virtual_disk.img",
    enable_irq_server: Optional[bool] = None,
) -> FastAPI:
    router_host = os.getenv("OS_SIM_ROUTER_HOST", "127.0.0.1")
    router_port = int(os.getenv("OS_SIM_ROUTER_PORT", "9000"))
    irq_host = os.getenv("OS_SIM_IRQ_HOST", "0.0.0.0")
    irq_port = int(os.getenv("OS_SIM_IRQ_PORT", "9001"))

    if enable_irq_server is None:
        enable_irq_server = os.getenv("OS_SIM_DISABLE_IRQ_SERVER", "0") != "1"

    irq_ctrl = InterruptController(
        router_host=router_host,
        router_port=router_port,
        irq_host=irq_host,
        irq_port=irq_port,
    )
    engine = KernelEngine(
        workload_path=workload_path,
        disk_path=disk_path,
        interrupt_controller=irq_ctrl,
        enable_external_io=enable_irq_server,
    )
    irq_ctrl.on_irq = engine.handle_irq

    async def ticker_loop() -> None:
        try:
            while True:
                if engine.running and not engine.all_terminated():
                    await engine.step()
                    await engine.broadcast()
                    await asyncio.sleep(max(0.05, engine.tick_interval_ms / 1000.0))
                else:
                    if engine.running and engine.all_terminated():
                        engine.running = False
                        await engine.broadcast()
                    await asyncio.sleep(0.05)
        except asyncio.CancelledError:
            pass

    @asynccontextmanager
    async def lifespan(app: FastAPI):
        if enable_irq_server:
            await irq_ctrl.start()
        ticker_task = asyncio.create_task(ticker_loop())
        app.state.engine = engine
        app.state.irq_ctrl = irq_ctrl
        try:
            yield
        finally:
            ticker_task.cancel()
            try:
                await ticker_task
            except asyncio.CancelledError:
                pass
            if enable_irq_server:
                await irq_ctrl.stop()

    app = FastAPI(title="OS-Sim Distributed Kernel", version="1.0.0", lifespan=lifespan)
    app.add_middleware(
        CORSMiddleware,
        allow_origins=["*"],
        allow_credentials=True,
        allow_methods=["*"],
        allow_headers=["*"],
    )

    @app.get("/")
    async def root():
        if MONITOR_INDEX.exists():
            return FileResponse(MONITOR_INDEX)
        return {"service": "OS-Sim Kernel", "ws": "/ws/monitor", "api": "/api/state"}

    @app.get("/api/state")
    async def get_state() -> Dict[str, Any]:
        return engine.snapshot()

    @app.post("/api/control/step")
    async def control_step() -> Dict[str, Any]:
        engine.running = False
        snap = await engine.step()
        await engine.broadcast()
        return snap

    @app.post("/api/control/start")
    async def control_start() -> Dict[str, Any]:
        if not engine.all_terminated():
            engine.running = True
        await engine.broadcast()
        return engine.snapshot()

    @app.post("/api/control/pause")
    async def control_pause() -> Dict[str, Any]:
        engine.running = False
        await engine.broadcast()
        return engine.snapshot()

    @app.get("/api/workloads")
    async def get_workloads():
        return {"workloads": list_workloads(), "current": engine.workload_path.stem}

    @app.post("/api/process/spawn")
    async def spawn_process(req: SpawnProcessRequest) -> Dict[str, Any]:
        if not req.instructions:
            raise HTTPException(status_code=400, detail="instructions cannot be empty")
        try:
            engine.spawn_process(name=req.name, instructions=req.instructions, priority=req.priority)
        except Exception as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        await engine.broadcast()
        return engine.snapshot()

    @app.post("/api/control/reset")
    async def control_reset(req: Optional[ResetRequest] = None) -> Dict[str, Any]:
        algo = req.algorithm if req else None
        policy = req.policy if req else None
        wpath = None
        if req and req.workload_id:
            try:
                wpath = resolve_workload_path(req.workload_id)
            except FileNotFoundError as exc:
                raise HTTPException(status_code=404, detail=str(exc)) from exc
        if req and req.tick_interval_ms is not None:
            engine.tick_interval_ms = max(50, min(3000, req.tick_interval_ms))
        engine.load_workload(workload_path=wpath, algorithm=algo, policy=policy)
        await engine.broadcast()
        return engine.snapshot()

    @app.post("/api/control/speed")
    async def control_speed(req: SpeedRequest) -> Dict[str, Any]:
        engine.tick_interval_ms = max(50, min(3000, req.tick_interval_ms))
        await engine.broadcast()
        return engine.snapshot()

    @app.post("/api/irq")
    async def manual_irq(req: ManualIRQRequest) -> Dict[str, Any]:
        await engine.handle_irq(IRQEvent(pid=req.pid, device=req.device, status=req.status, payload=req.payload))
        return engine.snapshot()

    @app.post("/api/io/keyboard")
    async def keyboard_io(req: KeyboardIORequest) -> Dict[str, Any]:
        txt = req.text.strip()
        if not txt:
            raise HTTPException(status_code=400, detail="输入内容不能为空")
        # Prefer waking a process blocked on keyboard; else any blocked process; else spawn KBD-IO process
        target = None
        for p in engine.processes.values():
            if p.state.value == "BLOCKED" and "keyboard" in str(p.blocked_reason or "").lower():
                target = p
                break
        if target is None:
            for p in engine.processes.values():
                if p.state.value == "BLOCKED":
                    target = p
                    break
        if target is not None:
            await engine.handle_irq(
                IRQEvent(pid=target.pid, device="keyboard", status="OK", payload=f"KBD_INPUT: {txt}")
            )
            return {"mode": "wake", "pid": target.pid, "text": txt, "snapshot": engine.snapshot()}

        pcb = engine.spawn_process(
            name=f"KBD-{txt[:10]}",
            priority=9,
            instructions=[
                {"op": "INPUT", "arg": "keyboard", "data": txt},
                {"op": "WRITE", "arg": "0x1A00", "data": txt},
                {"op": "OUTPUT", "arg": "console", "data": f"ECHO: {txt}"},
            ],
        )
        engine.last_io_payload = f"KBD_INPUT: {txt}"
        await engine.broadcast()
        return {"mode": "spawn", "pid": pcb.pid, "text": txt, "snapshot": engine.snapshot()}

    @app.get("/api/compare")
    async def compare_algorithms(policy: Optional[SchedulerPolicy] = None):
        chosen_policy = policy or engine.scheduler.policy
        results = await run_algorithm_comparison(workload_path=engine.workload_path, policy=chosen_policy)
        return JSONResponse({"policy": chosen_policy.value, "results": results})

    # --- Real Homelab Mini-NAS & Hardware Patrol APIs ---
    local_nas_dir = PROJECT_ROOT / "homelab_files"

    @app.get("/api/homelab/status")
    async def homelab_status() -> Dict[str, Any]:
        onecloud_info = engine.disk._rpc({"op": "SYS_INFO"}, timeout=2.0)
        router_online = False
        try:
            with socket.create_connection((irq_ctrl.router_host, irq_ctrl.router_port), timeout=1.0):
                router_online = True
        except Exception:
            router_online = False
        return {
            "onecloud": onecloud_info or {"ok": False, "mode": "LOCAL_FALLBACK"},
            "router": {
                "host": f"{irq_ctrl.router_host}:{irq_ctrl.router_port}",
                "online": router_online,
                "last_telemetry": engine.last_io_payload,
            },
        }

    @app.get("/api/homelab/files")
    async def homelab_list_files() -> Dict[str, Any]:
        if engine.disk.remote_host:
            resp = engine.disk._rpc({"op": "FS_LIST"}, timeout=3.0)
            if resp is not None:
                return {"storage": "玩客云 128G (/mnt/data/os_sim_files)", "files": resp.get("files", [])}
        local_nas_dir.mkdir(parents=True, exist_ok=True)
        items = [
            {"name": p.name, "size": p.stat().st_size, "mtime": "-"}
            for p in sorted(local_nas_dir.iterdir())
            if p.is_file()
        ]
        return {"storage": "本地目录 (homelab_files/)", "files": items}

    @app.post("/api/homelab/files/upload")
    async def homelab_upload_file(req: FileUploadRequest) -> Dict[str, Any]:
        safe_name = Path(req.name).name
        if not safe_name:
            raise HTTPException(status_code=400, detail="Invalid filename")
        if engine.disk.remote_host:
            resp = engine.disk._rpc({"op": "FS_UPLOAD", "name": safe_name, "data": req.data_b64}, timeout=15.0)
            if resp is not None:
                engine._log("IO", f"NAS UPLOAD: '{safe_name}' ({resp.get('size', 0)} B) -> 玩客云 128G")
                await engine.broadcast()
                return resp
        local_nas_dir.mkdir(parents=True, exist_ok=True)
        raw = base64.b64decode(req.data_b64)
        (local_nas_dir / safe_name).write_bytes(raw)
        engine._log("IO", f"NAS UPLOAD: '{safe_name}' ({len(raw)} B) -> 本地目录")
        await engine.broadcast()
        return {"ok": True, "name": safe_name, "size": len(raw)}

    @app.get("/api/homelab/files/download")
    async def homelab_download_file(name: str):
        safe_name = Path(name).name
        if engine.disk.remote_host:
            resp = engine.disk._rpc({"op": "FS_DOWNLOAD", "name": safe_name}, timeout=15.0)
            if resp is not None and isinstance(resp.get("data"), str):
                raw = base64.b64decode(resp["data"])
                return Response(
                    content=raw,
                    media_type="application/octet-stream",
                    headers={"Content-Disposition": f'attachment; filename="{safe_name}"'},
                )
        target = local_nas_dir / safe_name
        if not target.is_file():
            raise HTTPException(status_code=404, detail="File not found")
        return FileResponse(target, filename=safe_name)

    @app.delete("/api/homelab/files")
    async def homelab_delete_file(name: str) -> Dict[str, Any]:
        safe_name = Path(name).name
        if engine.disk.remote_host:
            resp = engine.disk._rpc({"op": "FS_DELETE", "name": safe_name}, timeout=5.0)
            if resp is not None:
                return resp
        target = local_nas_dir / safe_name
        if not target.is_file():
            raise HTTPException(status_code=404, detail="File not found")
        target.unlink()
        return {"ok": True, "name": safe_name}

    @app.post("/api/homelab/router/ping")
    async def homelab_router_ping() -> Dict[str, Any]:
        sent = await irq_ctrl.send_io_request(pid=0, device="tr1200_patrol", op="OUTPUT", data="LED_PATROL")
        return {"sent": sent, "router": f"{irq_ctrl.router_host}:{irq_ctrl.router_port}"}

    @app.websocket("/ws/monitor")
    async def ws_monitor(websocket: WebSocket) -> None:
        await websocket.accept()

        async def send_snapshot(snap: Dict[str, Any]) -> None:
            await websocket.send_json(snap)

        engine.add_listener(send_snapshot)
        try:
            await websocket.send_json(engine.snapshot())
            while True:
                msg = await websocket.receive_json()
                action = msg.get("action")
                if action == "step":
                    engine.running = False
                    await engine.step()
                    await engine.broadcast()
                elif action == "start":
                    if not engine.all_terminated():
                        engine.running = True
                    await engine.broadcast()
                elif action == "pause":
                    engine.running = False
                    await engine.broadcast()
                elif action == "reset":
                    algo_raw = msg.get("algorithm")
                    policy_raw = msg.get("policy")
                    w_id = msg.get("workload_id")
                    algo = ReplacementAlgorithm(algo_raw) if algo_raw else None
                    pol = SchedulerPolicy(policy_raw) if policy_raw else None
                    wpath = resolve_workload_path(w_id) if w_id else None
                    engine.load_workload(workload_path=wpath, algorithm=algo, policy=pol)
                    await engine.broadcast()
                elif action == "speed" and "tick_interval_ms" in msg:
                    engine.tick_interval_ms = max(50, min(3000, int(msg["tick_interval_ms"])))
                    await engine.broadcast()
        except WebSocketDisconnect:
            pass
        finally:
            engine.remove_listener(send_snapshot)

    return app


app = create_app()
