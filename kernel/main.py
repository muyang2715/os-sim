from __future__ import annotations

import asyncio
import logging
import os
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, HTTPException, WebSocket, WebSocketDisconnect
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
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
        await engine.handle_irq(IRQEvent(pid=req.pid, device=req.device, status=req.status))
        return engine.snapshot()

    @app.get("/api/compare")
    async def compare_algorithms(policy: Optional[SchedulerPolicy] = None):
        chosen_policy = policy or engine.scheduler.policy
        results = await run_algorithm_comparison(workload_path=engine.workload_path, policy=chosen_policy)
        return JSONResponse({"policy": chosen_policy.value, "results": results})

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
