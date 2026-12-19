from __future__ import annotations

import asyncio
import json
import logging
from dataclasses import dataclass
from typing import Awaitable, Callable, Optional

logger = logging.getLogger("os_sim.interrupt")


@dataclass
class IRQEvent:
    pid: int
    device: str
    status: str = "OK"
    payload: Optional[str] = None


class InterruptController:
    """Async TCP client/server for sending IO_REQ to Linux Router and receiving IRQ_DONE."""

    def __init__(
        self,
        router_host: str = "127.0.0.1",
        router_port: int = 9000,
        irq_host: str = "0.0.0.0",
        irq_port: int = 9001,
        on_irq: Optional[Callable[[IRQEvent], Awaitable[None]]] = None,
    ) -> None:
        self.router_host = router_host
        self.router_port = router_port
        self.irq_host = irq_host
        self.irq_port = irq_port
        self.on_irq = on_irq
        self._server: Optional[asyncio.AbstractServer] = None
        self.bound_port: Optional[int] = None
        self.last_io_mode: str = "EXTERNAL_TCP"

    async def start(self) -> None:
        if self._server is not None:
            return
        self._server = await asyncio.start_server(self._handle_client, self.irq_host, self.irq_port)
        sockets = self._server.sockets
        if sockets:
            self.bound_port = sockets[0].getsockname()[1]
        logger.info("IRQ listener started on %s:%s", self.irq_host, self.bound_port or self.irq_port)

    async def stop(self) -> None:
        if self._server is not None:
            self._server.close()
            await self._server.wait_closed()
            self._server = None

    async def _handle_client(self, reader: asyncio.StreamReader, writer: asyncio.StreamWriter) -> None:
        peer = writer.get_extra_info("peername")
        try:
            while True:
                line = await reader.readline()
                if not line:
                    break
                text = line.decode("utf-8", errors="replace").strip()
                if not text:
                    continue
                try:
                    msg = json.loads(text)
                except json.JSONDecodeError:
                    logger.warning("Malformed IRQ packet from %s: %s", peer, text)
                    continue

                if msg.get("type") == "IRQ_DONE":
                    event = IRQEvent(
                        pid=int(msg["pid"]),
                        device=str(msg.get("device", "unknown")),
                        status=str(msg.get("status", "OK")),
                        payload=msg.get("payload"),
                    )
                    if self.on_irq is not None:
                        await self.on_irq(event)
        except asyncio.CancelledError:
            raise
        except Exception as exc:
            logger.exception("Error handling IRQ client %s: %s", peer, exc)
        finally:
            writer.close()
            try:
                await writer.wait_closed()
            except Exception:
                pass

    async def send_io_request(
        self,
        pid: int,
        device: str,
        op: str,
        data: Optional[str] = None,
        timeout: float = 1.5,
    ) -> bool:
        """Send IO_REQ JSON packet to the external Linux Router. Returns True if sent."""
        packet = {
            "type": "IO_REQ",
            "pid": pid,
            "device": device,
            "op": op,
            "data": data or "",
        }
        payload = (json.dumps(packet, ensure_ascii=False) + "\n").encode("utf-8")
        try:
            reader, writer = await asyncio.wait_for(
                asyncio.open_connection(self.router_host, self.router_port),
                timeout=timeout,
            )
            writer.write(payload)
            await writer.drain()
            writer.close()
            try:
                await writer.wait_closed()
            except Exception:
                pass
            self.last_io_mode = "EXTERNAL_TCP"
            return True
        except Exception as exc:
            logger.warning(
                "Router %s:%s unreachable (%s); caller may use local fallback",
                self.router_host,
                self.router_port,
                exc,
            )
            self.last_io_mode = "LOCAL_FALLBACK"
            return False
