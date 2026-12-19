#!/usr/bin/env python3
"""
OS-Sim Full-Screen Terminal TUI Monitor (curses + websockets).
Works over SSH or directly on a Linux HDMI TTY console (e.g. OneCloud / Cloud Server).
"""

from __future__ import annotations

import argparse
import asyncio
import curses
import json
from typing import Any, Dict, Optional

import websockets

ALGOS = ["LRU", "FIFO", "CLOCK"]
POLICIES = ["MLFQ", "DYNAMIC_PRIORITY"]


class TUIState:
    def __init__(self) -> None:
        self.snap: Optional[Dict[str, Any]] = None
        self.status: str = "Connecting..."
        self.algo_idx: int = 0
        self.policy_idx: int = 0


def safe_addstr(win: curses.window, y: int, x: int, text: str, attr: int = 0) -> None:
    max_y, max_x = win.getmaxyx()
    if y < 0 or y >= max_y or x >= max_x:
        return
    clipped = text[: max(0, max_x - x - 1)]
    if clipped:
        try:
            win.addstr(y, x, clipped, attr)
        except curses.error:
            pass


def draw_dashboard(stdscr: curses.window, state: TUIState) -> None:
    stdscr.erase()
    max_y, max_x = stdscr.getmaxyx()

    c_cyan = curses.color_pair(1) | curses.A_BOLD
    c_green = curses.color_pair(2) | curses.A_BOLD
    c_amber = curses.color_pair(3) | curses.A_BOLD
    c_red = curses.color_pair(4) | curses.A_BOLD
    c_muted = curses.color_pair(5)

    snap = state.snap
    if snap is None:
        safe_addstr(stdscr, 1, 2, f"OS-Sim Terminal Monitor | {state.status}", c_cyan)
        safe_addstr(stdscr, 3, 2, "Controls: [Space] Run/Pause | [s] Step | [r] Reset | [a] Algo | [p] Policy | [q] Quit", c_muted)
        stdscr.refresh()
        return

    mmu = snap["mmu"]
    stats = mmu["stats"]
    sched = snap["scheduler"]
    summary = snap["summary"]

    # Header
    run_flag = "RUNNING" if snap["running"] else ("DONE" if snap["all_terminated"] else "PAUSED")
    hdr = (
        f" OS-Sim TUI | Tick:{snap['tick']:>3} | {run_flag:<7} | IO:{snap['io_mode']} "
        f"| Sched:{sched['policy']} | MMU:{mmu['algorithm']} | CPU:{summary['cpu_utilization']}% "
    )
    safe_addstr(stdscr, 0, 0, hdr.ljust(max_x - 1), curses.A_REVERSE | c_cyan)

    kpi = (
        f"TLB Hit:{stats['tlb_hit_rate']}% ({stats['tlb_hits']}/{stats['total_accesses']})  "
        f"Faults:{stats['page_faults']} ({stats['page_fault_rate']}%)  "
        f"Repl:{stats['page_replacements']}  DirtyWB:{stats['dirty_writebacks']}  "
        f"AvgWait/Turn:{summary['avg_wait_time']}/{summary['avg_turnaround_time']}"
    )
    safe_addstr(stdscr, 1, 1, kpi, c_green if not snap["all_terminated"] else c_cyan)

    # Queues
    if sched["policy"] == "MLFQ":
        q_str = (
            f"RUN: P{sched['running_pid'] or '-'} | "
            f"L0:{sched['mlfq_queues'][0]} L1:{sched['mlfq_queues'][1]} L2:{sched['mlfq_queues'][2]} | "
            f"BLK:{sched['blocked_queue']}"
        )
    else:
        q_str = (
            f"RUN: P{sched['running_pid'] or '-'} | READY:{sched['ready_queue']} | BLK:{sched['blocked_queue']}"
        )
    safe_addstr(stdscr, 2, 1, q_str, c_amber)

    # PCB Table
    row = 4
    safe_addstr(stdscr, row, 1, "PID  NAME             STATE       Q/PRIO  PC     CUR_INSTR           FAULTS", c_cyan)
    row += 1
    for p in snap["processes"][:8]:
        if row >= max_y - 10:
            break
        instr = p["current_instruction"]
        instr_s = f"{instr['op']} {instr['arg']}" if instr else "DONE"
        line = (
            f"P{p['pid']:<3} {p['name']:<16} {p['state']:<11} "
            f"L{p['queue_level']}/p{p['priority']:<4} {p['pc']:>2}/{p['total_instructions']:<3} "
            f"{instr_s:<19} {p['metrics']['page_faults']}"
        )
        col = c_green if p["state"] == "RUNNING" else (c_amber if p["state"] == "BLOCKED" else 0)
        safe_addstr(stdscr, row, 1, line, col)
        row += 1

    # Physical Frames & TLB
    row += 1
    if row < max_y - 6:
        safe_addstr(stdscr, row, 1, "PHYSICAL FRAMES & TLB:", c_cyan)
        row += 1
        frame_cells = []
        for f in mmu["frames"]:
            hand = "*" if f.get("clock_hand") else ""
            if f["valid"]:
                frame_cells.append(f"[#{f['frame_num']}{hand}:P{f['pid']}v{f['vpn']} D{int(f['dirty'])}R{int(f['referenced'])}]")
            else:
                frame_cells.append(f"[#{f['frame_num']}{hand}:FREE]")
        safe_addstr(stdscr, row, 1, " ".join(frame_cells), c_green)
        row += 1
        tlb_cells = [f"P{e['pid']}v{e['vpn']}->#{e['frame_num']}" for e in mmu["tlb"]]
        safe_addstr(stdscr, row, 1, f"TLB({len(tlb_cells)}/{mmu['tlb_capacity']}): " + (" | ".join(tlb_cells) or "empty"), c_muted)
        row += 1

    # Gantt recent
    if row < max_y - 4:
        gantt_s = " ".join(f"P{g['pid']}" if g["pid"] else ".." for g in snap["gantt"][-20:])
        safe_addstr(stdscr, row, 1, f"GANTT: {gantt_s}", c_cyan)
        row += 1

    # Event Logs
    if row < max_y - 2:
        safe_addstr(stdscr, row, 1, "EVENT LOG:", c_cyan)
        row += 1
        avail = max(1, max_y - row - 2)
        for log in snap["logs"][-avail:]:
            lvl = log["level"]
            col = c_red if lvl == "FAULT" else (c_amber if lvl in ("IO", "IRQ") else c_muted)
            safe_addstr(stdscr, row, 1, f"[t={log['tick']:03d}][{lvl}] {log['message']}", col)
            row += 1

    footer = " [Space] Run/Pause  [s] Step +1  [r] Reset  [a] Switch Algo  [p] Switch Policy  [q] Quit "
    safe_addstr(stdscr, max_y - 1, 0, footer.ljust(max_x - 1), curses.A_REVERSE)
    stdscr.refresh()


async def tui_loop(stdscr: curses.window, ws_url: str) -> None:
    curses.curs_set(0)
    curses.start_color()
    curses.use_default_colors()
    curses.init_pair(1, curses.COLOR_CYAN, -1)
    curses.init_pair(2, curses.COLOR_GREEN, -1)
    curses.init_pair(3, curses.COLOR_YELLOW, -1)
    curses.init_pair(4, curses.COLOR_RED, -1)
    curses.init_pair(5, curses.COLOR_WHITE, -1)
    stdscr.nodelay(True)

    state = TUIState()
    draw_dashboard(stdscr, state)

    try:
        async with websockets.connect(ws_url) as ws:
            state.status = f"Connected to {ws_url}"

            async def receiver() -> None:
                async for raw in ws:
                    state.snap = json.loads(raw)
                    draw_dashboard(stdscr, state)

            recv_task = asyncio.create_task(receiver())
            try:
                while not recv_task.done():
                    ch = stdscr.getch()
                    if ch != -1:
                        if ch in (ord("q"), ord("Q")):
                            break
                        elif ch == ord(" "):
                            act = "pause" if (state.snap and state.snap["running"]) else "start"
                            await ws.send(json.dumps({"action": act}))
                        elif ch in (ord("s"), ord("S"), curses.KEY_RIGHT):
                            await ws.send(json.dumps({"action": "step"}))
                        elif ch in (ord("r"), ord("R")):
                            await ws.send(
                                json.dumps(
                                    {
                                        "action": "reset",
                                        "algorithm": ALGOS[state.algo_idx],
                                        "policy": POLICIES[state.policy_idx],
                                    }
                                )
                            )
                        elif ch in (ord("a"), ord("A")):
                            state.algo_idx = (state.algo_idx + 1) % len(ALGOS)
                            await ws.send(
                                json.dumps(
                                    {
                                        "action": "reset",
                                        "algorithm": ALGOS[state.algo_idx],
                                        "policy": POLICIES[state.policy_idx],
                                    }
                                )
                            )
                        elif ch in (ord("p"), ord("P")):
                            state.policy_idx = (state.policy_idx + 1) % len(POLICIES)
                            await ws.send(
                                json.dumps(
                                    {
                                        "action": "reset",
                                        "algorithm": ALGOS[state.algo_idx],
                                        "policy": POLICIES[state.policy_idx],
                                    }
                                )
                            )
                    await asyncio.sleep(0.05)
            finally:
                recv_task.cancel()
    except Exception as exc:
        state.status = f"Connection error: {exc}"
        draw_dashboard(stdscr, state)
        await asyncio.sleep(2.5)


def main() -> None:
    parser = argparse.ArgumentParser(description="OS-Sim Terminal TUI Monitor")
    parser.add_argument("--ws", default="ws://127.0.0.1:8000/ws/monitor", help="Kernel WebSocket URL")
    args = parser.parse_args()
    curses.wrapper(lambda stdscr: asyncio.run(tui_loop(stdscr, args.ws)))


if __name__ == "__main__":
    main()
