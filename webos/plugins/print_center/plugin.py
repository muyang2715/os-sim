from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import tempfile
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import APIRouter, HTTPException, Query, Request
from pydantic import BaseModel

from webos.auth import INTERNAL_TOKEN

router = APIRouter()

DATA_FILE = Path(__file__).resolve().parent / "history.json"
OSSIM_BASE = os.getenv("OS_SIM_KERNEL_URL", "http://127.0.0.1:8000")
WEBOS_BASE = os.getenv("MUYOK_SELF_URL", "http://127.0.0.1:8088")

_NO_PROXY = urllib.request.build_opener(urllib.request.ProxyHandler({}))
_PAGE_RANGE_RE = re.compile(r"^[0-9,\-\s]+$")
_JOB_ID_RE = re.compile(r"^[A-Za-z0-9_.-]+-\d+$")
_VALID_SIDES = {"one-sided", "two-sided-long-edge", "two-sided-short-edge"}


class DrivePrintReq(BaseModel):
    filename: str
    printer: str = ""
    copies: int = 1
    sides: str = "two-sided-long-edge"
    page_ranges: str = ""
    sync_ossim: bool = True


class TextPrintReq(BaseModel):
    title: str = "MuyokOS 打印测试页"
    content: str
    printer: str = ""
    copies: int = 1
    sides: str = "one-sided"
    sync_ossim: bool = True


class CancelJobReq(BaseModel):
    job_id: str


def _load_history() -> List[Dict[str, Any]]:
    if not DATA_FILE.is_file():
        return []
    try:
        return json.loads(DATA_FILE.read_text(encoding="utf-8"))
    except Exception:
        return []


def _append_history(entry: Dict[str, Any]) -> None:
    hist = _load_history()
    hist.insert(0, entry)
    DATA_FILE.write_text(json.dumps(hist[:30], ensure_ascii=False, indent=2), encoding="utf-8")


def _list_printers() -> Dict[str, Any]:
    """Query macOS CUPS printers via lpstat with LC_ALL=C for stable parsing."""
    env = {**os.environ, "LC_ALL": "C"}
    printers: List[Dict[str, Any]] = []
    default_printer = ""
    uris: Dict[str, str] = {}

    try:
        rv = subprocess.run(["lpstat", "-v"], capture_output=True, text=True, timeout=5, env=env)
        for line in rv.stdout.splitlines():
            s = line.strip()
            m = re.match(r"device for ([^:]+):\s*(.+)", s) or re.match(r"用于([^的]+)的设备[：:]\s*(.+)", s)
            if m:
                uris[m.group(1).strip()] = m.group(2).strip()
    except Exception:
        pass

    try:
        rp = subprocess.run(["lpstat", "-p", "-d"], capture_output=True, text=True, timeout=5, env=env)
        for line in rp.stdout.splitlines():
            s = line.strip()
            dm = re.match(r"system default destination:\s*(.+)", s) or re.match(r"系统默认目的位置[：:]\s*(.+)", s)
            if dm:
                default_printer = dm.group(1).strip()
                continue
            pm = re.match(r"printer\s+(\S+)\s+(.+)", s) or re.match(r"打印机([A-Za-z0-9_.-]+)\s*(.+)", s)
            if pm:
                name = pm.group(1).strip()
                desc = pm.group(2).strip()
                low = desc.lower()
                if "disabled" in low or "停用" in desc or "暂停" in desc:
                    state = "disabled"
                elif "now printing" in low or "正在打印" in desc:
                    state = "printing"
                elif "is idle" in low or "闲置" in desc:
                    state = "idle"
                else:
                    state = "ready"
                printers.append(
                    {
                        "name": name,
                        "state": state,
                        "raw_status": desc,
                        "uri": uris.get(name, ""),
                        "is_default": False,
                    }
                )
    except Exception as exc:
        return {"printers": [], "default": "", "error": str(exc)}

    for p in printers:
        if p["name"] == default_printer:
            p["is_default"] = True

    return {"printers": printers, "default": default_printer}


def _list_queue() -> List[Dict[str, Any]]:
    env = {**os.environ, "LC_ALL": "C"}
    jobs: List[Dict[str, Any]] = []
    try:
        r = subprocess.run(["lpstat", "-o"], capture_output=True, text=True, timeout=5, env=env)
        for line in r.stdout.splitlines():
            parts = line.strip().split()
            if len(parts) >= 3:
                jobs.append(
                    {
                        "job_id": parts[0],
                        "user": parts[1],
                        "size": parts[2],
                        "submitted": " ".join(parts[3:]),
                    }
                )
    except Exception:
        pass
    return jobs


def _inject_ossim_printer_job(title: str) -> bool:
    """Optionally spawn a matching OUTPUT printer process in OS-Sim kernel."""
    try:
        payload = json.dumps(
            {
                "name": f"PRINT-{title[:16]}",
                "priority": 1,
                "pages": 2,
                "instructions": [
                    {"op": "COMPUTE", "arg": "1"},
                    {"op": "OUTPUT", "arg": "printer", "data": f"SPOOL:{title[:32]}"},
                    {"op": "COMPUTE", "arg": "1"},
                ],
            }
        ).encode("utf-8")
        req = urllib.request.Request(
            f"{OSSIM_BASE}/api/processes",
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with _NO_PROXY.open(req, timeout=2.5) as resp:
            return resp.status < 300
    except Exception:
        return False


def _submit_to_cups(
    file_path: Path,
    title: str,
    printer: str,
    copies: int,
    sides: str,
    page_ranges: str,
    sync_ossim: bool,
    source: str,
) -> Dict[str, Any]:
    info = _list_printers()
    valid_names = {p["name"] for p in info["printers"]}
    target_printer = printer.strip() or info["default"]
    if not target_printer or target_printer not in valid_names:
        raise HTTPException(status_code=400, detail="未找到可用的目标打印机")

    copies = max(1, min(20, int(copies)))
    if sides not in _VALID_SIDES:
        sides = "one-sided"

    cmd = ["lp", "-d", target_printer, "-n", str(copies), "-o", f"sides={sides}", "-t", title[:60]]
    pr = page_ranges.strip()
    if pr:
        if not _PAGE_RANGE_RE.match(pr):
            raise HTTPException(status_code=400, detail="页码范围格式无效，示例：1-3,5")
        cmd += ["-P", pr]
    cmd.append(str(file_path))

    env = {**os.environ, "LC_ALL": "C"}
    r = subprocess.run(cmd, capture_output=True, text=True, timeout=15, env=env)
    if r.returncode != 0:
        raise HTTPException(status_code=500, detail=f"CUPS 提交失败：{r.stderr.strip() or r.stdout.strip()}")

    out = r.stdout.strip()
    m = re.search(r"(?:request id is|请求\s*id\s*是)\s*(\S+)", out, re.IGNORECASE)
    job_id = m.group(1).rstrip("（）().,") if m else out

    ossim_ok = _inject_ossim_printer_job(title) if sync_ossim else False
    rec = {
        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "job_id": job_id,
        "title": title,
        "printer": target_printer,
        "copies": copies,
        "sides": sides,
        "page_ranges": pr or "全部",
        "source": source,
        "ossim_synced": ossim_ok,
    }
    _append_history(rec)
    return {"ok": True, "job": rec, "raw": out}


def _render_text_to_png(title: str, content: str, out_path: Path) -> bool:
    """Render UTF-8/CJK text cleanly to an A4-proportioned PNG via Pillow so CUPS never garbles Chinese."""
    try:
        from PIL import Image, ImageDraw, ImageFont

        W, H = 1240, 1754  # A4 @ 150 DPI
        img = Image.new("RGB", (W, H), "white")
        draw = ImageDraw.Draw(img)

        font_candidates = [
            "/System/Library/Fonts/PingFang.ttc",
            "/System/Library/Fonts/STHeiti Medium.ttc",
            "/System/Library/Fonts/Hiragino Sans GB.ttc",
            "/Library/Fonts/Arial Unicode.ttf",
        ]
        font_path = next((p for p in font_candidates if Path(p).is_file()), None)
        f_title = ImageFont.truetype(font_path, 38) if font_path else ImageFont.load_default()
        f_meta = ImageFont.truetype(font_path, 22) if font_path else ImageFont.load_default()
        f_body = ImageFont.truetype(font_path, 26) if font_path else ImageFont.load_default()

        margin = 96
        y = 90
        draw.text((margin, y), title, fill="#111111", font=f_title)
        y += 58
        draw.text(
            (margin, y),
            f"MuyokOS Print Center · SPOOLing Output · {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
            fill="#555555",
            font=f_meta,
        )
        y += 42
        draw.line([(margin, y), (W - margin, y)], fill="#222222", width=2)
        y += 36

        max_w = W - margin * 2
        for raw_line in content.splitlines() or [""]:
            line = raw_line
            if not line:
                y += 28
                continue
            cur = ""
            for ch in line:
                test = cur + ch
                bbox = draw.textbbox((0, 0), test, font=f_body)
                if bbox[2] - bbox[0] > max_w and cur:
                    draw.text((margin, y), cur, fill="#111111", font=f_body)
                    y += 40
                    cur = ch
                    if y > H - 120:
                        break
                else:
                    cur = test
            if cur and y <= H - 120:
                draw.text((margin, y), cur, fill="#111111", font=f_body)
                y += 40
            if y > H - 120:
                break

        img.save(out_path, format="PNG")
        return True
    except Exception:
        return False


@router.get("/status")
def print_status() -> Dict[str, Any]:
    info = _list_printers()
    return {
        "ok": len(info["printers"]) > 0,
        "default_printer": info["default"],
        "printers": info["printers"],
        "queue": _list_queue(),
        "history": _load_history(),
    }


@router.post("/print-upload")
async def print_upload(
    request: Request,
    name: str = Query("document.pdf"),
    printer: str = Query(""),
    copies: int = Query(1),
    sides: str = Query("two-sided-long-edge"),
    page_ranges: str = Query(""),
    sync_ossim: bool = Query(True),
) -> Dict[str, Any]:
    data = await request.body()
    if not data:
        raise HTTPException(status_code=400, detail="上传文件为空")
    safe_name = Path(name).name
    suffix = Path(safe_name).suffix.lower() or ".bin"
    tmp_dir = Path(tempfile.mkdtemp(prefix="muyok_print_"))
    try:
        if suffix in (".txt", ".md", ".log", ".py", ".json"):
            png_path = tmp_dir / f"{Path(safe_name).stem}.png"
            text = data.decode("utf-8", errors="replace")
            if _render_text_to_png(safe_name, text, png_path):
                target_file = png_path
            else:
                target_file = tmp_dir / safe_name
                target_file.write_bytes(data)
        else:
            target_file = tmp_dir / safe_name
            target_file.write_bytes(data)

        return _submit_to_cups(
            file_path=target_file,
            title=safe_name,
            printer=printer,
            copies=copies,
            sides=sides,
            page_ranges=page_ranges,
            sync_ossim=sync_ossim,
            source="本地上传",
        )
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


@router.post("/print-drive")
def print_from_drive(req: DrivePrintReq) -> Dict[str, Any]:
    safe_name = Path(req.filename).name
    if not safe_name:
        raise HTTPException(status_code=400, detail="文件名无效")

    url = f"{WEBOS_BASE}/api/drive/stream?name={urllib.parse.quote(safe_name)}"
    http_req = urllib.request.Request(url, headers={"X-Muyok-Internal": INTERNAL_TOKEN})
    tmp_dir = Path(tempfile.mkdtemp(prefix="muyok_print_drv_"))
    try:
        with _NO_PROXY.open(http_req, timeout=20) as resp:
            data = resp.read()
        if not data:
            raise HTTPException(status_code=400, detail="云盘文件为空")

        suffix = Path(safe_name).suffix.lower()
        if suffix in (".txt", ".md", ".log", ".py", ".json"):
            png_path = tmp_dir / f"{Path(safe_name).stem}.png"
            text = data.decode("utf-8", errors="replace")
            if _render_text_to_png(safe_name, text, png_path):
                target_file = png_path
            else:
                target_file = tmp_dir / safe_name
                target_file.write_bytes(data)
        else:
            target_file = tmp_dir / safe_name
            target_file.write_bytes(data)

        return _submit_to_cups(
            file_path=target_file,
            title=safe_name,
            printer=req.printer,
            copies=req.copies,
            sides=req.sides,
            page_ranges=req.page_ranges,
            sync_ossim=req.sync_ossim,
            source="文件云盘",
        )
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"拉取云盘文件失败：{exc}")
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


@router.post("/print-text")
def print_text(req: TextPrintReq) -> Dict[str, Any]:
    if not req.content.strip():
        raise HTTPException(status_code=400, detail="打印内容不能为空")
    tmp_dir = Path(tempfile.mkdtemp(prefix="muyok_print_txt_"))
    try:
        png_path = tmp_dir / "text_job.png"
        if _render_text_to_png(req.title.strip() or "MuyokOS 文本打印", req.content, png_path):
            target_file = png_path
        else:
            target_file = tmp_dir / "text_job.txt"
            target_file.write_text(req.content, encoding="utf-8")

        return _submit_to_cups(
            file_path=target_file,
            title=req.title.strip() or "文本打印",
            printer=req.printer,
            copies=req.copies,
            sides=req.sides,
            page_ranges="",
            sync_ossim=req.sync_ossim,
            source="快速文本",
        )
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


@router.post("/cancel")
def cancel_job(req: CancelJobReq) -> Dict[str, Any]:
    jid = req.job_id.strip()
    if not _JOB_ID_RE.match(jid):
        raise HTTPException(status_code=400, detail="无效的作业编号")
    r = subprocess.run(["cancel", jid], capture_output=True, text=True, timeout=6)
    if r.returncode != 0:
        raise HTTPException(status_code=500, detail=r.stderr.strip() or "取消失败")
    return {"ok": True, "job_id": jid}
