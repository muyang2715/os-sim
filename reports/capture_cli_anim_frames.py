"""
捕获 os_cli_demo.py (实验 1~8) 的真实 ANSI 输出帧，
为每个实验提取 3 张最具代表性的动态关键帧（初态 / 过程触发态 / 终态），
渲染成带 macOS 终端窗框与真实 ANSI 彩色语法的高清 PNG 截图（共 24 张）。
"""
from __future__ import annotations

import re
import subprocess
import sys
from pathlib import Path
from typing import List, Tuple

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
SS_DIR = ROOT / "reports" / "screenshots"
SS_DIR.mkdir(parents=True, exist_ok=True)

ANSI_RE = re.compile(r"\x1b\[([0-9;?]*)([A-Za-z])")

FG_COLORS = {
    30: (24, 25, 30),
    31: (248, 113, 113),
    32: (74, 222, 128),
    33: (250, 204, 21),
    34: (96, 165, 250),
    35: (192, 132, 252),
    36: (34, 211, 238),
    37: (236, 238, 242),
    97: (255, 255, 255),
}
BG_COLORS = {
    41: (185, 28, 28),
    42: (21, 128, 61),
    43: (180, 83, 9),
    44: (29, 78, 216),
    45: (126, 34, 206),
    46: (14, 116, 144),
}

DEFAULT_FG = (232, 236, 242)
DIM_FG = (118, 128, 145)
BG_TERM = (17, 18, 22)
BG_BAR = (30, 32, 38)


def _load_fonts() -> Tuple[ImageFont.FreeTypeFont, ImageFont.FreeTypeFont, ImageFont.FreeTypeFont]:
    mono_candidates = [
        "/System/Library/Fonts/Menlo.ttc",
        "/System/Library/Fonts/Monaco.ttf",
    ]
    cjk_candidates = [
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/STHeiti Medium.ttc",
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
    ]
    m_path = next((p for p in mono_candidates if Path(p).is_file()), None)
    c_path = next((p for p in cjk_candidates if Path(p).is_file()), None)
    f_mono = ImageFont.truetype(m_path, 18) if m_path else ImageFont.load_default()
    f_cjk = ImageFont.truetype(c_path, 18) if c_path else f_mono
    f_title = ImageFont.truetype(c_path, 15) if c_path else f_mono
    return f_mono, f_cjk, f_title


def _is_wide(ch: str) -> bool:
    o = ord(ch)
    return (
        0x4E00 <= o <= 0x9FFF
        or 0x3000 <= o <= 0x303F
        or 0xFF00 <= o <= 0xFFEF
        or ch in ("→", "←", "↑", "↓", "★", "●", "○")
    )


_GLYPH_MAP = {"►": "▶", "◄": "◀"}


def _parse_ansi_line(line: str) -> List[Tuple[str, Tuple[int, int, int], Tuple[int, int, int] | None]]:
    """Parse a single ANSI-colored line into [(text, fg, bg), ...]."""
    fg = DEFAULT_FG
    bg = None
    dim = False
    pos = 0
    segs = []

    for m in ANSI_RE.finditer(line):
        if m.start() > pos:
            segs.append((line[pos : m.start()], DIM_FG if (dim and fg == DEFAULT_FG) else fg, bg))
        pos = m.end()
        cmd = m.group(2)
        if cmd != "m":
            continue
        raw_codes = m.group(1)
        codes = [int(c) for c in raw_codes.split(";") if c.isdigit()] if raw_codes else [0]
        for c in codes:
            if c == 0:
                fg, bg, dim = DEFAULT_FG, None, False
            elif c == 1:
                dim = False
            elif c == 2:
                dim = True
            elif c in FG_COLORS:
                fg = FG_COLORS[c]
            elif c in BG_COLORS:
                bg = BG_COLORS[c]
    if pos < len(line):
        segs.append((line[pos:], DIM_FG if (dim and fg == DEFAULT_FG) else fg, bg))
    return segs


def render_frame_png(frame_text: str, exp_num: int, frame_idx: int, out_path: Path) -> None:
    f_mono, f_cjk, f_title = _load_fonts()
    raw_lines = [ln.rstrip("\r") for ln in frame_text.splitlines()]
    # Trim leading/trailing pure empty lines
    while raw_lines and not ANSI_RE.sub("", raw_lines[0]).strip():
        raw_lines.pop(0)
    while raw_lines and not ANSI_RE.sub("", raw_lines[-1]).strip():
        raw_lines.pop()

    cmd_prompt = f"\x1b[32mxmyang@xumuyangdeMac-mini\x1b[0m \x1b[36m操作系统 %\x1b[0m python3 os_cli_demo.py --exp {exp_num}"
    all_lines = [cmd_prompt, ""] + raw_lines

    pad_x = 24
    bar_h = 38
    pad_y = 18
    line_h = 26
    char_w = 11  # monospace cell width

    # Compute required width
    max_cols = 76
    for ln in all_lines:
        plain = ANSI_RE.sub("", ln)
        cols = sum(2 if _is_wide(ch) else 1 for ch in plain)
        if cols > max_cols:
            max_cols = cols

    W = max(920, pad_x * 2 + max_cols * char_w + 20)
    H = bar_h + pad_y * 2 + len(all_lines) * line_h + 6

    img = Image.new("RGB", (W, H), BG_TERM)
    draw = ImageDraw.Draw(img)

    # Top macOS window title bar
    draw.rectangle([(0, 0), (W, bar_h)], fill=BG_BAR)
    draw.line([(0, bar_h), (W, bar_h)], fill=(48, 52, 62), width=1)
    # Traffic light dots
    for i, col in enumerate(((255, 95, 86), (255, 189, 46), (39, 201, 63))):
        cx = 20 + i * 20
        cy = bar_h // 2
        draw.ellipse([(cx - 6, cy - 6), (cx + 6, cy + 6)], fill=col)

    title = f"MuyokOS 运维终端 — os_cli_demo.py --exp {exp_num} (关键帧 {frame_idx}/3)"
    tb = draw.textbbox((0, 0), title, font=f_title)
    draw.text(((W - (tb[2] - tb[0])) // 2, (bar_h - (tb[3] - tb[1])) // 2 - 1), title, fill=(175, 182, 196), font=f_title)

    # Render each line character-by-character on a clean grid so CJK & box chars align cleanly
    y = bar_h + pad_y
    for ln in all_lines:
        x = pad_x
        for text, fg, bg in _parse_ansi_line(ln):
            for raw_ch in text:
                ch = _GLYPH_MAP.get(raw_ch, raw_ch)
                w = char_w * 2 if _is_wide(ch) else char_w
                if bg is not None:
                    draw.rectangle([(x, y + 1), (x + w, y + line_h - 3)], fill=bg)
                if ch == "█":
                    draw.rectangle([(x, y + 3), (x + w - 1, y + line_h - 5)], fill=fg)
                elif ch == "░":
                    draw.rectangle([(x, y + 3), (x + w - 1, y + line_h - 5)], fill=(45, 49, 58))
                else:
                    use_cjk = (0x4E00 <= ord(ch) <= 0x9FFF or 0x3000 <= ord(ch) <= 0x303F or 0xFF00 <= ord(ch) <= 0xFFEF)
                    font = f_cjk if use_cjk else f_mono
                    y_off = 0 if use_cjk else 2
                    draw.text((x, y + y_off), ch, fill=fg, font=font)
                x += w
        y += line_h

    # Subtle outer border
    draw.rectangle([(0, 0), (W - 1, H - 1)], outline=(58, 63, 75), width=1)
    img.save(out_path, format="PNG", optimize=True)


def capture_experiment(exp_num: int) -> List[Path]:
    r = subprocess.run(
        [sys.executable, str(ROOT / "os_cli_demo.py"), "--exp", str(exp_num), "--speed", "500"],
        capture_output=True,
        text=True,
        timeout=15,
    )
    if r.returncode != 0:
        raise RuntimeError(f"exp {exp_num} failed: {r.stderr}")

    raw = r.stdout.replace("\x1b[?25l", "").replace("\x1b[?25h", "").replace("\x1b[2J", "")
    parts = [p.replace("\x1b[K", "").replace("\x1b[J", "") for p in raw.split("\x1b[H")]
    frames = [p for p in parts if ANSI_RE.sub("", p).strip()]

    # Pick 3 representative keyframes: early, mid-trigger, final
    n = len(frames)
    picks = [
        min(1, n - 1),
        max(1, n // 2),
        n - 1,
    ]
    # Custom optimal keyframes for dramatic visual progression
    custom = {
        1: [2, 7, n - 1],   # 调度P1 / 内存紧张挂起P1 / 激活P1完成
        2: [2, 5, n - 1],   # 写入D3 / 写入D5丢写对比 / 终态1000对比
        3: [1, 3, n - 1],   # P0+P2就餐 / P4破环就餐 / 终态累计统计
        4: [2, 4, n - 1],   # t=2 抢占瞬间 / t=4 PIP释放H运行 / t=9 最终对比
        5: [1, 3, n - 1],   # P1满足 / P3满足 / 完整安全序列
        6: [3, 5, n - 1],   # 产生碎片前 / 192K失败 / 紧凑后成功
        7: [1, 4, n - 1],   # 初始未命中 / 命中提升 / 最终EAT统计
        8: [3, 6, n - 1],   # 填满4帧 / 访问5触发分叉 / 终态Belady 9 vs 10实锤
    }
    if exp_num in custom:
        picks = [min(i, n - 1) for i in custom[exp_num]]

    saved = []
    for k, fi in enumerate(picks, start=1):
        out = SS_DIR / f"cli_anim_exp{exp_num}_f{k}.png"
        render_frame_png(frames[fi], exp_num, k, out)
        saved.append(out)
    return saved


def main() -> None:
    total = 0
    for e in range(1, 9):
        files = capture_experiment(e)
        total += len(files)
        print(f"EXP {e}: generated {[f.name for f in files]}")
    print(f"DONE: {total} CLI animation keyframes saved to {SS_DIR}")


if __name__ == "__main__":
    main()
