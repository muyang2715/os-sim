"""Render authentic macOS Terminal execution screenshots from real program outputs via Chrome."""
from __future__ import annotations

import html
import subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = ROOT / "reports" / "outputs"
SS_DIR = ROOT / "reports" / "screenshots"
TMP_DIR = ROOT / "reports" / "outputs" / "_html"
TMP_DIR.mkdir(parents=True, exist_ok=True)
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

# Capture fresh pytest -v output
res = subprocess.run(
    [str(ROOT / ".venv" / "bin" / "python"), "-m", "pytest", "-v"],
    cwd=str(ROOT),
    capture_output=True,
    text=True,
)
(OUT_DIR / "pytest_run.txt").write_text(res.stdout, encoding="utf-8")

TARGETS = [
    ("term_pytest.png", "xmyang@Mac-mini — pytest -v (OS-Sim & MuyokOS 自动化测试)", ".venv/bin/python -m pytest -v", OUT_DIR / "pytest_run.txt"),
    ("term_exp1.png", "xmyang@Mac-mini — 实验1 进程七状态转换运行实录", "python3 reports/code/exp1_process_states.py", OUT_DIR / "exp1_process_states.txt"),
    ("term_exp2.png", "xmyang@Mac-mini — 实验2 多进程互斥与9节点前趋图同步", "python3 reports/code/exp2_sync_dag.py", OUT_DIR / "exp2_sync_dag.txt"),
    ("term_exp3.png", "xmyang@Mac-mini — 实验3 经典同步问题运行实录", "python3 reports/code/exp3_classic_sync.py", OUT_DIR / "exp3_classic_sync.txt"),
    ("term_exp4.png", "xmyang@Mac-mini — 实验4 MLFQ/EDF/LLF与优先级继承", "python3 reports/code/exp4_scheduling.py", OUT_DIR / "exp4_scheduling.txt"),
    ("term_exp5.png", "xmyang@Mac-mini — 实验5 银行家算法安全性检验与回滚", "python3 reports/code/exp5_banker.py", OUT_DIR / "exp5_banker.txt"),
    ("term_exp6.png", "xmyang@Mac-mini — 实验6 连续内存空间分配与碎片统计", "python3 reports/code/exp6_contiguous_mem.py", OUT_DIR / "exp6_contiguous_mem.txt"),
    ("term_exp7.png", "xmyang@Mac-mini — 实验7 离散分页地址转换与TLB快表分析", "python3 reports/code/exp7_paging_tlb.py", OUT_DIR / "exp7_paging_tlb.txt"),
    ("term_exp8.png", "xmyang@Mac-mini — 实验8 虚拟内存页面置换与Belady异常", "python3 reports/code/exp8_virtual_mem.py", OUT_DIR / "exp8_virtual_mem.txt"),
]

for png_name, title, cmd, txt_path in TARGETS:
    body = html.escape(txt_path.read_text(encoding="utf-8").strip())
    lines = body.count("\n") + 5
    h = max(460, min(980, 120 + lines * 21))
    page = f"""<!DOCTYPE html><html><head><meta charset="utf-8"><style>
      body {{ margin:0; padding:18px; background:#0d0e11; font-family:-apple-system,"PingFang SC",sans-serif; }}
      .win {{ background:#16171a; border:1px solid rgba(255,255,255,0.14); border-radius:12px; overflow:hidden; box-shadow:0 20px 50px rgba(0,0,0,0.6); }}
      .hd {{ height:36px; background:#23252b; padding:0 14px; display:flex; align-items:center; justify-content:space-between; border-bottom:1px solid rgba(255,255,255,0.08); }}
      .dots {{ display:flex; gap:8px; }}
      .d {{ width:12px; height:12px; border-radius:50%; }}
      .t {{ color:#cbd5e1; font-size:12.5px; font-weight:600; }}
      pre {{ margin:0; padding:16px 18px; color:#e2e8f0; font-family:"SF Mono",Menlo,Monaco,"PingFang SC",monospace; font-size:13px; line-height:1.52; white-space:pre-wrap; word-break:break-word; }}
      .ps {{ color:#4ade80; font-weight:600; }}
      .cmd {{ color:#93c5fd; }}
    </style></head><body>
      <div class="win">
        <div class="hd"><div class="dots"><span class="d" style="background:#ff5f57"></span><span class="d" style="background:#febc2e"></span><span class="d" style="background:#28c840"></span></div><div class="t">{html.escape(title)}</div><div style="width:48px"></div></div>
        <pre><span class="ps">xmyang@Mac-mini 操作系统 %</span> <span class="cmd">{html.escape(cmd)}</span>\n\n{body}</pre>
      </div>
    </body></html>"""
    html_file = TMP_DIR / (png_name + ".html")
    html_file.write_text(page, encoding="utf-8")
    subprocess.run(
        [CHROME, "--headless=new", "--disable-gpu", f"--window-size=1120,{h}", f"--screenshot={SS_DIR / png_name}", f"file://{html_file}"],
        stderr=subprocess.DEVNULL,
        check=True,
    )
    print(f"Rendered {png_name}")
