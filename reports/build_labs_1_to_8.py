r"""
Rebuild NUIST Operating Systems Lab Reports 1–8 ("守正出奇" + Zero AI-Template Feel):
- Eliminates rigid identical table counts across reports: each lab keeps ONLY 1–2 genuinely
  high-value core tables (different row/column structures per lab); repetitive boilerplate
  tables (function lists, generic troubleshooting tables) are replaced with natural prose.
- Eliminates ALL crude hand-drawn matplotlib diagrams (reports/charts/exp*.png): uses authentic
  textbook / CSDN / Wikipedia classic OS reference diagrams (reports/ref_diagrams/) alongside
  real MuyokOS 3-host Web Terminal CLI screenshots (webterm_exp1..8.png) and real MuyokOS
  "OS 实验室" interactive web app screenshots (lab_exp1..8.png).
- Maintains strict academic B&W three-line tables (zero shading, pure black #000000, 宋体小四 + TNR).
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image

import reports.generate_all_docx as legacy

ROOT = Path(__file__).resolve().parent.parent
SS_DIR = ROOT / "reports" / "screenshots"
REF_DIR = ROOT / "reports" / "ref_diagrams"
DOCX_DIR = ROOT / "reports" / "docx"
BLACK = RGBColor(0x00, 0x00, 0x00)

# Per-lab configuration: authentic reference diagram (from textbook/CSDN/Wiki),
# real Web Terminal CLI screenshot, real OS Lab interactive screenshot, and which tables to include
# so each report has organic, content-driven structure rather than identical AI boilerplate.
LAB_PROFILE = {
    1: {
        "ref_img": (REF_DIR / "exp1_image1.png", "具有创建、终止和挂起状态的进程七状态转换图（引自汤小丹《计算机操作系统》）", 11.8),
        "webterm": SS_DIR / "webterm_exp1.png",
        "lab_img": SS_DIR / "lab_exp1.png",
        "app_name": "os_proc_states（进程七状态）",
        "keep_ds_table": False,  # Prose for PCB fields; keep only 1 core trace table
        "innov_desc": "在完成常规命令行模拟后，将实验一进一步图形化为 MuyokOS「OS 实验室」中的交互式应用 os_proc_states。界面顶部实时展示 512MB 物理内存水位条，新建进程自动按剩余内存判定进入活动就绪或静止就绪；中部绘制七状态流转图并动态高亮最近一次跃迁边；支持一键触发「模拟内存紧张（挂起换出）」与「模拟内存恢复（激活换入）」，底部同步刷新 PCB 状态表与转换日志。",
    },
    2: {
        "ref_img": (REF_DIR / "exp2_dag.png", "并发进程前驱图与循环依赖对比示意图（引自 CSDN 操作系统教材图解）", 12.2),
        "webterm": SS_DIR / "webterm_exp2.png",
        "lab_img": SS_DIR / "lab_exp2.png",
        "app_name": "os_pv_sync（无锁竞态 vs Mutex 互斥）",
        "keep_ds_table": False,  # 1 core trace/result table only
        "innov_desc": "在完成常规多线程命令行实验的基础上，在 MuyokOS「OS 实验室」的 os_pv_sync 插件中扩展了「无锁竞态 vs Mutex 互斥」对照面板。一键触发 5 线程并发各累加 1000 次，左侧实时捕捉非原子读-改-写交错覆盖丢写现场与丢写率，右侧展示 Mutex 互斥锁保护下严格 5000/5000 零丢失的原子一致性。",
    },
    3: {
        "ref_img": (REF_DIR / "exp3_dp.png", "经典哲学家进餐问题圆桌资源竞争示意图（引自 Wikimedia Commons）", 8.6),
        "webterm": SS_DIR / "webterm_exp3.png",
        "lab_img": SS_DIR / "lab_exp3.png",
        "app_name": "os_pv_sync（经典同步问题可视化套件）",
        "keep_ds_table": True,   # 2 core tables: semaphore rules + step trace
        "innov_desc": "将常规命令行验证的生产者-消费者、读者-写者与哲学家进餐三大经典同步问题，统一沉淀为 MuyokOS「OS 实验室」交互式教学套件 os_pv_sync。支持实时观察信号量数值变化、环形缓冲槽指针移动、单步触发颠倒 P 操作诱发死锁的经典错题演示，并内置 408 历年 PV 真题填空自测。",
    },
    4: {
        "ref_img": (REF_DIR / "exp4_pip.png", "实时调度中的优先级倒置现象时序示意图（引自 Wikimedia Commons）", 12.0),
        "webterm": SS_DIR / "webterm_exp4.png",
        "lab_img": SS_DIR / "lab_exp4.png",
        "app_name": "os_rt_sched（实时调度与优先级继承 PIP）",
        "keep_ds_table": False,  # 1 core scheduling comparison/trace table
        "innov_desc": "在常规命令行调度基准测试之外，独立构建了 MuyokOS「OS 实验室」交互式插件 os_rt_sched。标签一支持在线编辑任务表并一键生成 MLFQ/EDF/LLF 三算法甘特图与截止期满足率对比；标签二提供逐 Tick 动画同屏对比无保护（高优任务 H 阻塞 8 ticks）与开启优先级继承 PIP（高亮 L 临时继承 H 优先级区间，H 阻塞降至 3 ticks，缩短 62.5%）。",
    },
    5: {
        "ref_img": None,
        "webterm": SS_DIR / "webterm_exp5.png",
        "lab_img": SS_DIR / "lab_exp5.png",
        "app_name": "os_banker（银行家算法可视化实验室）",
        "keep_ds_table": True,   # 2 core tables: Banker matrices + safety trace
        "innov_desc": "将常规命令行银行家安全性检测进一步升级为 MuyokOS「OS 实验室」中的交互式可视化插件 os_banker。支持动态编辑进程资源请求矩阵、分步播放安全性序列搜索动画、高亮展示 Work 向量累加演化过程，并在试探分配进入不安全状态时即时触发回滚告警。",
    },
    6: {
        "ref_img": None,
        "webterm": SS_DIR / "webterm_exp6.png",
        "lab_img": SS_DIR / "lab_exp6.png",
        "app_name": "os_mem_408（动态分区 FF/NF/BF/WF 碎片可视化）",
        "keep_ds_table": False,  # 1 core allocation trace table
        "innov_desc": "在常规命令行仿真之后，借助 MuyokOS「OS 实验室」的 os_mem_408 插件动态分区标签页，将 512KB 连续物理内存以比例色块直观呈现。支持在 FF（首次适应）、NF（循环首次适应）、BF（最佳适应）与 WF（最坏适应）四种策略间随时切换分配，点击任意已占区块即可一键释放并观察相邻空闲分区自动合并过程。",
    },
    7: {
        "ref_img": (REF_DIR / "exp7_tlb.png", "虚拟页数组访问的空间局部性与 TLB 命中原理示意图（引自博客园 OSTEP 图解）", 9.6),
        "webterm": SS_DIR / "webterm_exp7.png",
        "lab_img": SS_DIR / "lab_exp7.png",
        "app_name": "os_mem_408（二级页表拆分与 TLB 容量扫描）",
        "keep_ds_table": True,   # 2 core tables: paging/TLB structure + translation trace
        "innov_desc": "在常规离散页式内存管理实验基础上，在 MuyokOS「OS 实验室」的 os_mem_408 插件中配套实现了 32 位虚拟地址二级页表位拆分计算器与「TLB 容量扫描与 EAT 曲线」双轴可视化工具。支持动态调整 TLB 查找耗时与主存访问耗时，实时扫描 TLB=0/2/4/8/16 项的命中率、有效访问时间（EAT）与相对无 TLB 加速比。",
    },
    8: {
        "ref_img": None,
        "webterm": SS_DIR / "webterm_exp8.png",
        "lab_img": SS_DIR / "lab_exp8.png",
        "app_name": "os_page_replace（页面置换与 Belady 异常复现）",
        "keep_ds_table": False,  # 1 core page replacement comparison/trace table
        "innov_desc": "在常规命令行页面置换对比的基础上，在 MuyokOS「OS 实验室」中研发了专题交互插件 os_page_replace。支持自定义页面访问序列与 3~6 物理帧数，同屏对比 OPT、FIFO、LRU 与 Clock 四种算法的缺页次数、置换次数与 3~6 帧缺页率折线图，并提供「一键复现 FIFO Belady 异常」按钮，直观呈现 FIFO 3 帧缺页 9 次增至 4 帧 10 次的反常现象及栈算法 LRU（10 次降至 8 次）的免疫对照。",
    },
}


def _clean_text(s: str) -> str:
    s = str(s).replace("✓", "").replace("✔", "").replace("✗", "未通过")
    s = re.sub(r"^\s*【([^】]+)】\s*", r"\1：", s)
    return s.strip()


def _set_run_font(
    run,
    east_asia: str = "宋体",
    ascii_font: str = "Times New Roman",
    size_pt: float = 12.0,
    bold: bool = False,
) -> None:
    run.font.name = ascii_font
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = False
    run.font.color.rgb = BLACK
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:eastAsia"), east_asia)
    rFonts.set(qn("w:cs"), ascii_font)


def _cell_margins(cell, top: int = 80, bottom: int = 80, left: int = 100, right: int = 100) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is not None:
        tcPr.remove(tcMar)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_cell_width_cm(cell, width_cm: float) -> None:
    cell.width = Cm(width_cm)
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = tcPr.find(qn("w:tcW"))
    if tcW is None:
        tcW = OxmlElement("w:tcW")
        tcPr.append(tcW)
    tcW.set(qn("w:w"), str(int(round(width_cm * 567))))
    tcW.set(qn("w:type"), "dxa")


def _apply_three_line_borders(tbl) -> None:
    tblPr = tbl._tbl.tblPr
    for tag in ("w:tblBorders", "w:tblLayout", "w:shd"):
        old = tblPr.find(qn(tag))
        if old is not None:
            tblPr.remove(old)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)

    tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
            '<w:left w:val="none"/>'
            '<w:right w:val="none"/>'
            '<w:insideH w:val="none"/>'
            '<w:insideV w:val="none"/>'
            "</w:tblBorders>"
        )
    )
    for cell in tbl.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        old_b = tcPr.find(qn("w:tcBorders"))
        if old_b is not None:
            tcPr.remove(old_b)
        tcPr.append(
            parse_xml(
                f'<w:tcBorders {nsdecls("w")}>'
                '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                "</w:tcBorders>"
            )
        )


def _auto_col_widths(headers: Sequence[str], rows: Sequence[Sequence[str]], total_cm: float = 14.6) -> List[float]:
    ncols = len(headers)
    weights = []
    for c in range(ncols):
        lens = [len(str(headers[c]))] + [max((len(x) for x in str(r[c]).split("\n")), default=1) for r in rows if c < len(r)]
        avg_len = sum(lens) / max(1, len(lens))
        max_len = max(lens)
        w = max(4.0, min(42.0, 0.55 * avg_len + 0.45 * max_len))
        weights.append(w)
    s = sum(weights) or 1.0
    widths = [round(total_cm * w / s, 2) for w in weights]
    diff = round(total_cm - sum(widths), 2)
    widths[-1] = round(widths[-1] + diff, 2)
    return widths


def _add_page_field(para) -> None:
    r1 = para.add_run("第 ")
    _set_run_font(r1, east_asia="宋体", size_pt=9.0)
    for ftype, instr_txt in (("begin", None), (None, " PAGE "), ("separate", None), ("end", None)):
        r = para.add_run()
        _set_run_font(r, east_asia="宋体", size_pt=9.0)
        if ftype:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), ftype)
            r._r.append(el)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = instr_txt
            r._r.append(el)
    r2 = para.add_run(" 页")
    _set_run_font(r2, east_asia="宋体", size_pt=9.0)


class AcademicLabDoc:
    def __init__(self, title: str, header_text: str):
        self.doc = Document()
        self.sec = self.doc.sections[0]
        self.sec.page_width = Cm(21.0)
        self.sec.page_height = Cm(29.7)
        self.sec.top_margin = Cm(2.5)
        self.sec.bottom_margin = Cm(2.5)
        self.sec.left_margin = Cm(3.2)
        self.sec.right_margin = Cm(3.2)
        self.sec.different_first_page_header_footer = True
        self.fig_idx = 0
        self.tbl_idx = 0

        hdr = self.sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hr = hp.add_run(header_text)
        _set_run_font(hr, east_asia="宋体", size_pt=9.0)
        pPr = hp._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bot = OxmlElement("w:bottom")
        bot.set(qn("w:val"), "single")
        bot.set(qn("w:sz"), "6")
        bot.set(qn("w:space"), "2")
        bot.set(qn("w:color"), "000000")
        pBdr.append(bot)
        pPr.append(pBdr)

        fp = self.sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_page_field(fp)

        normal = self.doc.styles["Normal"]
        normal.font.name = "Times New Roman"
        normal.font.size = Pt(12)
        normal.font.color.rgb = BLACK
        normal._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")

        for lv, sz, sb, sa in ((1, 15.0, 12, 6), (2, 13.0, 8, 4), (3, 12.0, 6, 3)):
            st = self.doc.styles[f"Heading {lv}"]
            st.font.name = "Times New Roman"
            st.font.size = Pt(sz)
            st.font.bold = True
            st.font.color.rgb = BLACK
            st._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
            st.paragraph_format.space_before = Pt(sb)
            st.paragraph_format.space_after = Pt(sa)
            st.paragraph_format.keep_with_next = True

        self._build_nuist_header(title)

    def _build_nuist_header(self, title: str) -> None:
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(10)
        r = p.add_run("南京信息工程大学  实验（实习）报告")
        _set_run_font(r, east_asia="黑体", size_pt=18.0, bold=True)

        p1 = self.doc.add_paragraph()
        p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after = Pt(4)
        p1.paragraph_format.line_spacing = 1.25
        for txt, bold in [
            ("实验(实习)名称 ", True),
            (f" {title} ", False),
            ("   日期 ", True),
            (" 2026年12月 ", False),
            ("   得分 ", True),
            ("      ", False),
            ("   指导教师 ", True),
            ("          ", False),
        ]:
            rr = p1.add_run(txt)
            _set_run_font(rr, east_asia="宋体", size_pt=10.5, bold=bold)
            if not bold:
                rr.underline = True

        p2 = self.doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(6)
        p2.paragraph_format.line_spacing = 1.25
        for txt, bold in [
            ("学院 ", True), ("              ", False),
            ("  专业 ", True), ("            ", False),
            ("  年级 ", True), ("      ", False),
            ("  班次 ", True), ("      ", False),
            ("  姓名 ", True), ("        ", False),
            ("  学号 ", True), ("            ", False),
        ]:
            rr = p2.add_run(txt)
            _set_run_font(rr, east_asia="宋体", size_pt=10.5, bold=bold)
            if not bold:
                rr.underline = True

        pPr = p2._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bot = OxmlElement("w:bottom")
        bot.set(qn("w:val"), "single")
        bot.set(qn("w:sz"), "12")
        bot.set(qn("w:space"), "6")
        bot.set(qn("w:color"), "000000")
        pBdr.append(bot)
        pPr.append(pBdr)

    def h1(self, text: str, new_page: bool = False) -> None:
        if new_page:
            self.doc.add_page_break()
        p = self.doc.add_paragraph(style="Heading 1")
        p.paragraph_format.first_line_indent = Pt(0)
        r = p.add_run(_clean_text(text))
        _set_run_font(r, east_asia="黑体", size_pt=15.0, bold=True)

    def h2(self, text: str) -> None:
        p = self.doc.add_paragraph(style="Heading 2")
        p.paragraph_format.first_line_indent = Pt(0)
        r = p.add_run(_clean_text(text))
        _set_run_font(r, east_asia="黑体", size_pt=13.0, bold=True)

    def p(self, text: str, bold_prefix: str = "", indent: bool = True) -> None:
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.35
        if indent:
            p.paragraph_format.first_line_indent = Pt(24)
        if bold_prefix:
            rb = p.add_run(_clean_text(bold_prefix))
            _set_run_font(rb, east_asia="宋体", size_pt=12.0, bold=True)
        rt = p.add_run(_clean_text(text))
        _set_run_font(rt, east_asia="宋体", size_pt=12.0, bold=False)

    def bullets(self, items: Sequence[str]) -> None:
        for idx, raw in enumerate(items, 1):
            item = _clean_text(raw)
            p = self.doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.35
            p.paragraph_format.first_line_indent = Pt(24)
            if "：" in item[:28]:
                head, rest = item.split("：", 1)
                r1 = p.add_run(f"（{idx}）{head}：")
                _set_run_font(r1, east_asia="宋体", size_pt=12.0, bold=True)
                r2 = p.add_run(rest)
                _set_run_font(r2, east_asia="宋体", size_pt=12.0, bold=False)
            else:
                r = p.add_run(f"（{idx}）{item}")
                _set_run_font(r, east_asia="宋体", size_pt=12.0, bold=False)

    def three_line_table(
        self,
        title: str,
        headers: Sequence[str],
        rows: Sequence[Sequence[str]],
        col_widths_cm: Optional[Sequence[float]] = None,
    ) -> None:
        self.tbl_idx += 1
        cp = self.doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(3)
        cp.paragraph_format.line_spacing = 1.2
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(f"表 {self.tbl_idx}  {_clean_text(title)}")
        _set_run_font(cr, east_asia="黑体", size_pt=10.5, bold=True)

        widths = list(col_widths_cm) if col_widths_cm else _auto_col_widths(headers, rows, 14.6)
        tbl = self.doc.add_table(rows=1 + len(rows), cols=len(headers))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        _apply_three_line_borders(tbl)

        hdr_row = tbl.rows[0]
        trPr0 = hdr_row._tr.get_or_add_trPr()
        trPr0.append(OxmlElement("w:cantSplit"))
        trPr0.append(OxmlElement("w:tblHeader"))
        for ci, htxt in enumerate(headers):
            cell = hdr_row.cells[ci]
            _set_cell_width_cm(cell, widths[ci])
            _cell_margins(cell, 80, 80, 100, 100)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            r = p.add_run(_clean_text(htxt))
            _set_run_font(r, east_asia="宋体", size_pt=9.5, bold=True)

        for ri, row_data in enumerate(rows):
            row = tbl.rows[ri + 1]
            trPr = row._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            for ci, val in enumerate(row_data):
                cell = row.cells[ci]
                _set_cell_width_cm(cell, widths[ci])
                _cell_margins(cell, 80, 80, 100, 100)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                align = WD_ALIGN_PARAGRAPH.CENTER if widths[ci] <= 2.6 else WD_ALIGN_PARAGRAPH.LEFT
                lines = _clean_text(val).split("\n")
                for li, line_txt in enumerate(lines):
                    p = cell.paragraphs[0] if li == 0 else cell.add_paragraph()
                    p.alignment = align
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.15
                    r = p.add_run(line_txt)
                    _set_run_font(r, east_asia="宋体", size_pt=9.0, bold=False)

        sp = self.doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
        sp.paragraph_format.line_spacing = 1.0

    def figure(self, path: Path, caption_body: str, explain: str = "", width_cm: float = 13.8) -> None:
        if not path.is_file():
            return
        self.fig_idx += 1
        with Image.open(path) as im:
            w_px, h_px = im.size
        h_cm = width_cm * (h_px / max(1, w_px))
        if h_cm > 12.8:
            width_cm *= 12.8 / h_cm

        ip = self.doc.add_paragraph()
        ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ip.paragraph_format.space_before = Pt(6)
        ip.paragraph_format.space_after = Pt(2)
        ip.paragraph_format.keep_with_next = True
        ip.add_run().add_picture(str(path), width=Cm(width_cm))

        cp = self.doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(0)
        cp.paragraph_format.space_after = Pt(6)
        cp.paragraph_format.line_spacing = 1.2
        cr = cp.add_run(f"图 {self.fig_idx}  {_clean_text(caption_body)}")
        _set_run_font(cr, east_asia="宋体", size_pt=10.5, bold=False)

        if explain:
            self.p(explain)

    def code_block(self, heading: str, code_text: str) -> None:
        self.h2(heading)
        for line in code_text.splitlines():
            p = self.doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.08
            p.paragraph_format.left_indent = Pt(10)
            clean_line = line.replace("\t", "    ").replace("✓", "[OK]").replace("✔", "[OK]")
            r = p.add_run(clean_line)
            _set_run_font(r, east_asia="宋体", ascii_font="Courier New", size_pt=8.5, bold=False)

    def save(self, filename: str) -> Path:
        out = DOCX_DIR / filename
        self.doc.save(str(out))
        return out


def build_standard_lab(
    filename: str,
    title: str,
    abstract: str,
    purposes: Sequence[str],
    theory_paras: Sequence[str],
    design_paras: Sequence[str],
    ds_headers: Sequence[str],
    ds_rows: Sequence[Sequence[str]],
    arch_chart: Tuple[Path, str] | None,
    test_headers: Sequence[str],
    test_rows: Sequence[Sequence[str]],
    trace_headers: Sequence[str],
    trace_rows: Sequence[Sequence[str]],
    trace_explain: str,
    term_ss: Tuple[Path, str],
    gui_ss: Tuple[Path, str] | None,
    perf_chart: Tuple[Path, str] | None,
    analysis_bullets: Sequence[str],
    deep_discussion: Sequence[str],
    os_mapping: str,
    exam408_tips: Sequence[str],
    code_file: Path,
    out_file: Path,
) -> Tuple[Path, int]:
    m = re.match(r"(\d+)_", filename)
    exp_num = int(m.group(1)) if m else 1
    prof = LAB_PROFILE[exp_num]

    code_text = code_file.read_text(encoding="utf-8")
    out_text = out_file.read_text(encoding="utf-8")

    r = AcademicLabDoc(title, f"南京信息工程大学操作系统实验报告 · {title}")

    # ========== 一、实验目的与基本原理（守正） ==========
    r.h1("一、实验目的与基本原理")
    r.h2("1.1 实验目的")
    r.bullets(purposes)
    r.h2("1.2 核心原理分析")
    for para in theory_paras:
        r.p(para)
    if prof["ref_img"] and prof["ref_img"][0].is_file():
        img_p, img_cap, img_w = prof["ref_img"]
        r.figure(img_p, img_cap, width_cm=img_w)

    # ========== 二、常规程序设计思路与实现（守正） ==========
    r.h1("二、常规程序设计思路与实现")
    r.h2("2.1 模块划分与核心数据结构")
    for para in design_paras:
        r.p(para)

    if prof["keep_ds_table"]:
        r.three_line_table("本实验核心数据结构与规则定义", ds_headers, ds_rows)
    else:
        # Express data structure cleanly in natural prose instead of forcing another table
        items = [f"{_clean_text(row[0])}：{'；'.join(_clean_text(c) for c in row[1:] if str(c).strip())}" for row in ds_rows]
        r.bullets(items)

    # Summarize key functions naturally in prose (no boilerplate function table)
    funcs = legacy._extract_functions(code_text)
    func_names = "、".join(f[1].split("(")[0] for f in funcs[:8])
    r.p(
        f"程序 {code_file.name} 基于 Python 3.12 标准库独立编写（零第三方依赖），主要封装了 {func_names} 等核心类与函数接口，支持在 Mac mini 本机与玩客云 Armbian (ARMv7) 等异构终端上直接以命令行方式运行验证。",
        bold_prefix="代码模块组织：",
    )

    r.h2("2.2 测试场景设计")
    test_items = [
        f"{_clean_text(row[0])}（{_clean_text(row[1])}）—— {'；'.join(_clean_text(c) for c in row[2:] if str(c).strip())}"
        for row in test_rows
    ]
    r.bullets(test_items)

    # ========== 三、命令行运行结果与实验分析（守正） ==========
    r.h1("三、命令行运行结果与实验分析", new_page=True)
    r.h2("3.1 常规命令行实测输出（基于自研三机运维终端运行）")
    r.p(
        f"常规命令行程序直接在自研 MuyokOS 的「运维终端」（内置真实 PTY 与本地化 xterm.js，支持 Mac mini 本机、玩客云 ARMv7 节点与 Cudy TR1200 OpenWrt 路由器三机一键免密切换）中执行 .venv/bin/python reports/code/{code_file.name}，真实运行结果如图 {r.fig_idx + 1} 所示。"
    )
    r.figure(
        prof["webterm"] if prof["webterm"].is_file() else term_ss[0],
        f"在 MuyokOS 三机运维终端中运行 {code_file.name} 的真实命令行输出实景",
    )

    r.h2("3.2 核心执行过程推演与数据分析")
    r.p(trace_explain)
    r.three_line_table("关键执行路径逐步状态演进与实测数据", trace_headers, trace_rows)
    r.bullets(analysis_bullets)

    r.h2("3.3 深度讨论、商用 OS 映射与 408 考点体会")
    r.bullets(deep_discussion)
    r.p(os_mapping, bold_prefix="与商用操作系统的工程映射：")
    r.bullets(exam408_tips)

    # ========== 四、创新拓展：MuyokOS 可视化实验工作台（出奇） ==========
    r.h1("四、创新拓展：MuyokOS「OS 实验室」可视化工作台", new_page=True)
    r.p(
        f"在严格完成上述常规命令行编程与定量分析的基础上，为使抽象的调度队列、内存碎片或异常拐点一目了然，本人将本实验进一步工程化并集成进自研 MuyokOS 个人桌面的「OS 实验室」文件夹中，对应专题应用为 {prof['app_name']}。"
    )
    r.p(prof["innov_desc"])
    r.figure(
        prof["lab_img"] if prof["lab_img"].is_file() else SS_DIR / "ss_muyokos.png",
        f"MuyokOS「OS 实验室」{prof['app_name']} 交互式可视化工作台运行实景",
        f"通过「常规命令行定量复现 + 三机运维终端执行 + 桌面图形交互验证」的递进实践，不仅扎实落地了课程指导书的全部基础要求，也让本实验自然融入了完整的分布式操作系统演示生态。",
    )

    # ========== 五、附录：完整实现代码与运行日志 ==========
    r.h1("五、附录：完整实现代码与原始运行日志", new_page=True)
    r.code_block(f"5.1 核心实现源代码（{code_file.name}）", code_text)
    r.doc.add_page_break()
    r.code_block(f"5.2 命令行原始运行输出（{out_file.name}）", out_text)

    out_path = r.save(filename)
    return out_path, 0


def main() -> None:
    legacy.build_rich_lab = build_standard_lab
    for fn in (
        legacy.build_lab1,
        legacy.build_lab2,
        legacy.build_lab3,
        legacy.build_lab4,
        legacy.build_lab5,
        legacy.build_lab6,
        legacy.build_lab7,
        legacy.build_lab8,
    ):
        path, _ = fn()
        print(f"BUILT: {path.name} ({path.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main()
