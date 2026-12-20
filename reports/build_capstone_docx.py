r"""
Build Standard Chinese Academic Report 0 (0_操作系统课程实践_模拟设计一个简单的操作系统.docx):
- Strict Black-and-White Academic Three-Line Tables (三线表: 1.5pt top/bottom, 0.75pt header bottom, zero shading)
- Formal Table Captions (表 X-Y 名称, 黑体五号加粗居中, keep_with_next=True)
- Exact per-column widths summing to 14.6cm, cantSplit on all rows, tblHeader on header row
- Pure black headings (Heading 1/2/3), 宋体小四 + Times New Roman body (24pt indent, 1.35x spacing)
- Native Word TOC field (TOC \o "1-2" \h \z \u) + Section break (no page number on Cover/TOC, start at 1 on Ch 1)
- Zero AI symbols (no ✓), zero Callout boxes, zero "界面要点解读：" template prefixes
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Optional, Sequence, Tuple

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
CHART_DIR = ROOT / "reports" / "charts"
SS_DIR = ROOT / "reports" / "screenshots"
OUT_DIR = ROOT / "reports" / "outputs"
DOCX_DIR = ROOT / "reports" / "docx"
DOCX_DIR.mkdir(parents=True, exist_ok=True)

BLACK = RGBColor(0x00, 0x00, 0x00)


def _set_run_font(run, east_asia: str = "宋体", ascii_font: str = "Times New Roman",
                  size_pt: float = 12.0, bold: bool = False) -> None:
    run.bold = bold
    run.italic = False
    run.font.name = ascii_font
    run.font.size = Pt(size_pt)
    run.font.color.rgb = BLACK
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:cs"), ascii_font)
    rFonts.set(qn("w:eastAsia"), east_asia)


def _cell_margins(cell, top_dxa: int = 80, bottom_dxa: int = 80,
                  left_dxa: int = 100, right_dxa: int = 100) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top_dxa), ("bottom", bottom_dxa), ("left", left_dxa), ("right", right_dxa)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_cell_width_cm(cell, width_cm: float) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcW")):
        tcPr.remove(old)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(int(round(width_cm * 566.929))))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)


def _apply_three_line_borders(tbl) -> None:
    """Apply strict academic three-line table borders: 1.5pt top/bottom, 0.75pt header bottom, no other lines."""
    tblPr = tbl._tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        f'<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideH w:val="none"/>'
        f'<w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    ))
    # Fixed table layout so Word respects explicit column widths
    for old in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(old)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)

    # 0.75pt (sz="6") black bottom border under header row (row 0)
    for cell in tbl.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        for old in tcPr.findall(qn("w:tcBorders")):
            tcPr.remove(old)
        tcPr.append(parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            f'</w:tcBorders>'
        ))


def _set_para_bottom_border(para, sz: str = "6", color: str = "000000") -> None:
    pPr = para._p.get_or_add_pPr()
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color}"/></w:pBdr>'
    ))


def _enable_update_fields_on_open(doc: Document) -> None:
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is None:
        el = OxmlElement("w:updateFields")
        el.set(qn("w:val"), "true")
        settings.append(el)


class AcademicReport:
    """Strict Chinese university academic Word report builder."""

    def __init__(self) -> None:
        self.doc = Document()
        _enable_update_fields_on_open(self.doc)
        self.table_count = 0
        self.fig_count = 0

        # Section 1: Cover & TOC (no header/footer page numbers)
        sec1 = self.doc.sections[0]
        self._setup_a4(sec1)
        sec1.different_first_page_header_footer = False

        # Base Normal style: 宋体小四 (12pt) + Times New Roman, pure black
        normal = self.doc.styles["Normal"]
        normal.font.name = "Times New Roman"
        normal.font.size = Pt(12)
        normal.font.color.rgb = BLACK
        rPr = normal.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:ascii"), "Times New Roman")
        rFonts.set(qn("w:hAnsi"), "Times New Roman")
        rFonts.set(qn("w:eastAsia"), "宋体")

        # Configure built-in Heading 1/2/3 so native Word TOC field works automatically
        for style_name, size_pt, sb, sa in [
            ("Heading 1", 16.0, 12.0, 6.0),
            ("Heading 2", 14.0, 8.0, 4.0),
            ("Heading 3", 12.0, 6.0, 3.0),
        ]:
            st = self.doc.styles[style_name]
            st.font.name = "Times New Roman"
            st.font.size = Pt(size_pt)
            st.font.bold = True
            st.font.color.rgb = BLACK
            srPr = st.element.get_or_add_rPr()
            srFonts = srPr.find(qn("w:rFonts"))
            if srFonts is None:
                srFonts = OxmlElement("w:rFonts")
                srPr.insert(0, srFonts)
            srFonts.set(qn("w:ascii"), "Times New Roman")
            srFonts.set(qn("w:hAnsi"), "Times New Roman")
            srFonts.set(qn("w:eastAsia"), "黑体")
            st.paragraph_format.space_before = Pt(sb)
            st.paragraph_format.space_after = Pt(sa)
            st.paragraph_format.line_spacing = 1.35
            st.paragraph_format.keep_with_next = True

    @staticmethod
    def _setup_a4(sec) -> None:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(2.54)
        sec.bottom_margin = Cm(2.54)
        sec.left_margin = Cm(3.2)   # 21.0 - 6.4 = 14.6 cm printable width!
        sec.right_margin = Cm(3.2)

    def start_body_section(self) -> None:
        """Start Section 2 for main body: add centered header (0.75pt bottom border) & page numbers from 1."""
        sec2 = self.doc.add_section(WD_SECTION.NEW_PAGE)
        self._setup_a4(sec2)
        sec2.header.is_linked_to_previous = False
        sec2.footer.is_linked_to_previous = False

        # Restart page numbering at 1
        sectPr = sec2._sectPr
        pgNumType = OxmlElement("w:pgNumType")
        pgNumType.set(qn("w:start"), "1")
        sectPr.append(pgNumType)

        # Centered Header: 宋体小五 (9pt) + 0.75pt black bottom border
        hp = sec2.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hp.paragraph_format.space_before = Pt(0)
        hp.paragraph_format.space_after = Pt(2)
        hr = hp.add_run("南京信息工程大学操作系统课程实践报告")
        _set_run_font(hr, east_asia="宋体", ascii_font="Times New Roman", size_pt=9.0, bold=False)
        _set_para_bottom_border(hp, sz="6", color="000000")

        # Centered Footer: 第 X 页 (宋体小五 9pt)
        fp = sec2.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.paragraph_format.space_before = Pt(0)
        fp.paragraph_format.space_after = Pt(0)
        r1 = fp.add_run("第 ")
        _set_run_font(r1, east_asia="宋体", ascii_font="Times New Roman", size_pt=9.0)
        fld = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls("w"))
        fp._p.append(fld)
        r2 = fp.add_run(" 页")
        _set_run_font(r2, east_asia="宋体", ascii_font="Times New Roman", size_pt=9.0)

    def cover(self) -> None:
        p1 = self.doc.add_paragraph()
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_before = Pt(36)
        p1.paragraph_format.space_after = Pt(10)
        r1 = p1.add_run("南京信息工程大学")
        _set_run_font(r1, east_asia="黑体", size_pt=24.0, bold=True)

        p2 = self.doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_after = Pt(28)
        r2 = p2.add_run("实验（实习）报告")
        _set_run_font(r2, east_asia="黑体", size_pt=20.0, bold=True)
        _set_para_bottom_border(p2, sz="12", color="000000")

        p3 = self.doc.add_paragraph()
        p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p3.paragraph_format.space_before = Pt(26)
        p3.paragraph_format.space_after = Pt(10)
        r3 = p3.add_run("模拟设计一个简单的操作系统")
        _set_run_font(r3, east_asia="黑体", size_pt=20.0, bold=True)

        p4 = self.doc.add_paragraph()
        p4.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p4.paragraph_format.space_after = Pt(38)
        r4 = p4.add_run("基于四设备异构硬件协同的分布式模拟内核 OS-Sim 与个人桌面 MuyokOS")
        _set_run_font(r4, east_asia="宋体", size_pt=13.0, bold=False)

        # Pure B&W cover info form (borderless with bottom underlines on fill-in cells)
        meta = [
            ["实验名称：", "操作系统课程实践", "日    期：", "2026年12月20日"],
            ["学    院：", "", "专    业：", ""],
            ["年    级：", "", "班    次：", ""],
            ["姓    名：", "", "学    号：", ""],
            ["指导教师：", "", "得    分：", ""],
            ["开源仓库：", "github.com/muyang2715/os-sim", "", ""],
        ]
        tbl = self.doc.add_table(rows=len(meta), cols=4)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        widths = [2.4, 4.9, 2.4, 4.9]
        for ri, row in enumerate(meta):
            for ci, val in enumerate(row):
                cell = tbl.rows[ri].cells[ci]
                _set_cell_width_cm(cell, widths[ci])
                _cell_margins(cell, 90, 90, 60, 60)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                if ci in (1, 3) and not (ri == 5 and ci == 3):
                    cell._tc.get_or_add_tcPr().append(parse_xml(
                        f'<w:tcBorders {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders>'
                    ))
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if ci in (0, 2) else WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                run = p.add_run(val)
                _set_run_font(run, east_asia="宋体", size_pt=11.5, bold=(ci in (0, 2)))

        self.doc.add_paragraph().paragraph_format.space_after = Pt(18)
        self.p(
            "本课程实践围绕操作系统核心机理，自主设计并实现了分布式模拟操作系统内核 OS-Sim 与个人 WebOS 桌面平台 MuyokOS。"
            "系统在全面满足并超越课程最低要求（5 个以上并发进程、四类指令、三态转换、MLFQ 与抢占式动态优先级调度、进程页表、4 项 LRU 快表与 FIFO/LRU/改进型 Clock 页面置换）的基础上，"
            "将 Mac mini、玩客云 WS1608（128G 远程 Swap 块设备与 Docker 宿主机）、Cudy TR1200（OpenWrt 真实网络 I/O 中断控制器）及 ESP32-S3-WROOM-1（讲台物理按键硬件中断源与 RGB 状态灯）四台异构硬件深度协同，"
            "并内置 13 款日常实用及 408 考研大题可视化实验模块。",
            bold_prefix="摘要：",
        )
        self.doc.add_page_break()

    def toc_page(self) -> None:
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(12)
        r = p.add_run("目  录")
        _set_run_font(r, east_asia="黑体", size_pt=16.0, bold=True)

        # Native Word automatic TOC field (levels 1-2)
        tp = self.doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(0)
        tp.paragraph_format.space_after = Pt(8)
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = r' TOC \o "1-2" \h \z \u '
        fld_sep = OxmlElement("w:fldChar")
        fld_sep.set(qn("w:fldCharType"), "separate")
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")

        run_f = tp.add_run()
        _set_run_font(run_f, east_asia="宋体", size_pt=10.5)
        run_f._r.append(fld_begin)
        run_f._r.append(instr)
        run_f._r.append(fld_sep)
        run_tip = tp.add_run("（在 Word 中打开本文件后，请右键此处选择“更新域”以自动生成带页码的正式目录）")
        _set_run_font(run_tip, east_asia="宋体", size_pt=10.5)
        run_end = tp.add_run()
        run_end._r.append(fld_end)

    def h1(self, text: str, new_page: bool = True) -> None:
        if new_page:
            self.doc.add_page_break()
        p = self.doc.add_paragraph(style="Heading 1")
        p.paragraph_format.first_line_indent = Pt(0)
        r = p.add_run(text)
        _set_run_font(r, east_asia="黑体", size_pt=16.0, bold=True)

    def h2(self, text: str) -> None:
        p = self.doc.add_paragraph(style="Heading 2")
        p.paragraph_format.first_line_indent = Pt(0)
        r = p.add_run(text)
        _set_run_font(r, east_asia="黑体", size_pt=14.0, bold=True)

    def h3(self, text: str) -> None:
        p = self.doc.add_paragraph(style="Heading 3")
        p.paragraph_format.first_line_indent = Pt(0)
        r = p.add_run(text)
        _set_run_font(r, east_asia="黑体", size_pt=12.0, bold=True)

    def p(self, text: str, bold_prefix: str = "", indent: bool = True) -> None:
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.35
        if indent:
            p.paragraph_format.first_line_indent = Pt(24)  # 2 Chinese chars at 12pt
        if bold_prefix:
            rb = p.add_run(bold_prefix)
            _set_run_font(rb, east_asia="宋体", size_pt=12.0, bold=True)
        rt = p.add_run(text)
        _set_run_font(rt, east_asia="宋体", size_pt=12.0, bold=False)

    def bullets(self, items: Sequence[str]) -> None:
        for item in items:
            p = self.doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.35
            p.paragraph_format.first_line_indent = Pt(24)
            if "：" in item[:28]:
                head, rest = item.split("：", 1)
                r1 = p.add_run(head + "：")
                _set_run_font(r1, east_asia="宋体", size_pt=12.0, bold=True)
                r2 = p.add_run(rest)
                _set_run_font(r2, east_asia="宋体", size_pt=12.0, bold=False)
            else:
                r = p.add_run(item)
                _set_run_font(r, east_asia="宋体", size_pt=12.0, bold=False)

    def three_line_table(
        self,
        caption: str,
        headers: Sequence[str],
        rows: Sequence[Sequence[str]],
        col_widths_cm: Sequence[float],
        col_aligns: Optional[Sequence[str]] = None,
    ) -> None:
        self.table_count += 1
        # Formal Table Caption above table: 黑体五号(10.5pt)加粗居中, keep_with_next=True
        cp = self.doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(3)
        cp.paragraph_format.line_spacing = 1.2
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        _set_run_font(cr, east_asia="黑体", size_pt=10.5, bold=True)

        tbl = self.doc.add_table(rows=1 + len(rows), cols=len(headers))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        _apply_three_line_borders(tbl)

        align_map = {"c": WD_ALIGN_PARAGRAPH.CENTER, "l": WD_ALIGN_PARAGRAPH.LEFT, "r": WD_ALIGN_PARAGRAPH.RIGHT}
        if col_aligns is None:
            col_aligns = ["c" if w <= 3.0 else "l" for w in col_widths_cm]

        # Header Row
        hdr_row = tbl.rows[0]
        trPr0 = hdr_row._tr.get_or_add_trPr()
        trPr0.append(OxmlElement("w:cantSplit"))
        trPr0.append(OxmlElement("w:tblHeader"))
        for ci, htxt in enumerate(headers):
            cell = hdr_row.cells[ci]
            _set_cell_width_cm(cell, col_widths_cm[ci])
            _cell_margins(cell, 80, 80, 100, 100)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            r = p.add_run(str(htxt))
            _set_run_font(r, east_asia="宋体", size_pt=9.5, bold=True)

        # Data Rows
        for ri, row_data in enumerate(rows):
            row = tbl.rows[ri + 1]
            trPr = row._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            for ci, val in enumerate(row_data):
                cell = row.cells[ci]
                _set_cell_width_cm(cell, col_widths_cm[ci])
                _cell_margins(cell, 80, 80, 100, 100)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                lines = str(val).split("\n")
                align = align_map.get(col_aligns[ci], WD_ALIGN_PARAGRAPH.LEFT)
                for li, line_txt in enumerate(lines):
                    p = cell.paragraphs[0] if li == 0 else cell.add_paragraph()
                    p.alignment = align
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.15
                    r = p.add_run(line_txt)
                    _set_run_font(r, east_asia="宋体", size_pt=9.0, bold=False)

        # Clean 6pt gap after table
        sp = self.doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
        sp.paragraph_format.line_spacing = 1.0

    def figure(self, path: Path, caption: str, explain: str = "", width_cm: float = 14.2) -> None:
        if not path.is_file():
            return
        self.fig_count += 1
        with Image.open(path) as im:
            w_px, h_px = im.size
        h_cm = width_cm * (h_px / max(1, w_px))
        if h_cm > 15.0:
            width_cm *= 15.0 / h_cm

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
        cr = cp.add_run(caption)
        _set_run_font(cr, east_asia="宋体", size_pt=10.5, bold=False)

        if explain:
            # Natural body paragraph without template prefix
            self.p(explain)

    def save(self, filename: str) -> Path:
        out = DOCX_DIR / filename
        self.doc.save(out)
        return out


def build_refactored_capstone() -> Path:
    cmp_data = json.loads((OUT_DIR / "ossim_compare.json").read_text(encoding="utf-8"))
    r = AcademicReport()
    r.cover()
    r.toc_page()
    r.start_body_section()

    # ===================== 第 1 章 =====================
    r.h1("第 1 章  实践题目、设计动机与最低要求逐条达成总览", new_page=False)
    r.h2("1.1 实践背景与三位一体设计理念")
    r.p("操作系统是计算机体系结构中最复杂、最底层的系统软件，它向上为并发应用程序提供虚拟化、隔离与抽象服务，向下精细统筹 CPU 时间片、物理内存页框、磁盘扇区与异步外部中断。在课堂学习中，多级反馈队列（MLFQ）、快表（TLB）、改进型 Clock 页面置换、脏页写回外存与外部 I/O 阻塞唤醒等核心机理往往以静态文字呈现，难以形成系统级直觉。")
    r.p("为了避免作业沦为答辩后即丢弃的一次性命令行玩具，本次实践确立了“内核机理硬核达标 + 异构物理硬件真实联动 + 个人桌面长期实用”三位一体的工程目标：首先以 OS-Sim 内核为绝对核心，把进程调度、分页 MMU、TLB、页面置换与外部中断做到可单步追踪、可横向对比、可自动化回归测试；其次用四台真实硬件替代纯软件空转，让脏页真正落盘到 128G 硬盘、让路由器真正闪烁 LED 触发 TCP 中断、让教室手里的 ESP32-S3 物理按键真正向内核注入进程；最后构建 MuyokOS 个人桌面，将课程所学与日常开发、408 考研复习融为一体。")

    r.h2("1.2 实践指导书最低要求逐条核验矩阵")
    r.three_line_table(
        "表 1-1  实践指导书最低要求逐条核验矩阵",
        ["实践最低要求", "OS-Sim 工程实现方案与实测指标", "达成度"],
        [
            ["5 个以上并发进程", "内置 default / thrashing / io_intensive / practical_homelab 四套 5+ 进程负载；支持网页端与 ESP32-S3 物理按键运行时动态创建新进程", "超额达成"],
            ["读/写内存、输入/输出指令", "完整支持 READ、WRITE、INPUT、OUTPUT 四类指令，解析 16 位虚拟地址、标记脏页内容并携带外设 I/O 业务载荷", "完全满足"],
            ["运行、阻塞、就绪三态转换", "完整实现 READY / RUNNING / BLOCKED / TERMINATED 状态机，阻塞态由真实 TR1200 路由器 TCP 中断异步唤醒", "完全满足"],
            ["≥10 页、≥5 缺页、≥3 置换", "标准负载 31 次访存覆盖 18 个独立虚拟页号，实测产生 24 次缺页中断、18 次页面置换与 7~8 次脏页写回远程硬盘", "大幅超越"],
            ["进程页表 + 快表 (TLB)", "每进程维护私有页表（PFN、Valid、Dirty、Ref 位）与全局 4 项全相联 LRU 快表，逐条展示翻译命中流水线", "完全满足"],
            ["动态优先级 / MLFQ 调度", "同时实现多级反馈队列 (L0 q=2 / L1 q=4 / L2 q=8) 与抢占式动态优先级（带老化防饥饿），支持界面一键切换", "双算法"],
            ["页面置换算法", "同时实现 FIFO、LRU、改进型 Clock 三种算法，内置离线一键多算法横向对比与 CSV/Markdown 报告导出", "三算法"],
            ["拓展：中断、设备与文件系统", "接入 TR1200 OpenWrt 真实网络 I/O 中断、玩客云 128G 远程 Swap 块设备与个人云盘、ESP32-S3 物理按键中断与 RGB 状态灯", "硬核拓展"],
        ],
        col_widths_cm=[3.6, 8.8, 2.2],
        col_aligns=["l", "l", "c"],
    )

    r.h2("1.3 核心创新亮点提炼")
    r.p(
        "第一，四种真实芯片架构跨网协同（ARM64 Mac mini、ARMv7 玩客云 128G、MIPS Cudy TR1200 与 Xtensa LX7 ESP32-S3）；"
        "第二，拒绝假模拟，脏页经 TCP :9002 真实 fsync 写入玩客云 128G 外接盘 virtual_disk.img，I/O 阻塞由 OpenWrt 路由器闪灯采集真实负载后回传 :9001 唤醒；"
        "第三，教室现场可交互，手持 ESP32-S3 通过 Windows 串口桥接与母路由器 DNAT 跨校园网直连工作室集群，按 BOOT 键即可在投影仪上看到新进程实时进入 OS-Sim 调度队列。",
        bold_prefix="核心设计亮点：",
    )

    # ===================== 第 2 章 =====================
    r.h1("第 2 章  四设备异构分布式系统总体架构与跨校园网部署方案")
    r.h2("2.1 三层架构与四设备不可替代分工")
    r.p("系统从上至下划分为教室现场演示层、核心内核与桌面层、异构外设与存储执行层三大层次。每一台物理设备均承担不可替代的系统职能，共同构成一套真实的微型分布式操作系统实验集群。")
    r.figure(
        CHART_DIR / "capstone_arch.png",
        "图 2-1  OS-Sim & MuyokOS 四设备异构分布式操作系统三层总体架构图",
        "架构图清晰呈现了教室与工作室跨校园网的数据流向：上层教室 Windows 承担展示与 ESP32 USB 串口桥接；中层 Mac mini 运行 OS-Sim 核心内核与 MuyokOS 桌面；底层玩客云与 TR1200 分别提供 128G 远程块设备、Docker 宿主与真实网络 I/O 中断服务。",
    )
    r.three_line_table(
        "表 2-1  四设备异构硬件节点职责与通信协议规划",
        ["物理设备节点", "硬件与 OS 环境", "承担的 OS 子系统职责", "通信端口与协议"],
        [
            ["Mac mini\n(192.168.1.124)", "Apple Silicon ARM64\nmacOS", "OS-Sim 异步内核主机与 MuyokOS 桌面宿主，负责 CPU 调度、MMU 分页、WebSocket 推送与 408 实验套件", "HTTP/WS :8000\nIRQ :9001\nWebOS :8088"],
            ["玩客云 WS1608\n(192.168.1.158)", "ARMv7 四核 / 1GB\nArmbian + 128G USB", "远程外存 Swap 块设备（virtual_disk.img 脏页落盘）、128G 个人无线云盘后端、Docker 容器宿主机", "TCP Swap :9002\nSSH 免密管理"],
            ["Cudy TR1200\n(192.168.1.150)", "MT7628 MIPS / 16MB\nOpenWrt 24.10.8", "外部 I/O 设备控制器：接收 IO_REQ 后闪烁板载 LED、采集实时负载、流量与 ARP 在线终端数并回发中断", "TCP I/O :9000\n回传 :9001"],
            ["ESP32-S3-WROOM-1\n（教室手持实物）", "Xtensa LX7 双核\n16MB Flash / 8MB PSRAM", "讲台物理硬件中断源与 OS 状态指示灯：按 BOOT 键注入新进程；WS2812 RGB 实时映射内核运行、缺页与阻塞态", "USB 串口 115200\nHTTP 桥接 :8088"],
        ],
        col_widths_cm=[3.1, 3.2, 5.4, 2.9],
        col_aligns=["c", "c", "l", "c"],
    )

    r.h2("2.2 教室-工作室跨校园网 DNAT 端口转发与零认证演示方案")
    r.p("由于 Mac mini、玩客云与 TR1200 均通过千兆有线部署在工作室母路由器（OpenWrt，LAN 192.168.1.0/24，上游校园网 WAN IP 10.44.95.85）下，为了在教室现场直接流畅展示整套系统而无需忍受远程桌面的画质压缩与延迟，本系统在母路由器防火墙中配置了两条精确的 DNAT 端口转发规则：WAN:8088 转发至 192.168.1.124:8088，WAN:8000 转发至 192.168.1.124:8000。")
    r.p("实测证明，教室内连入校园网的 Windows 终端（如 10.40.21.125）可直接通过浏览器秒开 http://10.44.95.85:8088 与 http://10.44.95.85:8000。同时，教室手持的 ESP32-S3 通过 USB 线直连 Windows 笔记本供电通信，由 Windows 上的 esp32/win_bridge.py 经校园网转发至工作室，彻底规避了单片机无法完成校园网 Web Portal 认证的顽疾，确保答辩现场稳定可控。")

    r.h2("2.3 全集群后台服务端口与持久化托管规划")
    r.three_line_table(
        "表 2-2  全集群后台常驻服务端口与持久化托管方案",
        ["常驻服务进程", "所在设备", "监听端口", "持久化与容错策略"],
        [
            ["uvicorn kernel.main:app", "Mac mini\n(.124)", ":8000\nIRQ :9001", "FastAPI + AsyncIO 单进程异步事件循环，断连自动恢复"],
            ["uvicorn webos.app:app", "Mac mini\n(.124)", ":8088", "自动热扫描 plugins/ 目录，异常设备平滑降级到本地模式"],
            ["os-sim-swap.service", "玩客云\n(.158)", ":9002", "Linux systemd 托管，Restart=always，开机自启直挂 /mnt/data"],
            ["router_io_daemon.sh", "TR1200\n(.150)", ":9000", "OpenWrt start-stop-daemon 托管 100KB socat，零内存泄漏"],
            ["esp32/win_bridge.py", "教室 Windows", "USB COM\n↔ :8088", "内置 ProxyHandler({}) 绕过系统代理，自动扫描 COM 口"],
        ],
        col_widths_cm=[3.8, 2.3, 2.3, 6.2],
        col_aligns=["l", "c", "c", "l"],
    )

    # ===================== 第 3 章（核心重点！） =====================
    r.h1("第 3 章  OS-Sim 核心内核深度解析与全模块运行实景")

    r.h2("3.1 PCB 数据结构、四类指令微语义与四套内置负载画像")
    r.p("OS-Sim 内核（kernel/）严格遵循现代操作系统分层微内核思想，将进程模型（models.py）、处理器调度（scheduler.py）、内存管理单元（memory.py）、外存块设备（disk.py）、异步中断控制（interrupt.py）与主时钟执行引擎（engine.py）清晰解耦。每个并发进程在内核中均由唯一的进程控制块（PCB）实例描述，完整维护静态标识、动态调度上下文、私有虚拟地址映射与性能统计指标。")
    r.three_line_table(
        "表 3-1  OS-Sim 进程控制块 (PCB) 核心数据结构字段定义",
        ["PCB 核心字段", "数据类型", "取值范围", "内核更新时机与作用说明"],
        [
            ["pid / name", "int / str", "1..N / 业务名", "进程全局唯一标识符与可读名称（如 MatrixCalc、ESP32-IRQ-1）"],
            ["state", "ProcessState", "READY / RUNNING\nBLOCKED / TERMINATED", "严格受控的四态生命周期状态机，杜绝非法状态跃迁"],
            ["priority", "int", "1 ~ 10", "动态优先级调度依据：时间片用尽减 1，就绪老化满 4 Tick 加 1"],
            ["queue_level", "int", "0 (L0) / 1 (L1) / 2 (L2)", "MLFQ 队列层级：新进程入 L0，时间片耗尽降级，老化满 8 Tick 晋升回 L0"],
            ["time_slice_remaining", "int", "L0=2, L1=4, L2=8", "当前分配到的剩余时间片，每执行 1 条指令递减 1，归零触发调度重排"],
            ["wait_age", "int", "0 ~ 8", "就绪队列连续等待计数，用于触发防饥饿老化提升，获得 CPU 后清零"],
            ["blocked_reason", "Optional[str]", "IO:sensor / IO:printer", "记录进程进入 BLOCKED 态等待的外设标识，供中断唤醒与界面展示"],
            ["instructions / pc", "List / int", "指令数组 / 0..len", "存放 READ / WRITE / INPUT / OUTPUT 序列与程序计数器 PC"],
            ["page_table", "Dict[int, PTE]", "VPN → PTE(pfn, V, D, R)", "进程私有页表，维护虚拟页号到物理帧号的离散映射与状态标志位"],
            ["metrics", "ProcessMetrics", "arrival / start / finish", "精确统计首次响应时间、累计就绪等待时间与总周转时间"],
        ],
        col_widths_cm=[3.2, 2.3, 3.1, 6.0],
        col_aligns=["l", "c", "c", "l"],
    )
    r.p("在指令集微架构层面，OS-Sim 支持四类覆盖计算、访存与外部交互的原子指令，每条指令占用 1 个内核时钟周期（Tick），其对内核各子系统的精确微操作如表 3-2 所示。")
    r.three_line_table(
        "表 3-2  OS-Sim 四类指令微周期执行语义对照表",
        ["指令格式", "类别", "MMU / 内存行为", "调度与状态机行为"],
        [
            ["READ 0x0110", "读内存", "拆分 VPN=1, Off=0x10；查 TLB 与页表；缺页则调入或置换；置 R=1，不改 D", "PC+1，剩余时间片减 1；若 PC 达末尾则转 TERMINATED"],
            ["WRITE 0x0220", "写内存", "走完整 MMU 翻译；置 R=1 且置脏位 D=1；写入含进程名与页号的 UTF-8 标记页数据", "PC+1，剩余时间片减 1；后续该页若被置换必触发远程 Swap 写回"],
            ["INPUT sensor", "外部输入", "不访存；构造含 pid/device/data 的 JSON 请求 IO_REQ 异步发往 TR1200 :9000", "PC+1；立即将进程由 RUNNING 置为 BLOCKED 并让出 CPU，等待 IRQ_DONE"],
            ["OUTPUT printer", "外部输出", "不访存；异步发送 IO_REQ 至 TR1200 触发路由器物理 LED 闪烁与负载采集", "PC+1；进程转 BLOCKED，保留原 MLFQ 层级待外部中断唤醒后优先恢复"],
        ],
        col_widths_cm=[2.6, 1.7, 5.3, 5.0],
        col_aligns=["c", "c", "l", "l"],
    )
    r.p("以默认标准负载（kernel/workloads/default_workload.json，配置 6 个物理帧、4 项 TLB）为例，5 个并发进程在 arrival_tick=0 同时到达，共计 37 条指令（其中 31 次访存、6 次外部 I/O），覆盖 18 个互不相同的虚拟页号（VPN 0x01 ~ 0x12），其逐进程画像如表 3-3 所示。")
    r.three_line_table(
        "表 3-3  默认标准 5 进程工作负载 (default_workload.json) 逐进程画像",
        ["进程名称", "优先级", "指令数", "访存覆盖 VPN 集合", "外部 I/O 外设", "设计考察意图"],
        [
            ["P1 MatrixCalc", "7", "9 条", "VPN 1, 2, 3, 4, 5\n（含 2 次写）", "OUTPUT printer", "高密访存、局部性重访与脏页产生"],
            ["P2 SensorDaemon", "8", "7 条", "VPN 6, 7, 8\n（含 2 次写）", "INPUT sensor\nOUTPUT printer", "首条即 I/O 阻塞，验证让出 CPU 与保级唤醒"],
            ["P3 LogAggregator", "5", "7 条", "VPN 9, 10, 11, 12\n（含 2 次写）", "OUTPUT printer", "制造跨进程页框竞争，触发页面置换"],
            ["P4 DataIndexer", "6", "7 条", "VPN 13, 14, 15, 1\n（含 2 次写）", "INPUT disk_ctrl", "交叉读写与磁盘 I/O，验证同号 VPN 进程隔离"],
            ["P5 ReportBuilder", "4", "7 条", "VPN 16, 17, 18, 2\n（含 2 次写）", "OUTPUT printer", "验证低优先级进程在老化机制下的防饥饿效果"],
        ],
        col_widths_cm=[2.6, 1.3, 1.3, 2.8, 2.4, 4.2],
        col_aligns=["l", "c", "c", "c", "c", "l"],
    )
    r.p("在此基础上，系统还内置了另外三套针对性基准负载，便于在监控台下拉菜单中一键切换不同压测场景，汇总如表 3-4。")
    r.three_line_table(
        "表 3-4  OS-Sim 四套内置基准工作负载配置与考察目标",
        ["工作负载 ID", "进程与内存配置", "核心压测目标"],
        [
            ["default_workload", "5 进程 · 6 帧 · 4 项 TLB", "全面覆盖四类指令与三态转换，稳定产生 24 次缺页、18 次置换与 7~8 次脏页写回"],
            ["thrashing_workload", "5 进程 · 8 帧 · 4 项 TLB", "构造热点循环与脏净混合访存，拉开 FIFO / LRU / 改进型 Clock 的性能差距"],
            ["io_intensive_workload", "5 进程 · 密集 INPUT/OUTPUT", "高强度压测 TR1200 路由器异步 TCP 中断，展示多进程并发阻塞与乱序唤醒"],
            ["practical_homelab", "5 家庭实验室业务进程", "映射相册备份、路由巡检、4K 转码切片、音乐索引与日志压缩五类真实业务"],
        ],
        col_widths_cm=[3.5, 3.6, 7.5],
        col_aligns=["l", "c", "l"],
    )

    r.h2("3.2 主时钟引擎单 Tick 七步执行流水线与前 10 Tick 实测追踪")
    r.p("OS-Sim 的主时钟循环位于 kernel/engine.py 的 step() 协程中。为了确保并发调度、老化防饥饿、内存翻译与统计指标严格确定且无竞态，每一个系统时钟滴答（Tick）严格按以下 7 个原子阶段顺序推进：")
    r.bullets([
        "阶段一（时钟递增与新进程检入）：全局时钟 tick 加 1，扫描所有 arrival_tick 等于当前 tick 的进程，调用 scheduler.enqueue_ready() 置入就绪队列。",
        "阶段二（就绪队列等待统计与老化防饥饿）：所有处于 READY 态的进程 wait_ticks 加 1，并执行 scheduler.age_waiting_processes()，对长期未获调度的进程触发老化晋升。",
        "阶段三（调度器择优与抢占判定）：调用 scheduler.select_next() 确定本 Tick 占用 CPU 的运行进程；若高优先级队列出现新就绪进程或刚被外部 IRQ 唤醒，立即抢占当前运行进程并将其退回就绪队列。",
        "阶段四（取指译码与指令执行）：若 CPU 非空，按 pc 取出 instructions[pc]。若为 READ/WRITE，调用 mmu.access() 完成地址翻译、TLB 与页表更新及缺页置换；若为 INPUT/OUTPUT，则将进程移入 BLOCKED 队列并经 interrupt.send_io_request() 向 TR1200 发出异步请求。",
        "阶段五（时间片扣减与进程终结检查）：pc 加 1 且 time_slice_remaining 减 1。若 pc 到达指令末尾且未阻塞，则调用 move_to_terminated() 释放该进程在 TLB 中的残留项并记录周转时间；否则若时间片归零，调用 on_time_slice_expired() 执行降级重排。",
        "阶段六（甘特图与统计快照归档）：向 gantt 轨迹追加当前 Tick 运行的 PID（空闲记为 IDLE），更新 CPU 利用率、平均等待与周转时间及最近一次 MMU/IO 事件。",
        "阶段七（WebSocket 实时广播）：将完整 JSON 状态快照异步推送至所有已连接的 /ws/monitor 浏览器客户端与 TUI 终端，实现毫秒级界面同步。",
    ])
    r.p("表 3-5 追踪了默认负载（MLFQ + 改进型 Clock）在前 10 个关键 Tick 中的真实调度与访存演进过程，直观展示了时间片轮转、TLB 命中、I/O 阻塞切换与外部中断抢占恢复。")
    r.three_line_table(
        "表 3-5  默认负载 (MLFQ + Clock) 前 10 Tick 调度与访存演进实测追踪",
        ["Tick", "运行进程", "队列", "执行指令", "MMU / I/O 实时事件", "关键队列状态变化"],
        [
            ["T=1", "P1 MatrixCalc", "L0", "READ 0x0110", "TLB 未命中，缺页装入 Frame #0 (VPN1)", "P1 剩余时间片 q=1"],
            ["T=2", "P1 MatrixCalc", "L0", "READ 0x0118", "TLB 命中 (Frame #0, R=1)", "P1 时间片耗尽，降级入 L1"],
            ["T=3", "P2 SensorDaemon", "L0", "INPUT sensor", "发 TCP IO_REQ 至 TR1200 阻塞", "P2 转 BLOCKED（保级 L0）"],
            ["T=4", "P3 LogAggregator", "L0", "READ 0x0910", "缺页装入 Frame #1 (VPN9)", "P3 剩余时间片 q=1"],
            ["T=5", "P3 LogAggregator", "L0", "READ 0x0914", "TLB 命中 (Frame #1, R=1)", "P3 时间片耗尽，降级入 L1"],
            ["T=6", "P4 DataIndexer", "L0", "READ 0x0D10", "缺页装入 Frame #2 (VPN13)", "P4 剩余时间片 q=1"],
            ["T=7", "P4 DataIndexer", "L0", "READ 0x0D18", "TLB 命中 (Frame #2, R=1)", "P4 时间片耗尽，降级入 L1"],
            ["T=8", "P5 ReportBuilder", "L0", "READ 0x1010", "缺页装入 Frame #3 (VPN16)", "P5 剩余时间片 q=1"],
            ["T=9", "P5 ReportBuilder", "L0", "READ 0x1014", "TLB 命中 (Frame #3, R=1)", "P5 降入 L1；IRQ_DONE 唤醒 P2 回 L0"],
            ["T=10", "P2 SensorDaemon", "L0", "WRITE 0x0610", "缺页装入 Frame #4 (VPN6, Dirty=1)", "P2 凭 L0 优先抢占 L1 队列立即执行"],
        ],
        col_widths_cm=[1.1, 2.5, 0.9, 2.3, 4.1, 3.7],
        col_aligns=["c", "l", "c", "c", "l", "l"],
    )

    r.h2("3.3 双模式处理器调度器：MLFQ 降级保级与抢占式动态优先级老化")
    r.p("kernel/scheduler.py 通过策略模式同时封装了多级反馈队列（MLFQ）与抢占式动态优先级（DYNAMIC_PRIORITY）两种工业级调度算法，且支持在监控台顶部随时热切换。两种策略的核心参数与行为差异如表 3-6 所示。")
    r.three_line_table(
        "表 3-6  MLFQ 与抢占式动态优先级调度器机制维度对比",
        ["机制维度", "多级反馈队列 (MLFQ)", "抢占式动态优先级 (DYNAMIC_PRIORITY)"],
        [
            ["就绪队列组织", "三级队列 mlfq_queues[0..2]，时间片分别为 L0=2、L1=4、L2=8", "单就绪队列 ready_queue，按动态 priority (1~10) 降序选优"],
            ["抢占触发条件", "每次 select_next 扫描 range(running.queue_level)，更高优队列非空立即抢占", "若就绪队列存在 priority 严格大于当前运行进程的作业，立即抢占"],
            ["时间片耗尽惩罚", "queue_level 逐级下沉（L0→L1→L2），时间片翻倍，降低长作业调度频率", "priority = max(1, priority - 1) 轻微降权，抑制长计算进程垄断 CPU"],
            ["I/O 阻塞唤醒待遇", "调用 enqueue_ready(reset_to_top=False) 保留原高优层级，偏向交互/I/O 任务", "恢复就绪态并保留当前优先级，若高于正在运行进程则立刻抢占恢复"],
            ["防饥饿老化机制", "L1/L2 队列中 wait_age 满 AGING_THRESHOLD=8 Tick 自动晋升回 L0 并重置 q=2", "就绪队列中 wait_age 每满 4 Tick 自动提权 priority = min(10, priority + 1)"],
        ],
        col_widths_cm=[2.8, 5.9, 5.9],
        col_aligns=["c", "l", "l"],
    )
    r.p(
        "在多级反馈队列中，若高优先级 L0 队列源源不断涌入新创建的短作业或频繁 I/O 唤醒进程，已沉入 L2 的后台计算任务可能永远得不到 CPU；而在抢占式优先级调度中，低优先级任务（如 P5, priority=4）同样可能被高优任务无限期压制。OS-Sim 在两种策略中分别设置了 8 Tick 跨级晋升（L1/L2 → L0）与 4 Tick 优先级递增（+1）机制，并在内核日志中显式输出 AGING BOOST / PRIORITY AGING 事件，使防饥饿过程完全可见。",
        bold_prefix="老化机制的必要性：",
    )

    r.h2("3.4 请求分页 MMU、4 项 LRU 快表一致性与三大页面置换算法剖析")
    r.p("内存管理单元（kernel/memory.py）是操作系统虚拟内存实验的核心载体。系统固定页大小 PAGE_SIZE = 256 字节（8 位页内偏移），16 位虚拟地址按 vpn = vaddr >> 8、offset = vaddr & 0xFF 拆解。MMU 内部维护三层紧密联动的数据结构：")
    r.bullets([
        "物理页框表（List[Frame]）：共 num_frames 项（默认 6 帧，抖动负载 8 帧），每帧精确记录 frame_num、当前归属 pid、vpn、valid、dirty、referenced、loaded_tick（FIFO 依据）、last_access_tick（LRU 依据）以及 256 字节真实字节数组 data（支持 preview() 提取可读 UTF-8 业务标签）。",
        "进程私有页表（PCB.page_table）：每个进程独立维护 Dict[int, PTE]，实现不同进程间相同虚拟页号（如 P1 与 P4 均访问 VPN 1）的完全物理隔离。",
        "全局 4 项全相联 LRU 快表（MMU.tlb）：每条 TLBEntry 记录 (pid, vpn, frame_num, last_used_tick)。命中时 O(1) 更新时间戳并直接返回物理帧号；未命中回填且满 4 项时，淘汰 last_used_tick 最小的条目。",
    ])
    r.p("完整地址翻译、缺页中断处理、页面置换与玩客云远程脏页写回的 6 步流水线如图 3-1 所示。")
    r.figure(
        CHART_DIR / "capstone_mmu_flow.png",
        "图 3-1  OS-Sim 请求分页 MMU 地址翻译、4 项 LRU 快表与远程 128G Swap 脏页写回流水线",
        "流水线清晰区分了快表命中快速路径与缺页中断慢速路径：TLB 命中直接拼物理地址 PA = (PFN << 8) | Offset；若页表 Valid=0 则触发缺页，物理帧满时按所选算法挑出牺牲帧，若 Dirty=1 则经 TCP :9002 真实写入玩客云 virtual_disk.img，随后换入新页并同步刷新页表与 TLB。",
    )
    r.p("在工程实现中，MMU 特别处理了容易被忽略的 TLB 一致性（Coherency）问题：当物理帧 Frame #k 中的旧页面 (evict_pid, evict_vpn) 被置换淘汰时，内核不仅将原进程页表项 PTE.valid 置为 False，还必须立刻调用 _invalidate_tlb_entry(evict_pid, evict_vpn) 清除快表中对应的陈旧映射；当某进程终止退出时，调用 flush_tlb(pid) 彻底清理其残留快表项，从根源杜绝跨进程地址误译。")
    r.p("对于物理帧已满时的牺牲帧选择（_select_victim_frame），OS-Sim 严格实现了 FIFO、LRU 与改进型 Clock 三种置换算法，其底层数据结构与淘汰逻辑对比如表 3-7 所示。")
    r.three_line_table(
        "表 3-7  FIFO、LRU 与改进型 Clock 页面置换算法底层实现对比",
        ["置换算法", "核心数据结构与判定依据", "区分脏净页", "算法特点与工程权衡"],
        [
            ["FIFO\n（先进先出）", "维护 _fifo_queue 装入顺序队列，淘汰最早装入物理帧（loaded_tick 最小）", "否", "实现最简 O(1)，但无视页面访问频率，可能误删热页并引发 Belady 异常"],
            ["LRU\n（最近最久未用）", "每次读写更新 frame.last_access_tick = tick，淘汰时间戳最小帧", "否", "紧贴时间局部性，属堆栈算法永无 Belady 异常，但未规避脏页写盘代价"],
            ["改进型 Clock\n（Enhanced Clock）", "环形指针 clock_hand + 四轮扫描 (pass 0~3)，综合检查 (referenced, dirty)", "是\n（优先汰净页）", "第 1 轮找 (0,0) 不清 R；第 2 轮找 (0,1) 且扫过清 R；第 3 轮找 (0,0)；第 4 轮必中 (0,1)。实测将远程 Swap 写盘次数降低 33.3%"],
        ],
        col_widths_cm=[2.6, 4.3, 2.0, 5.7],
        col_aligns=["c", "l", "c", "l"],
    )

    r.h2("3.5 玩客云 128G 远程 Swap 块设备协议、页槽寻址与容错降级")
    r.p("为使虚拟内存的脏页写回外存不再是空洞的计数器加 1，本系统在玩客云 WS1608（192.168.1.158，Armbian + 外接 128G 硬盘挂载于 /mnt/data）上部署了由 systemd 持久化托管的远程块设备守护进程 io_device/swap_daemon.py（监听 TCP :9002）。")
    r.p(
        "当 MMU 淘汰一个 Dirty=1 的物理页框时，kernel/disk.py 按确定性公式 byte_offset = (pid × 32 + vpn) × 256 计算磁盘物理字节偏移（每页定长 256 字节，每进程预留 32 个连续页槽，彻底隔离不同进程的同号虚拟页）。同时，WRITE 指令写入页帧的 256B 数据头部会编码清晰 UTF-8 标签（如 P1:MatrixCalc|VPN=2|T=10|DIRTY），写入 /mnt/data/virtual_disk.img 后执行 flush 与 fsync 落盘，在玩客云上可直接验证真实落盘的脏页记录。",
        bold_prefix="远程 Swap 页槽寻址与落盘验证：",
    )
    r.three_line_table(
        "表 3-8  玩客云 128G 远程 Swap 与存储守护进程 TCP 协议命令表",
        ["TCP 协议命令", "请求报文格式", "玩客云底层执行动作与返回值"],
        [
            ["WRITE_PAGE", "WRITE_PAGE <pid> <vpn> <b64_256B>", "按槽位偏移写入 256B 原始字节至 /mnt/data/virtual_disk.img 并 fsync，返回 OK"],
            ["READ_PAGE", "READ_PAGE <pid> <vpn>", "从对应槽位读取 256B 数据并 Base64 编码回传内核，缺页调入时恢复原脏页数据"],
            ["SYS_INFO", "SYS_INFO", "实时采集 /mnt/data 128G 磁盘余量、/proc/meminfo 内存与 ARM SoC 芯片温度"],
            ["FILE_LIST / PUT\nFILE_GET / DEL", "FILE_* <name> [b64]", "直接操作 /mnt/data/os_sim_files/，同时支撑 MuyokOS 128G 无线云盘与流式播放"],
        ],
        col_widths_cm=[2.8, 4.6, 7.2],
        col_aligns=["c", "l", "l"],
    )
    r.p("此外，VirtualDisk 驱动内置了健壮的容错降级机制：若未配置 OS_SIM_SWAP_HOST 或远程玩客云临时断电离线，驱动会在超时捕获后自动透明切换至本地 ./virtual_disk.img 镜像文件继续读写，保证任何网络环境下 OS-Sim 内核都能零崩溃运行。")

    r.h2("3.6 Cudy TR1200 OpenWrt 真实网络 I/O 中断闭环与时序剖析")
    r.p("在真实计算机体系结构中，CPU 与外部设备（磁盘、网卡、打印机）通过异步中断线解耦，避免处理器在慢速 I/O 期间空转。OS-Sim 通过 kernel/interrupt.py 构建了完整的跨机异步 TCP 中断闭环：")
    r.bullets([
        "内核侧双工通道：一方面作为异步 TCP 客户端向 Cudy TR1200（192.168.1.150:9000）发送 JSON 格式 IO_REQ（含 pid、device、data、callback_host、callback_port=9001）；另一方面在本地 0.0.0.0:9001 启动 AsyncIO TCP 服务端持续监听外部 IRQ_DONE 回调。",
        "路由器侧极简守护（io_device/router_io_daemon.sh）：受限于 TR1200 仅 16MB NOR 闪存无法安装 Python，我们采用仅 100KB 的 socat 搭配 OpenWrt 原生 Ash Shell 实现：每当 9000 端口收到 IO_REQ，立刻操作 /sys/class/leds 触发路由器物理 LED 闪烁，实时读取 /proc/loadavg、/sys/class/net/br-lan/statistics/rx_bytes 与 /proc/net/arp 在线主机数（实测回传 load=0.13 rx=571323B clients=6），经过 1 秒模拟外设处理延时后主动连接 Mac mini 的 9001 端口回发 IRQ_DONE。",
        "中断响应与唤醒：内核 9001 端口收到 IRQ_DONE 后立即触发 engine.handle_irq()，将对应 PID 从 BLOCKED 队列移回 READY 队列（MLFQ 保持原高优层级），并将真实路由遥测写入内核日志与前端拓扑卡片。",
    ])
    r.figure(
        CHART_DIR / "capstone_irq_seq.png",
        "图 3-2  四设备异构硬件真实异步 TCP 中断、远程 Swap 落盘与 ESP32-S3 双向联动时序图",
        "时序图完整刻画了 6 条真实跨设备交互链路：步骤一至二为 TR1200 路由器真实 I/O 阻塞与 IRQ_DONE 唤醒闭环；步骤三至四为玩客云 128G 远程脏页 fsync 落盘闭环；步骤五至六为教室手持 ESP32-S3 物理按键注入进程与内核驱动 RGB 状态灯闭环。",
    )

    r.h2("3.7 OS-Sim 五大视图与多运行态实景截图逐图精解")
    r.p("OS-Sim 监控台（monitor_ui/index.html）通过 WebSocket（/ws/monitor）毫秒级同步内核状态，采用五大独立功能标签页清晰分层展示复杂内核数据，避免一屏堆砌。以下 7 张全屏高清实景截图逐一验证了内核全部关键机制。")

    r.figure(
        SS_DIR / "ossim_1_overview_mlfq.png",
        "图 3-3  OS-Sim 总览与设备拓扑视图（MLFQ 三级队列、5 进程 PCB 表与四机拓扑）",
        "顶部 SVG 拓扑图实时标注 Mac mini 内核主机、Cudy TR1200 路由器与玩客云 128G 外存的在线与工作状态；中部 KPI 指标卡实时刷新系统时钟 Tick、CPU 利用率、TLB 命中率、缺页率与脏页写回次数；下方同步呈现 MLFQ L0(q=2)/L1(q=4)/L2(q=8) 三级队列、BLOCKED 队列及 5 个进程的完整 PCB 状态表。",
    )
    r.figure(
        SS_DIR / "ossim_6_dynprio_lru.png",
        "图 3-4  OS-Sim 热切换至抢占式动态优先级调度与 LRU 页面置换实时运行截图",
        "通过顶部下拉框将调度器热切换为 DYNAMIC_PRIORITY、置换算法切换为 LRU 后，调度面板自动切换为动态优先级就绪视图，高优先级进程抢占低优先级进程与等待老化递增行为清晰可见，验证了双调度器无缝切换能力。",
    )
    r.figure(
        SS_DIR / "ossim_2_memory_tlb.png",
        "图 3-5  OS-Sim 内存与页表专属视图（物理页框 V/D/R、4 项 LRU 快表与进程私有页表）",
        "本视图完整呈现虚拟内存映射细节：左侧逐帧展示 6 个物理页框卡片，标明当前驻留的 PID、VPN、有效位 V、脏位 D（WRITE 指令置 1 高亮）、访问位 R、Clock 扫描指针以及页内 UTF-8 业务数据预览；右侧同步呈现 4 项全相联 LRU 快表（TLB）缓存条目与各进程私有页表映射明细。",
    )
    r.figure(
        SS_DIR / "ss_ossim_thrash.png",
        "图 3-6  OS-Sim 8 帧抖动基准负载 (Thrashing) 高频缺页与脏页写回实时监控截图",
        "切换至 8 帧抖动基准负载后，多进程工作集总和超过物理内存容量，画面直观捕捉到高频缺页中断、密集页面置换与远程 Swap 脏页写回飙升的典型系统抖动现象。",
    )
    r.figure(
        SS_DIR / "ossim_7_io_blocked_tr1200.png",
        "图 3-7  OS-Sim I/O 密集型负载下多进程阻塞等待 TR1200 路由器真实 TCP 中断截图",
        "在 io_intensive_workload 下，多个进程连续发起 INPUT/OUTPUT 后挂入 BLOCKED 队列，顶部路由器拓扑节点同步亮起等待中断 PID 计数；期间 CPU 立即切走执行其他就绪进程，收到 TR1200 的 IRQ_DONE 后阻塞进程瞬间回归就绪，完整演示了异步 I/O 的并发增益。",
    )
    r.figure(
        SS_DIR / "ossim_4_kernel_logs.png",
        "图 3-8  OS-Sim 内核日志专属视图（逐 Tick 记录调度、TLB 命中、缺页置换与 IRQ 唤醒）",
        "按时间轴精确审计每一个 Tick 内的全部内核微事件，涵盖调度切换、老化晋升（AGING BOOST）、TLB 命中与未命中、缺页置换（标明牺牲页与是否脏写回）以及外部 TR1200 IRQ_DONE 唤醒记录，具备极强可追溯性。",
    )
    r.figure(
        SS_DIR / "ossim_5_homelab_tools.png",
        "图 3-9  OS-Sim 实用工具专属视图（玩客云 128G 外存状态、NAS 文件与 TR1200 LED 巡检）",
        "将操作系统存储与设备管理延伸至真实硬件操作：左侧实时读取玩客云 128G 硬盘容量、可用内存与芯片温度，支持文件直传与下载；右侧支持一键闪烁 TR1200 路由器物理 LED 并回显路由器实时负载、流量与在线终端数。",
    )

    r.h2("3.8 OS-Sim 内核 REST API、WebSocket 广播与快照结构规范")
    r.p("OS-Sim 内核通过解耦的 RESTful API 与 WebSocket 推送通道，同时驱动 Web 五标签监控台、字符终端 TUI（monitor_ui/tui_app.py）及 ESP32-S3 硬件联动控制器。每次广播的快照 JSON 包含 tick、running、scheduler、mmu、last_mmu_event、last_io_payload、processes、gantt、logs 与 summary 共 10 个顶层字段，全部控制接口规范如表 3-9 所示。")
    r.three_line_table(
        "表 3-9  OS-Sim 内核 REST API 与 WebSocket 实时广播接口规范",
        ["接口路径", "协议方法", "核心参数与功能语义"],
        [
            ["/api/state", "GET", "获取当前完整内核快照（10 大顶层字段），供前端初始化与 ESP32 0.6s 自动灯效同步"],
            ["/api/control/step", "POST", "单步推进内核 1 个时钟 Tick，执行完整 7 步流水线并广播新快照"],
            ["/api/control/start\n/api/control/pause", "POST", "启动或暂停内核异步自动时钟循环（支持快捷键 Space 与 ESP32 讲台遥控）"],
            ["/api/control/reset", "POST", "热切换工作负载、页面置换算法（FIFO/LRU/CLOCK）与调度策略（MLFQ/DYNAMIC_PRIORITY）"],
            ["/api/control/speed", "POST", "在线无极调节时钟周期（50ms ~ 3000ms），兼顾慢放讲解与快速跑完"],
            ["/api/process/spawn", "POST", "运行时动态注入新进程（支持网页弹窗与 ESP32-S3 BOOT 键实时创建 ESP32-IRQ-N）"],
            ["/api/compare", "GET", "在不干扰实时会话的前提下，离线同条件跑完 FIFO/LRU/CLOCK 并返回横向对比指标"],
            ["/api/irq", "POST", "支持手动或外部设备注入中断事件，触发 handle_irq() 唤醒阻塞进程"],
            ["/ws/monitor", "WebSocket", "全双工实时状态推送总线，每个 Tick 或外部 IRQ 到达后 10ms 内刷新所有在线监控端"],
        ],
        col_widths_cm=[3.7, 2.1, 8.8],
        col_aligns=["l", "c", "l"],
    )

    # ===================== 第 4 章 =====================
    r.h1("第 4 章  ESP32-S3-WROOM-1 物理硬件中断源与双向状态灯联动")
    r.h2("4.1 N16R8 硬件选型与零重型 IDE 极简 MicroPython 烧录")
    r.p("为让教室答辩现场拥有触手可及的真实硬件中断体验，本系统接入了一块 ESP32-S3-WROOM-1（N16R8：双核 Xtensa LX7 240MHz、16MB Flash、8MB PSRAM、板载 WS2812 RGB 灯与 GPIO0 物理 BOOT 按键）。项目摒弃了动辄数 GB 的 Arduino IDE 或 ESP-IDF 工具链，直接利用 Mac mini 现有 Python 虚拟环境安装 esptool 与 mpremote，25 秒内擦除并刷入官方 MicroPython v1.24.1 固件，再拷贝自研 100 行精简固件 esp32/main.py。刷写一次后即可永久固化在 Flash 中，拔下来带去教室插上任意电脑即插即用。")

    r.h2("4.2 USB 串口双向 JSON 协议、三种 BOOT 按键模式与 RGB 状态映射")
    r.p("固件在 115200 波特率 USB-CDC 串口上采用非阻塞轮询（uselect.poll），兼顾 280ms 物理按键消抖、每 2 秒片内 MCU 温度与堆内存遥测上报，以及实时 RGB 控灯指令解析；同时为兼容不同版本开发板，固件同时驱动 GPIO48（DevKitC-1 v1.0）与 GPIO38（v1.1 / YD-ESP32-S3）两个 NeoPixel 引脚。")
    r.three_line_table(
        "表 4-1  ESP32-S3 与 OS-Sim / MuyokOS 双向串口 JSON 通信协议",
        ["通信方向", "JSON 协议报文", "系统响应与硬件表现"],
        [
            ["ESP32 → 内核\n（硬件中断）", "{\"event\":\"irq\",\n\"source\":\"ESP32-S3 BOOT\"}", "按 BOOT 键按所选模式触发：动态注入进程 ESP32-IRQ-N、单步推进 1 Tick 或一键启停内核"],
            ["ESP32 → 桌面\n（周期遥测）", "{\"event\":\"telemetry\",\n\"temp_c\":32,\"free_kb\":182.0}", "每 2 秒自动读取 esp32.mcu_temperature() 与 gc.mem_free()，刷新桌面硬件状态卡片"],
            ["内核 → ESP32\n（自动状态灯）", "{\"cmd\":\"mode\",\n\"state\":\"running|io|fault|idle\"}", "后台每 0.6s 同步 OS-Sim 状态：缺页中断闪红、I/O 阻塞亮黄、CPU 运行亮蓝、系统空闲亮绿"],
            ["桌面 → ESP32\n（手动控灯）", "{\"cmd\":\"rgb\",\n\"r\":0,\"g\":120,\"b\":255}", "网页端调色盘或闪烁寻机按钮实时控制板载 WS2812 RGB 灯并回传 ack 确认"],
        ],
        col_widths_cm=[2.6, 4.7, 7.3],
        col_aligns=["c", "l", "l"],
    )

    r.h2("4.3 教室 Windows 串口桥接与实机双向联动实景截图")
    r.p("针对教室 Windows 笔记本，我们编写了仅依赖 pyserial 的单文件桥接脚本 esp32/win_bridge.py，自动扫描识别 ESP32-S3 串口并通过 ProxyHandler({}) 强制绕过系统代理直连工作室母路由器转发地址 http://10.44.95.85:8088。实机联调中，按一下板载 BOOT 键后，OS-Sim 立即注入 PID #6（ESP32-IRQ-1）、推进至 Tick #40 并同步将板载 RGB 灯点亮为运行蓝，完整跑通软硬件双向闭环。")
    r.figure(
        SS_DIR / "ss_esp32.png",
        "图 4-1  MuyokOS「ESP32-S3 外设」实时硬件控制台实景截图",
        "顶部四张 KPI 卡片实时显示设备绿色在线状态、片内温度（30°C）、空闲堆内存（171.2 KB）与累计物理按键中断次数；联动横幅实时同步 OS-Sim 当前 Tick、运行 PID、阻塞数与自动灯效映射；右侧滚动记录每一次硬件中断与指令确认日志。",
    )
    r.figure(
        SS_DIR / "ossim_8_esp32_spawn_pid6.png",
        "图 4-2  按下 ESP32-S3 物理 BOOT 键后 OS-Sim 实时注入 PID #6 (ESP32-IRQ-1) 实景截图",
        "从图中可见，OS-Sim 进程表在原有 5 个标准进程之外，实时新增了名为 ESP32-IRQ-1 的 PID #6 高优先级进程（含 READ/WRITE/OUTPUT 指令），并立刻被调度器选中进入执行流水线，证明物理按键已深度介入内核生命周期。",
    )

    # ===================== 第 5 章 =====================
    r.h1("第 5 章  MuyokOS 个人桌面架构与全套原生实用系统应用详解")
    r.h2("5.1 窗口管理器、原生石墨灰/macOS 视觉体系与热插拔插件机制")
    r.p("为让 OS-Sim 融入一套真正可日常使用的个人操作系统，本人独立构建了 MuyokOS WebOS（webos/）。前端零框架原生编写了完整的桌面窗口管理器：支持多窗口同时开启、标题栏拖拽、点击置顶（动态递增 z-index）、最小化到 Dock、双击标题栏最大化、右下角自由拖拽缩放、全局快捷键 Spotlight 搜索（/ 或 Cmd+K）以及自定义高清壁纸持久化上传。")
    r.p("在视觉美学上，经过多轮迭代去除了泛滥的蓝紫霓虹渐变模板风格：窗口内部统一为克制的原生中性石墨灰（主画布 #16171a、标题栏与表面 #1e2025），桌面与 Dock 图标全部手绘为借鉴 macOS 风格的彩色圆角矩形矢量 SVG，兼顾高辨识度与专业系统质感。后端 webos/app.py 实现了微内核式热插拔插件机制：自动扫描 webos/plugins/*/manifest.json 暴露前端入口，并通过 importlib 将可选的 plugin.py 注册到 sys.modules 与 FastAPI 路由树，实现免改主代码自由扩展新应用。")
    r.figure(
        SS_DIR / "ss_muyokos.png",
        "图 5-1  MuyokOS 个人桌面全景截图（彩色矢量图标、OS 实验室文件夹、128G 环形组件与 Dock）",
        "顶部原生菜单栏集成 MuyokOS 标识、Spotlight 搜索、壁纸切换、玩客云与 TR1200 在线指示灯以及一键改密与锁屏按钮；桌面精简呈现核心系统应用、Muyok AI 与「OS 实验室」磨砂聚合文件夹；右侧悬浮玻璃小组件实时绘制玩客云 128G 磁盘占用环形进度条。",
    )
    r.figure(
        SS_DIR / "ss_folder_modal.png",
        "图 5-2  MuyokOS 桌面「OS 实验室」macOS 风格磨砂文件夹聚合弹窗实景截图",
        "在插件 manifest.json 中扩展 folder 与 folder_name 字段后，全部 7 款操作系统专题实验应用自动收拢进「OS 实验室」磨砂文件夹（3×3 缩略预览），点击后弹出居中毛玻璃网格，既保持桌面极简清爽，又支持一键启动任意实验窗口。",
    )

    r.h2("5.2 玩客云 Docker 应用市场、容器全生命周期管理与插件脚手架")
    r.p("将早期静态的插件开发指南全面进化为直连玩客云 WS1608 真实 Docker 引擎的应用市场（webos/plugins/docker_store/）。借助配置好的 Mac mini 至玩客云免密 SSH 通道，后端实时调用 docker ps -a 同步玩客云上与 CasaOS 共享的真实容器（已自动接管运行中的 openlist :5244 与 gopeed :9999），精选 7 款适配 ARMv7 与 128G 硬盘的轻量自托管应用（Memos 轻笔记、Navidrome 私人音乐库、OpenSpeedTest 测速、Uptime Kuma 监控、Nginx 静态站等）。支持一键挂载 /mnt/data 目录后台拉取部署、自定义任意 Docker 镜像部署、容器启动/停止/重启/实时查看 60 行日志与删除；同时在第三标签页完整保留了 MuyokOS 插件开发规范与一键生成插件脚手架功能。")
    r.figure(
        SS_DIR / "ss_docker.png",
        "图 5-3  MuyokOS「应用市场」直连玩客云真实 Docker 引擎运行实景截图",
        "右上角实时显示玩客云 Docker (192.168.1.158) 在线状态，卡片区已自动识别出玩客云上正在运行的 OpenList (:5244) 与 Gopeed (:9999) 并提供打开 Web 直达入口，其余应用支持一键部署，底部提供自定义镜像部署栏。",
    )

    r.h2("5.3 基于真实 PTY 与本地化 xterm.js 的三机一键免密运维终端")
    r.p("在 webos/plugins/web_terminal/ 中，利用 Python 标准库 pty.openpty() 创建真实伪终端，通过 asyncio loop.add_reader 非阻塞转发字节流至 WebSocket，并结合 fcntl.ioctl(TIOCSWINSZ) 实现浏览器窗口拖拽缩放时动态同步终端行列数。前端将 xterm.js 与 xterm-addon-fit 本地打包至 vendor/ 目录，实现局域网完全离线零延迟加载，完整支持 256 色 ANSI、Tab 补全、Ctrl+C、vim 与 top 交互。顶部提供三台真机一键免密切换：Mac mini 本机 zsh、玩客云 Armbian root（ed25519 免密）与 TR1200 OpenWrt root（专用 2048 位 RSA 免密）。")
    r.figure(
        SS_DIR / "ss_terminal.png",
        "图 5-4  MuyokOS「运维终端」真实 PTY 与本地化 xterm.js 三机一键免密终端截图",
        "顶部三段式主机切换器可在 Mac mini、玩客云与 TR1200 间秒级切换真实交互 Shell，中间提供 ls -la、df -h、docker ps、git status 与 pytest 一键输入芯片，右上角显示实时 WebSocket 连接状态与清屏、重连控制。",
    )

    r.h2("5.4 128G 无线云盘、手机扫码快传、跨设备剪贴板、服务导航与专注待办")
    r.p("围绕个人日常学习与宿舍多设备协同刚需，MuyokOS 还内置了一整套高实用度系统应用与插件：")
    r.bullets([
        "128G 无线文件云盘与双网段路由工具（内置应用）：文件云盘支持拖拽上传到玩客云 128G 盘，并支持图片、MP4 视频与 FLAC/MP3 音频直接在窗口内流式在线预览；路由工具一方面通过免密 RSA 密钥直连 TR1200 子路由读取 /tmp/dhcp.leases 与 /proc/net/arp 识别 192.168.50.x 子网终端，另一方面结合本机极速 arp -an 扫描工作室主网 192.168.1.x 设备，支持按所属网段徽章置顶展示、一键发送 102 字节 UDP Wake-on-LAN 魔术包或闪烁 TR1200 物理 LED。",
        "手机扫码快传（qr_airdrop）：自动识别本机局域网 IP 生成专属二维码，手机微信或浏览器一扫即进极简移动端上传页，免装 App 直接把照片与资料无线传至玩客云 128G 硬盘。",
        "跨设备剪贴板（clipboard_sync）：在 Mac mini、教室 Windows 与手机之间实时共享文字、命令与网页链接，历史记录自动落盘持久化。",
        "Homelab 服务导航（quick_bookmarks）：聚合玩客云 CasaOS、OpenList、Gopeed、TR1200 后台与 OS-Sim 入口，内置一键 HTTP 连通性与毫秒级延迟探测。",
        "专注与待办（pomodoro_focus）：集成 25 分钟番茄工作法倒计时与跨设备持久化待办清单，兼顾日常学习效率。",
    ])
    r.figure(SS_DIR / "ss_airdrop.png", "图 5-5  手机快传局域网二维码直连玩客云 128G 硬盘上传界面截图")
    r.figure(SS_DIR / "ss_clipboard.png", "图 5-6  跨设备剪贴板多终端即时文字与代码片段同步界面截图")
    r.figure(SS_DIR / "ss_bookmarks.png", "图 5-7  服务导航多硬件服务入口与实时连通延迟探测界面截图")
    r.figure(SS_DIR / "ss_pomodoro.png", "图 5-8  专注与待办番茄钟计时器与持久化学习清单界面截图")

    r.h2("5.5 系统级 AI Agent 助手（Muyok AI）与 AGENT.md 知识库热加载")
    r.p("为探索现代人工智能与操作系统深度融合的前沿范式，项目在 webos/plugins/ai_agent/ 中自主构建了系统级智能体应用「Muyok AI」。后端创新性地实现了「外部 AgentAPI 大模型 + 本地免 Key 真机 Tool Calling」双模式架构：一方面支持接入任意 OpenAI 兼容接口（如 DeepSeek、通义千问、Ollama 或 Agnes-3.0-Flash）并实时热读取项目根目录的 AGENT.md 知识库注入 System Prompt；另一方面内置四大真实底层工具——集群状态巡检（inspect_cluster）、OS-Sim 内核注入与推进（ossim_spawn_and_step）、同负载算法跑分（ossim_compare）、ESP32-S3 物理 RGB 控灯与 TR1200 路由器 LED 触发——实现用自然语言直接操控真实硬件与操作系统内核，并在断网或未配置 API Key 时自动降级到本地确定性执行模式，确保课堂答辩零风险。")
    r.p("前端采用原生中性石墨灰与悬浮输入舱设计，顶部实时显示当前接入引擎与呼吸状态灯，支持一键展开「AGENT.md 知识库」在线编辑器实时修改人设与答辩设定（无需重启服务），每条回复上方以可折叠轨迹卡片透明呈现 Tool Call 函数名、参数及底层返回的真实 JSON 载荷。")
    r.figure(
        SS_DIR / "ss_ai_agent.png",
        "图 5-9  Muyok AI 通过真实 Tool Calling 实时巡检四机异构集群与内核状态实景截图",
        "对话上方可折叠的 Tool Call 卡片清晰展示了 inspect_cluster() 真实采集的玩客云 128G 磁盘余量、芯片温度、TR1200 在线状态、ESP32 遥测与 OS-Sim 内核 Tick，并结合 AGENT.md 知识库生成简洁专业的中文巡检摘要。",
    )

    r.h2("5.6 面向校园网暴露面的全栈安全认证与无框锁屏保护")
    r.p("由于 MuyokOS 通过工作室母路由 DNAT 暴露于校园网（10.44.95.85:8088）且内置直连三台主机 root Shell 的运维终端与 Docker 管理接口，未鉴权暴露存在极高安全风险。为此，项目在 webos/auth.py 与 webos/app.py 中落地了纵深防御认证体系：用户密码采用 120,000 轮 PBKDF2-HMAC-SHA256 加盐哈希持久化于受限权限的 webos/data/auth.json（已加入 .gitignore）；登录签发 24 小时有效的 HMAC-SHA256 签名 HttpOnly/SameSite=Lax 会话 Cookie，并内置单 IP 连续 5 次错密自动锁定 60 秒的防暴力破解机制。")
    r.p("在访问控制层面，全局 HTTP 中间件对所有未登录页面请求执行 302 重定向至 /login、对所有未登录 /api/* 接口返回 401 Unauthorized；更为关键的是，webos/plugins/web_terminal/plugin.py 在 WebSocket 握手阶段独立校验会话 Cookie，未授权连接直接以 4401 拒绝，彻底杜绝校园网未授权远程 Shell 隐患。同时，通过进程内随机令牌 X-Muyok-Internal 与放行 ESP32 串口桥接通道，确保内部 AI Tool Calling 与硬件联动零中断。前端登录页（webos/static/login.html）采用无框 macOS Sonoma 锁屏风格，复用自定义壁纸做柔和景深模糊，桌面顶栏提供一键锁屏与在线修改密码（自动轮换签名密钥作废旧会话）。")
    r.figure(
        SS_DIR / "ss_login.png",
        "图 5-10  MuyokOS 无框 macOS 风格锁屏登录认证界面实景截图",
        "未登录访问系统时自动跳转至无框锁屏页，展示实时时钟、自定义个人头像与半透明密码解锁框；验证通过后签发 HttpOnly 会话 Cookie 进入桌面，点击桌面右上角锁屏按钮可随时安全退出。",
    )

    # ===================== 第 6 章 =====================
    r.h1("第 6 章  「OS 实验室」全套操作系统与 408 考研可视化实验套件详解")
    r.p("结合本学期大学操作系统全部 8 个课程实验与 408 考研高频大题考点，本人在 MuyokOS 桌面「OS 实验室」文件夹中以热插拔插件形式完整开发了 7 套交互式可视化实验平台（涵盖进程七状态挂起、PV 同步与无锁竞态、实时调度与优先级继承 PIP、银行家死锁避免、磁盘移臂与 UNIX 混合索引、二级页表与 TLB/EAT 扫描、动态分区 FF/NF/BF/WF 碎片以及页面置换与 FIFO Belady 异常复现），将课本上抽象的核心机制全部转化为可动手推演的互动实验室。")

    r.h2("6.1 PV 同步大题六合一实验室（含颠倒 P 死锁复现与 408 真题判卷）")
    r.p("webos/plugins/os_pv_sync/ 完整涵盖 408 考研 PV 大题全部高频题型：生产者-消费者 6 格循环缓冲区（内置一键复现颠倒 P(mutex) 与 P(empty) 导致死锁的反例按钮）；容量为 1 的苹果橘子水果盘（验证为何单容量天然互斥、无需额外 mutex）；读者-写者问题（一键切换读者优先复现写者饥饿与加公平锁 w=1 阻断新读者插队）；交互式前驱图（DAG）点击解锁实验；哲学家进餐圆桌 SVG 动画（对比朴素 5 人死锁与奇偶破环）；以及 2011、2014、2019、2020 四道 408 历年真题在线填空自动判卷与评分细则解析。")
    r.figure(
        SS_DIR / "ss_pv.png",
        "图 6-1  408「PV 同步大题」六合一可视化实验室实景截图",
        "顶部 6 个标签页无缝切换五大经典模型与真题自测；左侧实时更新 mutex、empty、full 数值、循环缓冲槽位与执行日志，右侧同步高亮当前命中的标准 PV 伪代码行。",
    )

    r.h2("6.2 银行家算法 4 步检验与资源分配图实验室")
    r.p("webos/plugins/os_banker/ 内置 408 经典安全态、不安全态与紧平衡态三套预设，支持直接在线编辑 Max、Allocation 与 Available 单元格并即时重算 Need；支持单步安全性检查（Step）逐轮高亮选中进程、Work 向量吸收与安全序列生成；支持 4 步动态请求试探（Request ≤ Need、Request ≤ Available、试探分配与安全性检验，不安全自动撤销回滚），右侧同步绘制资源分配与尚需状态图。")
    r.figure(
        SS_DIR / "ss_banker.png",
        "图 6-2  408「银行家算法」矩阵编辑、单步安全序列推演与资源分配图实景截图",
        "左侧矩阵支持直接编辑数值与发起任意进程动态请求试探；右侧上方追踪安全序列与每步判定日志，下方实时绘制已分配与尚需资源状态图。",
    )

    r.h2("6.3 六大磁盘移臂调度动画与 UNIX 混合索引 Inode 访盘计算器")
    r.p("webos/plugins/os_disk_fs/ 聚焦文件系统与磁盘 I/O 两大必考计算题：磁盘移臂调度支持 FCFS、SSTF、SCAN（电梯）、C-SCAN、LOOK、C-LOOK 六大算法，自由设置初始磁头、扫描方向与柱面序列（内置 408 真题序列），以动画逐段绘制 0~199 柱面移臂折线图并横向柱状图对比六算法总寻道与平均寻道长度；UNIX 混合索引 Inode 计算器支持配置块大小（1/2/4KB）、地址项大小（4/8B）与直接地址项数，输入任意逻辑块号即高亮命中层级并精确计算各级索引下标与访盘次数。")
    r.figure(
        SS_DIR / "ss_disk.png",
        "图 6-3  408「磁盘与索引」六大磁盘移臂调度轨迹动画与横向对比实景截图",
        "左侧 SVG 清晰绘制磁头在 0~199 柱面上的移动轨迹与折返点，右侧实时汇总总寻道长度、平均寻道长度及六大算法柱状对比，点击任意算法柱即可一键切换对比。",
    )

    r.h2("6.4 32 位虚拟地址二级页表二进制拆位与动态分区碎片实验室")
    r.p("webos/plugins/os_mem_408/ 聚焦内存管理高频计算题：32 位虚拟地址位拆分器支持输入任意十六进制虚拟地址（如 0x00401234 或内置 2020 408 真题地址）、自定义页面大小与 PTE 大小，以字段条直观拆出页目录号 PDX、二级页表号 PTX 与页内偏移 Offset，并逐步列出三次访存的物理地址推导公式；512KB 动态分区模拟器对比首次适应（FF）、最佳适应（BF）与最坏适应（WF）的外部碎片差异，支持点击内存条块释放并自动合并相邻空闲分区。")
    r.figure(
        SS_DIR / "ss_mem408.png",
        "图 6-4  408「内存与页表」32 位二级页表二进制位拆分与三次访存推导实景截图",
        "三段二进制字段条清晰标出 PDX（10 位）、PTX（10 位）与 Offset（12 位）的二进制、十进制与十六进制值，下方三张卡片逐步展示查页目录、查二级页表与拼接最终物理地址的精确公式；同时扩展了 NF（循环首次适应）与 TLB=0/2/4/8/16 容量扫描及 EAT 双轴曲线。",
    )

    r.h2("6.5 进程七状态挂起、实时调度 PIP 与页面置换 Belady 异常专题实验")
    r.p("为实现对课程实验 1、4、8 的 100% 图形化覆盖，在「OS 实验室」中进一步补齐了三款高交互专题插件：os_proc_states 通过 512MB 物理内存水位条与七状态 SVG 流转图实时演示挂起换出与激活换入；os_rt_sched 支持 MLFQ/EDF/LLF 甘特图对比以及无保护（高优任务 H 阻塞 8 ticks）与开启优先级继承 PIP（金色高亮 L 临时继承 H 优先级，H 阻塞缩短至 3 ticks）的逐 Tick 动画；os_page_replace 支持 OPT/FIFO/LRU/Clock 四算法同屏对比与 3~6 帧缺页率折线图，内置一键复现 FIFO Belady 异常（3 帧缺页 9 次增至 4 帧 10 次，而 LRU 由 10 次降至 8 次）。")
    r.figure(SS_DIR / "lab_exp1.png", "图 6-5  「进程七状态」512MB 物理内存水位与挂起/激活 SVG 流转图实景截图")
    r.figure(SS_DIR / "lab_exp4.png", "图 6-6  「实时调度与 PIP」优先级倒置（8 ticks）与优先级继承（3 ticks）逐 Tick 对比截图")
    r.figure(SS_DIR / "lab_exp8.png", "图 6-7  「页面置换与 Belady」OPT/FIFO/LRU/Clock 四算法与 Belady 异常一键复现实景截图")

    # ===================== 第 7 章 =====================
    r.h1("第 7 章  多算法性能基准实测与全链路自动化单元测试验证")
    r.h2("7.1 6 帧标准负载与 8 帧抖动负载多算法量化对比剖析")
    r.p("通过 OS-Sim 内核离线对比引擎（/api/compare），在完全相同的进程负载、到达顺序与 MLFQ 调度策略下，对 FIFO、LRU 与改进型 Clock 三种页面置换算法进行了双基准实测，实测数据见表 7-1 与表 7-2。")
    rows_d = [[x["algorithm"], str(x["total_ticks"]), f"{x['tlb_hit_rate']:.2f}%", str(x["page_faults"]),
               f"{x['page_fault_rate']:.2f}%", str(x["page_replacements"]), str(x["dirty_writebacks"])] for x in cmp_data["default"]]
    r.three_line_table(
        "表 7-1  标准 6 帧负载 (default_workload) 多页面置换算法性能实测对比",
        ["置换算法", "总 Tick", "TLB 命中率", "缺页次数", "缺页率", "置换次数", "脏页写回"],
        rows_d,
        col_widths_cm=[2.2, 1.8, 2.3, 2.0, 2.1, 2.1, 2.1],
        col_aligns=["c", "c", "c", "c", "c", "c", "c"],
    )
    rows_t = [[x["algorithm"], str(x["total_ticks"]), f"{x['tlb_hit_rate']:.2f}%", str(x["page_faults"]),
               f"{x['page_fault_rate']:.2f}%", str(x["page_replacements"]), str(x["dirty_writebacks"])] for x in cmp_data["thrashing"]]
    r.three_line_table(
        "表 7-2  抖动 8 帧基准负载 (thrashing_workload) 多页面置换算法性能实测对比",
        ["置换算法", "总 Tick", "TLB 命中率", "缺页次数", "缺页率", "置换次数", "脏页写回"],
        rows_t,
        col_widths_cm=[2.2, 1.8, 2.3, 2.0, 2.1, 2.1, 2.1],
        col_aligns=["c", "c", "c", "c", "c", "c", "c"],
    )
    r.figure(
        CHART_DIR / "capstone_ossim.png",
        "图 7-1  OS-Sim 多页面置换算法在 Thrashing 8 帧基准负载下的性能与 TLB 命中率对比",
        "左图以整数刻度展示三种算法在缺页次数、置换次数与脏页写回磁盘上的直接差距，右图对比同负载下的 TLB 命中率。改进型 Clock 凭借对修改位 D 的保护，在降低缺页的同时将远程玩客云 Swap 写回次数降低了 33.3%（由 3 次降至 2 次）。",
    )

    r.h2("7.2 甘特图与算法对比面板实景及自动化测试验证")
    r.figure(
        SS_DIR / "ossim_3_compare_gantt.png",
        "图 7-2  OS-Sim「甘特图与算法对比」实景截图（CPU 甘特图与 FIFO/LRU/Clock 对比表）",
        "上方甘特图按时间轴色块直观展示每个 Tick 被调度运行的进程 PID，清晰反映时间片轮转与 I/O 阻塞切换；下方一键对比表支持实时生成并导出 CSV 或 Markdown 实验报告。",
    )
    r.three_line_table(
        "表 7-3  OS-Sim 与 MuyokOS 自动化单元测试验证矩阵 (pytest)",
        ["自动化测试用例", "覆盖子系统", "核心断言内容", "结果"],
        [
            ["test_kernel_core_and_paging[FIFO]", "MLFQ + FIFO", "≥5 进程、四类指令、≥10 VPN、≥5 缺页、≥3 置换、脏页落盘", "通过"],
            ["test_kernel_core_and_paging[LRU]", "MLFQ + LRU", "同上核心指标与 LRU 最久未用淘汰顺序正确性", "通过"],
            ["test_kernel_core_and_paging[CLOCK]", "MLFQ + Clock", "同上核心指标与访问位、修改位四轮扫描正确性", "通过"],
            ["test_dynamic_priority_scheduler", "动态优先级", "抢占触发、老化递增防饥饿与全体进程正常终止", "通过"],
            ["test_real_tcp_io_interrupt_roundtrip", "TCP 异步中断", "真实本地 TCP 模拟路由器收 IO_REQ 并回传 IRQ_DONE 唤醒", "通过"],
            ["test_fastapi_endpoints_and_websocket", "REST & WS", "验证 /api/state、/api/control/*、/api/compare 与 /ws/monitor", "通过"],
            ["test_remote_swap_block_server_roundtrip", "远程 Swap 盘", "验证 swap_daemon TCP 协议读写一致性与数据持久化", "通过"],
            ["test_webos_desktop_plugins_drive_and_wol", "MuyokOS 全栈", "验证桌面渲染、热插拔插件发现、云盘上传与 WOL 魔术包", "通过"],
        ],
        col_widths_cm=[4.7, 2.3, 6.2, 1.4],
        col_aligns=["l", "c", "l", "c"],
    )
    r.figure(
        SS_DIR / "term_pytest.png",
        "图 7-3  OS-Sim 与 MuyokOS 自动化单元测试套件 (pytest -v) 全部通过真实终端截图",
        "全部 8 项端到端自动化测试在 0.40s 内全部通过，为持续迭代提供了可靠的工程回归保障。",
    )

    # ===================== 第 8 章 =====================
    r.h1("第 8 章  工程开发中的八大真实难题排查实录与实践总结")
    r.h2("8.1 跨设备联调中的八大真实排障案例")
    r.p("相比纯软件作业，横跨四台异构硬件的真实系统集成充满了教材不会提及的底层挑战。表 8-1 记录了开发过程中最具代表性的八次真实故障排查与根治方案。")
    r.three_line_table(
        "表 8-1  跨设备异构硬件联调中的八大典型故障排查与解决实录",
        ["序号", "真实故障现象", "根因分析", "最终工程根治方案"],
        [
            ["1", "TR1200 安装 python3-light 失败", "16MB NOR 闪存 /overlay 仅剩 6.5MB，小于需求 9.4MB", "放弃 Python，改用 100KB socat + 纯 Ash 编写 router_io_daemon.sh 实现完整 TCP 中断闭环"],
            ["2", "OpenWrt socat EXEC 传参丢失", "BusyBox 精简版 socat 的 EXEC 模式不解析多参数", "切换为 SYSTEM:${SELF_PATH} --handle 机制稳定解析 IO_REQ 并回发 IRQ_DONE"],
            ["3", "运维终端免密连 TR1200 报拒绝", "经 ssh -v 与 logread 查明小闪存 Dropbear 仅编入 RSA、不支持 ed25519", "生成专用 2048 位 RSA 密钥写入 /etc/dropbear/authorized_keys 并绑定 ~/.ssh/config"],
            ["4", "MuyokOS 动态插件 POST 报 500", "importlib 动态加载 plugin.py 未注册 sys.modules，Pydantic v2 解析注解失败", "在 webos/app.py 执行模块前写入 sys.modules[mod_name] = mod，彻底根治全部插件"],
            ["5", "ESP32 串口桥接访问 8088 报 502", "urllib.request 自动继承系统代理环境变量 http_proxy 劫持内网流量", "构建 ProxyHandler({}) 直连 opener，免疫 Mac 与 Windows 系统代理干扰"],
            ["6", "玩客云 CasaOS 拉取镜像超时", "直连 Docker Hub 受限且 8GB 板载 eMMC 容量告急", "配置 /etc/docker/daemon.json 国内镜像源并将 data-root 迁至 128G 硬盘 /mnt/data/docker"],
            ["7", "玩客云重启守护进程误杀自身 SSH", "pkill -f 匹配到了当前执行的 SSH 命令行本身", "规范编写 systemd 单元 /etc/systemd/system/os-sim-swap.service 实现托管与开机自启"],
            ["8", "ESP32-S3 板载 RGB 引脚差异", "DevKitC-1 v1.0 用 GPIO48，而 v1.1 / YD 版用 GPIO38", "固件中同时初始化并驱动 GPIO48 与 GPIO38 两个 NeoPixel 实例，全板本即插即亮"],
        ],
        col_widths_cm=[1.0, 3.3, 4.5, 5.8],
        col_aligns=["c", "l", "l", "l"],
    )

    r.h2("8.2 自研项目核心模块索引清单")
    r.three_line_table(
        "表 8-2  OS-Sim 与 MuyokOS 自研核心代码模块索引清单",
        ["仓库目录 / 文件", "核心职责与工程角色"],
        [
            ["kernel/models.py\nkernel/scheduler.py\nkernel/memory.py", "OS-Sim 核心 PCB 状态机、MLFQ 与动态优先级调度器、页表、4 项 LRU TLB 与 FIFO/LRU/Clock 置换"],
            ["kernel/disk.py\nkernel/interrupt.py\nkernel/engine.py\nkernel/main.py", "玩客云远程 Swap 块设备驱动、异步 TCP 中断控制器、主时钟引擎与 FastAPI/WebSocket 服务"],
            ["monitor_ui/index.html\nmonitor_ui/tui_app.py", "OS-Sim 五标签页 Web 实时监控台（支持 URL 深链）与字符终端 TUI 监控器"],
            ["io_device/swap_daemon.py\nio_device/router_io_daemon.sh", "玩客云 128G 远程 Swap 与 NAS 守护进程（systemd）及 TR1200 OpenWrt 轻量路由 I/O 守护脚本"],
            ["esp32/main.py\nesp32/win_bridge.py", "ESP32-S3 MicroPython 物理按键中断与 RGB 固件及教室 Windows 跨校园网无代理串口桥接脚本"],
            ["webos/app.py\nwebos/static/index.html", "MuyokOS 桌面后端（热插拔插件发现、云盘流媒体、WOL、壁纸）与原生桌面前端"],
            ["webos/plugins/*\n（10 款热插拔插件）", "Docker 应用市场、真实 PTY 终端、ESP32 控制台、408 四大可视化实验套件及日常效率工具"],
            ["tests/test_os_sim.py\ntests/test_webos.py", "8 项端到端自动化单元测试套件（pytest 全部通过）"],
        ],
        col_widths_cm=[4.8, 9.8],
        col_aligns=["l", "l"],
    )

    r.h2("8.3 实践总结与未来展望")
    r.p("本次操作系统课程实践是我大学期间最具深度与成就感的系统工程经历。从最初在纸面上推导 MLFQ 队列、TLB 命中率与改进型 Clock 四轮扫描，到亲手写出支持四台异构真机协同的 OS-Sim 内核、把脏页真实落盘到玩客云 128G 硬盘、让 OpenWrt 路由器真正闪烁 LED 触发异步中断、再把 ESP32-S3 带进教室作为物理中断控制器，并围绕内核打造出美观实用的 MuyokOS 个人桌面与 408 实验套件，整个过程让我深刻领悟到操作系统向下驾驭硬件、向上赋能生态的工程之美。")
    r.p("未来我计划在现有架构上持续演进：内核侧引入多核 SMP 负载均衡调度、基于等待图的实时死锁检测以及多级目录树虚拟文件系统（VFS）；桌面侧补充多用户登录鉴权与在线代码编辑器，让 OS-Sim 与 MuyokOS 成为长期陪伴学习与科研的个人数字底座。")

    return r.save("0_操作系统课程实践_模拟设计一个简单的操作系统.docx")


if __name__ == "__main__":
    out = build_refactored_capstone()
    print(f"REFACTORED_OK: {out.name} | {out.stat().st_size // 1024} KB")
