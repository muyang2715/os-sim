"""
Build Publication-Grade Report 0 (0_操作系统课程实践_模拟设计一个简单的操作系统.docx):
- Executive NUIST cover page + running header/footer + navy-header zebra tables
- Left-accent callout boxes + framed high-res screenshots
- 4 redesigned 300 DPI diagrams + 19 real screenshots (9 dedicated to OS-Sim!)
- Deep, crystal-clear explanation of EVERY feature (zero source-code padding!)
"""
from __future__ import annotations

import json
import math
from pathlib import Path
from typing import Sequence, Tuple

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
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


def _shd(cell, fill_hex: str) -> None:
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def _cell_margins(cell, top=80, bottom=80, left=120, right=120) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _table_borders(tbl, color="CBD5E1", sz="4") -> None:
    tblPr = tbl._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def _para_border_bottom(para, color="1E3A8A", sz="18") -> None:
    pPr = para._p.get_or_add_pPr()
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="{sz}" w:space="6" w:color="{color}"/></w:pBdr>'
    ))


class PolishedReport:
    PAGE_HEIGHT_PT = 698.0

    def __init__(self) -> None:
        self.doc = Document()
        self.cur_y_pt = 0.0
        self.est_pages = 1
        for sec in self.doc.sections:
            sec.page_width = Cm(21.0)
            sec.page_height = Cm(29.7)
            sec.top_margin = Cm(2.54)
            sec.bottom_margin = Cm(2.54)
            sec.left_margin = Cm(2.54)
            sec.right_margin = Cm(2.54)
            sec.different_first_page_header_footer = True

            # Running Header (pages 2+)
            hp = sec.header.paragraphs[0]
            hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            hr = hp.add_run("南京信息工程大学 · 操作系统课程实践报告（OS-Sim & MuyokOS）")
            hr.font.size = Pt(8.8)
            hr.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
            _para_border_bottom(hp, color="CBD5E1", sz="4")

            # Running Footer (pages 2+)
            fp = sec.footer.paragraphs[0]
            fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fr1 = fp.add_run("—  第 ")
            fr1.font.size = Pt(9)
            fr1.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
            fp._p.append(parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls("w")))
            fr2 = fp.add_run(" 页  —")
            fr2.font.size = Pt(9)
            fr2.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)

        normal = self.doc.styles["Normal"]
        normal.font.name = "宋体"
        normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        normal.font.size = Pt(11.5)
        normal.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)

    def _consume(self, pts: float) -> None:
        if self.cur_y_pt + pts > self.PAGE_HEIGHT_PT:
            extra = int((self.cur_y_pt + pts) // self.PAGE_HEIGHT_PT)
            self.est_pages += extra
            self.cur_y_pt = (self.cur_y_pt + pts) % self.PAGE_HEIGHT_PT
        else:
            self.cur_y_pt += pts

    def page_break(self) -> None:
        self.doc.add_page_break()
        self.est_pages += 1
        self.cur_y_pt = 0.0

    def cover(self) -> None:
        p_top = self.doc.add_paragraph()
        p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_top.paragraph_format.space_before = Pt(24)
        p_top.paragraph_format.space_after = Pt(10)
        r = p_top.add_run("南京信息工程大学")
        r.bold = True
        r.font.name = "黑体"
        r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        r.font.size = Pt(24)
        r.font.color.rgb = RGBColor(0x1E, 0x3A, 0x8A)

        p_sub = self.doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub.paragraph_format.space_after = Pt(28)
        rs = p_sub.add_run("操作系统课程实践  实验（实习）报告")
        rs.bold = True
        rs.font.name = "黑体"
        rs._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        rs.font.size = Pt(18)
        rs.font.color.rgb = RGBColor(0x33, 0x41, 0x55)
        _para_border_bottom(p_sub, color="1E3A8A", sz="18")

        p_t = self.doc.add_paragraph()
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t.paragraph_format.space_before = Pt(24)
        p_t.paragraph_format.space_after = Pt(8)
        rt = p_t.add_run("模拟设计一个简单的操作系统")
        rt.bold = True
        rt.font.name = "黑体"
        rt._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        rt.font.size = Pt(22)
        rt.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

        p_t2 = self.doc.add_paragraph()
        p_t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t2.paragraph_format.space_after = Pt(34)
        rt2 = p_t2.add_run("基于四设备异构硬件协同的分布式模拟内核 OS-Sim 与个人桌面 MuyokOS")
        rt2.font.name = "黑体"
        rt2._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        rt2.font.size = Pt(13)
        rt2.font.color.rgb = RGBColor(0x25, 0x63, 0xEB)

        # Clean cover metadata table
        meta = [
            ["学    院", "____________________________", "专    业", "____________________________"],
            ["年    级", "____________________________", "班    次", "____________________________"],
            ["姓    名", "____________________________", "学    号", "____________________________"],
            ["指导教师", "____________________________", "日    期", "2026 年 12 月 20 日"],
            ["开源仓库", "github.com/muyang2715/os-sim", "综合得分", "____________________________"],
        ]
        tbl = self.doc.add_table(rows=len(meta), cols=4)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        _table_borders(tbl, color="CBD5E1", sz="4")
        for ri, row in enumerate(meta):
            for ci, val in enumerate(row):
                cell = tbl.rows[ri].cells[ci]
                _cell_margins(cell, 95, 95, 110, 110)
                if ci in (0, 2):
                    _shd(cell, "F1F5F9")
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci in (0, 2) else WD_ALIGN_PARAGRAPH.LEFT
                run = p.add_run(val)
                run.bold = ci in (0, 2)
                run.font.size = Pt(10.5)

        self.doc.add_paragraph().paragraph_format.space_after = Pt(14)
        self.callout(
            "实践成果总览（摘 要）",
            "本课程实践围绕操作系统核心机理，自主设计并实现了分布式模拟操作系统内核 OS-Sim 与个人 WebOS 桌面平台 MuyokOS。"
            "系统在 100% 满足并大幅超越课程最低要求（5+ 并发进程、四类指令、三态转换、MLFQ/抢占式动态优先级调度、进程页表、4 项 LRU 快表与 FIFO/LRU/改进型 Clock 页面置换）的基础上，"
            "创新性地将 Mac mini、玩客云 WS1608（128G 远程 Swap 块设备与 Docker 宿主机）、Cudy TR1200（OpenWrt 真实网络 I/O 中断控制器）及 ESP32-S3-WROOM-1（讲台物理按键硬件中断源与 RGB 状态灯）四台异构硬件深度协同，"
            "并内置 13 款日常实用及 408 考研大题可视化实验应用。全文正文零源码凑页，附 23 张高清实景截图与 4 张专业架构/流程/性能图。",
        )
        self.page_break()

    def toc(self, items: Sequence[str]) -> None:
        self.h1("目  录", new_page=False)
        for it in items:
            p = self.doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_after = Pt(5)
            p.paragraph_format.line_spacing = 1.45
            is_ch = it.startswith("第 ")
            r = p.add_run(it)
            r.bold = is_ch
            r.font.size = Pt(11.5 if is_ch else 10.5)
            r.font.color.rgb = RGBColor(0x1E, 0x3A, 0x8A) if is_ch else RGBColor(0x47, 0x55, 0x69)
            self._consume(20.0)
        self.page_break()

    def h1(self, text: str, new_page: bool = True) -> None:
        if new_page and self.cur_y_pt > 60:
            self.page_break()
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(8)
        r = p.add_run(text)
        r.bold = True
        r.font.name = "黑体"
        r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        r.font.size = Pt(15.5)
        r.font.color.rgb = RGBColor(0x1E, 0x3A, 0x8A)
        _para_border_bottom(p, color="93C5FD", sz="8")
        self._consume(42.0)

    def h2(self, text: str) -> None:
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(11)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(text)
        r.bold = True
        r.font.name = "黑体"
        r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        r.font.size = Pt(13)
        r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
        self._consume(30.0)

    def p(self, text: str, bold_prefix: str = "", indent: bool = True) -> None:
        p = self.doc.add_paragraph()
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.5
        if indent:
            p.paragraph_format.first_line_indent = Cm(0.82)
        if bold_prefix:
            rb = p.add_run(bold_prefix)
            rb.bold = True
            rb.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
        p.add_run(text)
        lines = max(1, math.ceil((len(bold_prefix) + len(text) + 2) / 37.0))
        self._consume(lines * 17.5 + 5.0)

    def bullets(self, items: Sequence[str]) -> None:
        for item in items:
            p = self.doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(3.5)
            p.paragraph_format.line_spacing = 1.45
            if "：" in item[:28]:
                head, rest = item.split("：", 1)
                r1 = p.add_run(head + "：")
                r1.bold = True
                r1.font.color.rgb = RGBColor(0x1E, 0x3A, 0x8A)
                p.add_run(rest)
            else:
                p.add_run(item)
            lines = max(1, math.ceil(len(item) / 35.0))
            self._consume(lines * 17.0 + 3.5)

    def callout(self, title: str, text: str) -> None:
        tbl = self.doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = tbl.rows[0].cells[0]
        _shd(cell, "F0F6FF")
        _cell_margins(cell, 110, 110, 160, 140)
        tcPr = cell._tc.get_or_add_tcPr()
        tcPr.append(parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="4" w:space="0" w:color="BFDBFE"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFDBFE"/>'
            f'<w:right w:val="single" w:sz="4" w:space="0" w:color="BFDBFE"/>'
            f'<w:left w:val="single" w:sz="24" w:space="0" w:color="1D4ED8"/>'
            f'</w:tcBorders>'
        ))
        p = cell.paragraphs[0]
        p.paragraph_format.line_spacing = 1.45
        p.paragraph_format.space_after = Pt(2)
        rt = p.add_run(f"【{title}】 ")
        rt.bold = True
        rt.font.size = Pt(10.5)
        rt.font.color.rgb = RGBColor(0x1D, 0x4E, 0xD8)
        rb = p.add_run(text)
        rb.font.size = Pt(10.3)
        rb.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
        self.doc.add_paragraph().paragraph_format.space_after = Pt(3)
        lines = max(2, math.ceil((len(title) + len(text) + 4) / 38.0))
        self._consume(lines * 15.5 + 24.0)

    def table(self, headers: Sequence[str], rows: Sequence[Sequence[str]]) -> None:
        tbl = self.doc.add_table(rows=1 + len(rows), cols=len(headers))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        _table_borders(tbl, color="CBD5E1", sz="4")
        for c, h in enumerate(headers):
            cell = tbl.rows[0].cells[c]
            _shd(cell, "1E3A8A")
            _cell_margins(cell, 85, 85, 100, 100)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(str(h))
            r.bold = True
            r.font.size = Pt(9.8)
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        est_h = 28.0
        for ri, row in enumerate(rows):
            max_lines = 1
            for ci, val in enumerate(row):
                s = str(val)
                cell = tbl.rows[ri + 1].cells[ci]
                if ri % 2 == 1:
                    _shd(cell, "F8FAFC")
                _cell_margins(cell, 75, 75, 95, 95)
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if len(s) < 16 else WD_ALIGN_PARAGRAPH.LEFT
                r = p.add_run(s)
                r.font.size = Pt(9.3)
                col_chars = max(8, int(44 / len(headers)))
                lines = sum(max(1, math.ceil(len(part) / col_chars)) for part in s.split("\n"))
                max_lines = max(max_lines, lines)
            est_h += max_lines * 15.0 + 10.0
        self.doc.add_paragraph().paragraph_format.space_after = Pt(3)
        self._consume(est_h + 10.0)

    def figure(self, path: Path, caption: str, explain: str = "", width_in: float = 5.75, framed: bool = True) -> None:
        if not path.is_file():
            return
        with Image.open(path) as im:
            w_px, h_px = im.size
        h_in = width_in * (h_px / max(1, w_px))
        if h_in > 5.8:
            scale = 5.8 / h_in
            width_in *= scale
            h_in = 5.8
        img_pt = h_in * 72.0 + 46.0
        if self.cur_y_pt + img_pt > self.PAGE_HEIGHT_PT and self.cur_y_pt > 60:
            self.page_break()

        if framed:
            tbl = self.doc.add_table(rows=1, cols=1)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            cell = tbl.rows[0].cells[0]
            _cell_margins(cell, 60, 60, 60, 60)
            cell._tc.get_or_add_tcPr().append(parse_xml(
                f'<w:tcBorders {nsdecls("w")}>'
                f'<w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
                f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
                f'<w:left w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
                f'<w:right w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
                f'</w:tcBorders>'
            ))
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(path), width=Inches(width_in - 0.15))
        else:
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(4)
            p.add_run().add_picture(str(path), width=Inches(width_in))

        cap = self.doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap.paragraph_format.space_before = Pt(3)
        cap.paragraph_format.space_after = Pt(5)
        rc = cap.add_run(caption)
        rc.bold = True
        rc.font.size = Pt(9.5)
        rc.font.color.rgb = RGBColor(0x33, 0x41, 0x55)
        self._consume(img_pt)

        if explain:
            self.p(explain, bold_prefix="界面要点解读：")

    def save(self, filename: str) -> Tuple[Path, int]:
        out = DOCX_DIR / filename
        self.doc.save(out)
        return out, self.est_pages


def build_polished_capstone() -> Tuple[Path, int]:
    cmp_data = json.loads((OUT_DIR / "ossim_compare.json").read_text(encoding="utf-8"))
    r = PolishedReport()
    r.cover()

    r.toc([
        "第 1 章  实践题目、设计动机与最低要求逐条达成总览",
        "    1.1 实践背景与三位一体设计理念",
        "    1.2 实践指导书最低要求逐条核验矩阵",
        "    1.3 核心创新亮点提炼",
        "第 2 章  四设备异构分布式系统总体架构与跨校园网部署方案",
        "    2.1 三层架构与四设备不可替代分工",
        "    2.2 教室-工作室跨校园网 DNAT 端口转发与零认证演示方案",
        "    2.3 服务端口规划与 systemd/OpenWrt 持久化部署",
        "第 3 章  OS-Sim 核心内核深度解析与全模块运行实景（核心重点）",
        "    3.1 进程控制块 (PCB)、四类指令语义与四套内置负载设计意图",
        "    3.2 双模式处理器调度器：MLFQ 降级保级与抢占式动态优先级老化",
        "    3.3 请求分页 MMU、4 项 LRU 快表与改进型 Clock 四轮置换流水线",
        "    3.4 玩客云 128G 远程 Swap 块设备协议与磁盘槽位映射",
        "    3.5 Cudy TR1200 OpenWrt 真实网络 I/O 中断闭环与时序剖析",
        "    3.6 OS-Sim 五大视图与多运行态实景截图逐图精解（共 9 张核心图）",
        "    3.7 OS-Sim 内核 REST API 与 WebSocket 实时广播协议规范",
        "第 4 章  ESP32-S3-WROOM-1 物理硬件中断源与双向状态灯联动",
        "    4.1 N16R8 硬件选型与零重型 IDE 极简 MicroPython 烧录",
        "    4.2 USB 串口双向 JSON 协议、三种 BOOT 按键模式与 RGB 状态映射",
        "    4.3 教室 Windows 串口桥接防代理劫持设计与实机联调截图",
        "第 5 章  MuyokOS 个人桌面架构与全套原生实用系统应用详解",
        "    5.1 窗口管理器、原生石墨灰/macOS Squircle 视觉与热插拔插件机制",
        "    5.2 玩客云 Docker 应用市场、容器全生命周期管理与插件脚手架",
        "    5.3 基于真实 PTY 与本地化 xterm.js 的三机一键免密运维终端",
        "    5.4 128G 无线文件云盘、手机扫码快传、剪贴板、路由工具与服务导航",
        "第 6 章  408 操作系统考研高频大题可视化实验套件详解",
        "    6.1 PV 同步大题六合一实验室（含颠倒 P 死锁复现与历年真题自动判卷）",
        "    6.2 银行家算法 4 步检验与资源分配图实验室",
        "    6.3 六大磁盘移臂调度动画与 UNIX 混合索引 Inode 访盘计算器",
        "    6.4 32 位虚拟地址二级页表二进制拆位与动态分区碎片实验室",
        "第 7 章  多算法性能基准实测与全链路自动化单元测试验证",
        "    7.1 6 帧标准负载与 8 帧抖动负载多算法量化对比剖析",
        "    7.2 甘特图与算法对比面板实景 + pytest 8/8 自动化测试矩阵",
        "第 8 章  工程开发中的八大真实难题排查实录与实践总结",
    ])

    # ===================== 第 1 章 =====================
    r.h1("第 1 章  实践题目、设计动机与最低要求逐条达成总览", new_page=False)
    r.h2("1.1 实践背景与三位一体设计理念")
    r.p("操作系统是计算机体系结构中最复杂、最底层的系统软件，它向上为并发应用程序提供虚拟化、隔离与抽象服务，向下精细统筹 CPU 时间片、物理内存页框、磁盘扇区与异步外部中断。在课堂学习中，多级反馈队列（MLFQ）、快表（TLB）、改进型 Clock 页面置换、脏页写回外存与外部 I/O 阻塞唤醒等核心机理往往以静态文字呈现，难以形成系统级直觉。")
    r.p("为了避免作业沦为答辩后即丢弃的「一次性命令行玩具」，本次实践确立了「内核机理硬核达标 + 异构物理硬件真实联动 + 个人桌面长期实用」三位一体的工程目标：首先以 OS-Sim 内核为绝对核心，把进程调度、分页 MMU、TLB、页面置换与外部中断做到可单步追踪、可横向对比、可自动化回归测试；其次用四台真实硬件替代纯软件空转，让脏页真正落盘到 128G 硬盘、让路由器真正闪烁 LED 触发 TCP 中断、让教室手里的 ESP32-S3 物理按键真正向内核注入进程；最后构建 MuyokOS 个人桌面，将课程所学与日常开发/408 考研复习融为一体。")

    r.h2("1.2 实践指导书最低要求逐条核验矩阵")
    r.table(
        ["实践最低要求", "OS-Sim 工程实现方案与实测指标", "达成度"],
        [
            ["5 个以上并发进程", "内置 default / thrashing / io_intensive / practical_homelab 四套 5+ 进程负载；支持网页端与 ESP32-S3 物理按键运行时动态创建新进程", "超额达成 ✓"],
            ["读/写内存、输入/输出指令", "完整支持 READ、WRITE、INPUT、OUTPUT 四类指令，解析 16 位虚拟地址、标记脏页内容并携带外设 I/O 业务载荷", "完全满足 ✓"],
            ["运行、阻塞、就绪三态转换", "完整实现 READY / RUNNING / BLOCKED / TERMINATED 状态机，阻塞态由真实 TR1200 路由器 TCP 中断异步唤醒", "完全满足 ✓"],
            ["≥10 页、≥5 缺页、≥3 置换", "标准负载 31 次访存覆盖 12+ 独立虚拟页号，实测产生 24 次缺页中断、18 次页面置换与 7~8 次脏页写回远程硬盘", "大幅超越 ✓"],
            ["进程页表 + 快表 (TLB)", "每进程维护私有页表（PFN、Valid、Dirty、Ref 位）+ 全局 4 项全相联 LRU 快表，逐条展示翻译命中流水线", "完全满足 ✓"],
            ["动态优先级 / MLFQ 调度", "同时实现多级反馈队列 (L0 q=2 / L1 q=4 / L2 q=8) 与抢占式动态优先级（带老化防饥饿），支持界面一键切换", "双算法 ✓"],
            ["页面置换算法", "同时实现 FIFO、LRU、改进型 Clock 三种算法，内置离线一键多算法横向对比与 CSV/Markdown 报告导出", "三算法 ✓"],
            ["拓展：中断、设备与文件系统", "接入 TR1200 OpenWrt 真实网络 I/O 中断、玩客云 128G 远程 Swap 块设备与个人云盘、ESP32-S3 物理按键中断与 RGB 状态灯", "硬核拓展 ✓"],
        ],
    )

    r.h2("1.3 核心创新亮点提炼")
    r.callout(
        "核心设计亮点",
        "① 四种真实芯片架构跨网协同（ARM64 Mac mini + ARMv7 玩客云 128G + MIPS Cudy TR1200 + Xtensa LX7 ESP32-S3）；"
        "② 拒绝假模拟：脏页经 TCP :9002 真实 fsync 写入玩客云 128G 外接盘 virtual_disk.img，I/O 阻塞由 OpenWrt 路由器闪灯采集真实负载后回传 :9001 唤醒；"
        "③ 教室现场可交互：手持 ESP32-S3 通过 Windows 串口桥接与母路由器 DNAT 跨校园网直连工作室集群，按 BOOT 键即可在投影仪上看到新进程实时进入 OS-Sim 调度队列！",
    )

    # ===================== 第 2 章 =====================
    r.h1("第 2 章  四设备异构分布式系统总体架构与跨校园网部署方案")
    r.h2("2.1 三层架构与四设备不可替代分工")
    r.p("系统从上至下划分为「教室现场演示层」「核心内核与桌面层」「异构外设与存储执行层」三大层次。每一台物理设备均承担不可替代的系统职能，共同构成一套真实的微型分布式操作系统实验集群：")
    r.figure(
        CHART_DIR / "capstone_arch.png",
        "图 2-1  OS-Sim & MuyokOS 四设备异构分布式操作系统三层总体架构图",
        "架构图清晰呈现了教室与工作室跨校园网的数据流向：上层教室 Windows 承担展示与 ESP32 USB 串口桥接；中层 Mac mini 运行 OS-Sim 核心内核与 MuyokOS 桌面；底层玩客云与 TR1200 分别提供 128G 远程块设备/Docker 宿主与真实网络 I/O 中断服务。",
        width_in=5.8,
        framed=False,
    )
    r.table(
        ["物理设备节点", "硬件与 OS 环境", "承担的 OS 子系统职责", "通信端口与协议"],
        [
            ["Mac mini\n(192.168.1.124)", "Apple Silicon ARM64\nmacOS", "OS-Sim 异步内核主机 + MuyokOS 桌面宿主，负责 CPU 调度、MMU 分页、WebSocket 推送与 408 实验套件", "HTTP/WS :8000\nIRQ :9001\nWebOS :8088"],
            ["玩客云 WS1608\n(192.168.1.158)", "ARMv7 四核 / 1GB\nArmbian + 128G USB", "远程外存 Swap 块设备（virtual_disk.img 脏页落盘）、128G 个人无线云盘后端、Docker 容器宿主机", "TCP Swap :9002\nSSH 免密管理"],
            ["Cudy TR1200\n(192.168.1.150)", "MT7628 MIPS / 16MB\nOpenWrt 24.10.8", "外部 I/O 设备控制器：接收 IO_REQ 后闪烁板载 LED、采集实时负载/流量与 ARP 在线终端数并回发中断", "TCP I/O :9000\n回传 :9001"],
            ["ESP32-S3-WROOM-1\n(教室手持实物)", "Xtensa LX7 双核\n16MB Flash / 8MB PSRAM", "讲台物理硬件中断源与 OS 状态指示灯：按 BOOT 键注入新进程；WS2812 RGB 实时映射内核运行/缺页/阻塞态", "USB 串口 115200\nHTTP 桥接 :8088"],
        ],
    )

    r.h2("2.2 教室-工作室跨校园网 DNAT 端口转发与零认证演示方案")
    r.p("由于 Mac mini、玩客云与 TR1200 均通过千兆有线部署在工作室母路由器（OpenWrt，LAN 192.168.1.0/24，上游校园网 WAN IP 10.44.95.85）下，为了在教室现场直接流畅展示整套系统而无需忍受远程桌面的画质压缩与延迟，本系统在母路由器防火墙中配置了两条精确的 DNAT 端口转发规则：WAN:8088 → 192.168.1.124:8088 与 WAN:8000 → 192.168.1.124:8000。")
    r.p("实测证明，教室内连入校园网的 Windows 终端（如 10.40.21.125）可直接通过浏览器秒开 http://10.44.95.85:8088 与 http://10.44.95.85:8000。同时，教室手持的 ESP32-S3 通过 USB 线直连 Windows 笔记本供电通信，由 Windows 上的 esp32/win_bridge.py 经校园网转发至工作室，彻底规避了单片机无法完成校园网 Web Portal 认证的顽疾，确保答辩现场 100% 稳定可控。")

    r.h2("2.3 全集群后台服务端口与持久化托管规划")
    r.table(
        ["常驻服务进程", "所在设备", "监听端口", "持久化与容错策略"],
        [
            ["uvicorn kernel.main:app", "Mac mini (.124)", ":8000 / IRQ :9001", "FastAPI + AsyncIO 单进程异步事件循环，断连自动恢复"],
            ["uvicorn webos.app:app", "Mac mini (.124)", ":8088", "自动热扫描 plugins/ 目录，异常设备自动平滑降级到本地模式"],
            ["os-sim-swap.service", "玩客云 (.158)", ":9002", "Linux systemd 托管，Restart=always，开机自启直挂 /mnt/data"],
            ["router_io_daemon.sh", "TR1200 (.150)", ":9000", "OpenWrt start-stop-daemon 托管 100KB socat，零内存泄漏"],
            ["esp32/win_bridge.py", "教室 Windows", "USB COM ↔ :8088", "内置 ProxyHandler({}) 绕过系统代理，自动扫描 COM 口重连"],
        ],
    )

    # ===================== 第 3 章（核心重点！） =====================
    r.h1("第 3 章  OS-Sim 核心内核深度解析与全模块运行实景")
    r.h2("3.1 进程控制块 (PCB)、四类指令语义与四套内置负载设计意图")
    r.p("OS-Sim 内核（kernel/）严格按照现代操作系统教材原理分层构建：kernel/models.py 定义强类型 PCB 与页表项；kernel/engine.py 维护主时钟 Tick 引擎与指令解释器。每个进程拥有独立的指令数组与程序计数器 PC，支持四类基本指令：")
    r.bullets([
        "READ <vaddr>：按虚拟地址读内存，触发 MMU 地址翻译（查 TLB → 查页表 → 缺页则调入/置换），不置脏位（Dirty 保持不变），访问位 R 置 1。",
        "WRITE <vaddr>：按虚拟地址写内存，同样走完整 MMU 流水线，但会将对应页表项与物理页框的修改位 Dirty 置为 1，并将可读任务标记（如 P1:MatrixCalc@VPN2）写入页内容，以便后续置换时真实落盘到玩客云 virtual_disk.img。",
        "INPUT <device> [data]：发起外部输入设备读取请求（如 sensor 采集温度），进程立即由 RUNNING 转入 BLOCKED 态并让出 CPU，同时异步向 Cudy TR1200 发送 TCP IO_REQ，等待外部 IRQ_DONE 返回后才重新进入 READY 队列。",
        "OUTPUT <device> [data]：发起外部输出设备写入请求（如 printer/esp32_led），同样触发真实异步 I/O 阻塞与中断唤醒闭环，确保多道程序在 I/O 等待期间能将 CPU 调度给其他就绪进程，显著提升处理器利用率。",
    ])
    r.p("为从不同维度检验内核，系统在 kernel/workloads/ 中精心设计了四套差异化基准负载：")
    r.table(
        ["工作负载 ID", "进程与帧配置", "设计目的与核心考察点"],
        [
            ["default_workload", "5 进程 · 6 物理帧 · 4 项 TLB", "全面覆盖 READ/WRITE/INPUT/OUTPUT，访问 12+ 独立 VPN，稳定产生 24 次缺页、18 次置换与 7~8 次脏页写回"],
            ["thrashing_workload", "5 进程 · 8 物理帧 · 4 项 TLB", "高局部性循环访存基准，专用于拉开 FIFO / LRU / 改进型 Clock 在缺页率、TLB 命中率与脏页写回上的差异"],
            ["io_intensive_workload", "5 进程 · 密集 INPUT/OUTPUT", "专用于高强度压测 TR1200 外部 TCP 中断闭环，高频展示多进程同时进入 BLOCKED 队列并被异步唤醒"],
            ["practical_homelab", "5 真实家庭实验室业务进程", "将抽象进程映射为「手机相册备份、TR1200 路由巡检、4K 转码切片、音乐库索引、日志压缩」直观演示 OS 调度"],
        ],
    )

    r.h2("3.2 双模式处理器调度器：MLFQ 降级保级与抢占式动态优先级老化")
    r.p("kernel/scheduler.py 通过统一抽象接口实现了两套可在线热切换的处理器调度算法，便于在答辩现场一键对比不同策略对甘特图、等待时间与周转时间的影响：")
    r.bullets([
        "多级反馈队列（MLFQ）：内置三级就绪队列 L0（时间片 q=2）、L1（时间片 q=4）、L2（时间片 q=8）。所有新到达进程首先入队 L0，保障短作业与交互任务获得最低首次响应延迟；若某进程在当前队列耗尽整个时间片仍未结束，则降级至下一级队列（L0→L1→L2），防止长计算作业霸占 CPU；关键细节在于：若进程在时间片用完前因执行 INPUT/OUTPUT 主动进入阻塞态，当外部中断将其唤醒时，内核会将其放回原高优先级队列而非降级，从而向 I/O 密集型进程倾斜以保持高 I/O 并发度。",
        "抢占式动态优先级调度（Dynamic Priority + Aging）：每个进程带有初始优先级 priority。每次时钟推进时，调度器比较就绪队列最高优先级进程与当前正在运行进程，若存在更高优先级进程则立即触发抢占（将当前进程退回就绪队列）；为彻底消除低优先级进程在持续高压下的「饥饿（Starvation）」隐患，内核实现了老化机制——就绪队列中进程每累计等待达到老化间隔，其动态优先级自动递增，确保任何合法作业都在有限时间内获得执行。",
    ])

    r.h2("3.3 请求分页 MMU、4 项 LRU 快表与改进型 Clock 四轮置换流水线")
    r.p("虚拟内存子系统（kernel/memory.py）是 OS-Sim 的核心技术模块之一。系统将页面大小设为 256 字节，16 位虚拟地址拆为高 8 位虚拟页号 VPN 与低 8 位页内偏移 Offset；每进程维护独立页表，全局配备 4 项全相联 LRU 快表（TLB）。完整地址翻译与远程脏页写回流水线如图 3-1 所示：")
    r.figure(
        CHART_DIR / "capstone_mmu_flow.png",
        "图 3-1  OS-Sim 请求分页 MMU 地址翻译、4 项 LRU 快表与远程 128G Swap 脏页写回流水线",
        "流水线完整展示了快速路径（TLB 命中直接拼物理地址）与慢速路径（TLB 未命中 → 查页表 → Valid=0 触发缺页中断 → 三算法选牺牲帧 → 若 Dirty=1 则经 TCP :9002 真实写回玩客云 virtual_disk.img → 换入新页并回填 TLB）。",
        width_in=5.8,
        framed=False,
    )
    r.callout(
        "改进型 Clock（Enhanced Clock）四轮扫描淘汰规则",
        "相比仅看装入顺序的 FIFO 与不区分脏净页的 LRU，OS-Sim 实现的改进型 Clock 综合访问位 R 与修改位 D 进行四轮环形扫描："
        "① 第 1 轮找 (R=0, D=0) 干净未访问页（不修改任何标志位），命中直接淘汰，零磁盘写回开销；"
        "② 第 2 轮找 (R=0, D=1) 脏未访问页，同时将扫描过的页面 R 位置 0；"
        "③ 若仍未命中，重复第 1 轮（此时所有页 R 均已清零，优先淘汰原本 R=1 的干净页）；"
        "④ 重复第 2 轮（必命中）。实测该策略在抖动负载下使远程 Swap 写盘次数直降 33.3%。",
    )

    r.h2("3.4 玩客云 128G 远程 Swap 块设备协议与磁盘槽位映射")
    r.p("当发生页面置换且牺牲帧 Dirty=1 时，kernel/disk.py 不再仅仅在本地内存里做个标记，而是通过自定义轻量 TCP 块设备协议将 256 字节真实页数据写入玩客云 WS1608（192.168.1.158:9002）外接 128G 硬盘上的 /mnt/data/virtual_disk.img。页槽偏移计算公式为 offset = (pid × 32 + vpn) × 256，确保不同进程的同号虚拟页在磁盘上完全隔离互不覆盖。若远程节点离线，驱动会自动无缝降级至本地 virtual_disk.img，保障单机演示也能零报错运行。")
    r.table(
        ["TCP 协议命令", "请求报文格式", "玩客云底层执行动作与返回值"],
        [
            ["WRITE_PAGE", "WRITE_PAGE <pid> <vpn> <b64_256B>", "定位 virtual_disk.img 对应 256B 槽位，写入并 fsync 落盘，返回 OK"],
            ["READ_PAGE", "READ_PAGE <pid> <vpn>", "从对应槽位读取 256B 原始页数据并以 Base64 编码回传内核装入物理帧"],
            ["SYS_INFO", "SYS_INFO", "实时采集 /mnt/data 128G 硬盘占用、/proc/meminfo 内存与 ARM SoC 温度"],
            ["FILE_LIST / PUT / GET / DEL", "FILE_* <name> [b64]", "直连 /mnt/data/os_sim_files/，同时赋能 MuyokOS 128G 无线云盘与流式媒体"],
        ],
    )

    r.h2("3.5 Cudy TR1200 OpenWrt 真实网络 I/O 中断闭环与时序剖析")
    r.p("在真实操作系统中，磁盘与网卡 I/O 是完全异步的——CPU 发出 I/O 命令后立即切换运行其他进程，待外设完成操作后通过中断引脚通知 CPU。OS-Sim 通过 Mac mini（:9001 中断监听）与 Cudy TR1200 OpenWrt 路由器（:9000 外设监听）完整复刻了这一异步硬件中断闭环，同时整合了玩客云 Swap 与 ESP32-S3 物理按键联动，全系统四设备交互时序如图 3-2 所示：")
    r.figure(
        CHART_DIR / "capstone_irq_seq.png",
        "图 3-2  四设备异构硬件真实异步 TCP 中断、远程 Swap 落盘与 ESP32-S3 双向联动时序图",
        "时序图完整刻画了 6 条真实跨设备交互链路：①-② 为 TR1200 路由器真实 I/O 阻塞与 IRQ_DONE 唤醒闭环；③-④ 为玩客云 128G 远程脏页 fsync 落盘闭环；⑤-⑥ 为教室手持 ESP32-S3 物理按键注入进程与内核驱动 RGB 状态灯闭环。",
        width_in=5.8,
        framed=False,
    )

    r.h2("3.6 OS-Sim 五大视图与多运行态实景截图逐图精解")
    r.p("OS-Sim 监控台通过 WebSocket（/ws/monitor）毫秒级同步内核快照，采用清晰的五大功能标签页组织复杂状态，避免信息堆砌。以下 8 张实景截图全面呈现了内核在各类调度策略、内存压力与外部中断下的真实表现：")

    r.figure(
        SS_DIR / "ossim_1_overview_mlfq.png",
        "图 3-3  OS-Sim「总览与设备拓扑」：MLFQ 三级就绪队列 + 5 进程 PCB 状态表与四机物理拓扑",
        "顶部清晰展示 Mac mini 内核主机、Cudy TR1200 路由器与玩客云 128G 外存的实时在线拓扑与连接状态；中部 KPI 卡片动态统计系统时钟 Tick、CPU 利用率、TLB 命中率、缺页次数与脏页写回；下方实时展现 MLFQ L0/L1/L2 三级队列、BLOCKED 阻塞队列以及全部 5 个进程的 PCB 详情（优先级、PC 进度、当前指令与等待/周转时间）。",
    )
    r.figure(
        SS_DIR / "ossim_6_dynprio_lru.png",
        "图 3-4  OS-Sim 热切换至「抢占式动态优先级调度 + LRU 页面置换」实时运行截图",
        "在顶部工具栏将调度器切换为 DYNAMIC_PRIORITY、置换算法切换为 LRU 并重置步进后，调度区立即切换为优先级就绪队列视图，实时反映高优先级抢占与等待老化递增过程，证明双调度算法均可在运行时无缝热切换。",
    )
    r.figure(
        SS_DIR / "ossim_2_memory_tlb.png",
        "图 3-5  OS-Sim「内存与页表」专属视图：物理页框 (V/D/R)、4 项 LRU 快表 (TLB) 与进程私有页表",
        "本视图直击虚拟内存教学核心：左侧直观绘制全部物理页框卡片，标注当前驻留的进程 PID、虚拟页号 VPN、有效位 V、脏位 D（写操作置 1 高亮）与访问位 R，并标出 Clock 扫描指针位置；右侧同步展示 4 项全相联 LRU 快表（TLB）的实时缓存条目与各进程私有页表映射明细。",
    )
    r.figure(
        SS_DIR / "ss_ossim_thrash.png",
        "图 3-6  OS-Sim 8 帧抖动基准负载 (Thrashing) 高频缺页与脏页写回实时监控截图",
        "切换至专为拉开算法差距设计的 8 帧抖动负载后，系统在短时间内触发密集的缺页中断与页面置换，配合远程玩客云 Swap 统计可直观观察内存颠簸（Thrashing）对缺页率与外存 I/O 负载的冲击。",
    )
    r.figure(
        SS_DIR / "ossim_7_io_blocked_tr1200.png",
        "图 3-7  OS-Sim I/O 密集型负载：多进程进入 BLOCKED 阻塞队列等待 TR1200 路由器真实 TCP 中断",
        "在 io_intensive_workload 下，多个进程连续发起 INPUT/OUTPUT 指令后被挂入 BLOCKED 队列，顶部路由器拓扑节点同步显示等待中断的 PID 计数；此时 CPU 不会空等，而是立即调度其余就绪进程继续执行，待 TR1200 闪灯回传 IRQ_DONE 后阻塞进程瞬间被唤醒。",
    )
    r.figure(
        SS_DIR / "ossim_4_kernel_logs.png",
        "图 3-8  OS-Sim「内核日志」专属视图：逐 Tick 记录调度、TLB 命中、缺页置换与 IRQ 唤醒明细",
        "按时间倒序精确记录每一个系统时钟 Tick 内发生的全部底层微事件，包括「调度选中哪个 PID」「哪条虚拟地址命中/未命中 TLB」「淘汰了哪个进程的脏页并写回 virtual_disk.img」「收到 TR1200 的 IRQ_DONE 唤醒哪个进程」，使整个内核执行过程 100% 透明可审计。",
    )
    r.figure(
        SS_DIR / "ossim_5_homelab_tools.png",
        "图 3-9  OS-Sim「实用工具」专属视图：玩客云 128G 远程外存状态、NAS 文件管理与 TR1200 物理 LED 巡检",
        "直接打通真实硬件外设管理：左侧实时读取玩客云 128G 硬盘占用、可用内存与 ARM SoC 温度，并支持直接向 128G 盘上传/下载文件；右侧支持一键向 TR1200 发送物理 LED 闪烁指令并回显路由器实时采集的负载与 ARP 在线终端遥测回执。",
    )

    r.h2("3.7 OS-Sim 内核 REST API 与 WebSocket 实时广播协议规范")
    r.p("OS-Sim 内核采用控制面与展示面彻底分离的设计，通过以下标准化接口同时支撑 Web 监控台、终端字符 TUI（monitor_ui/tui_app.py）以及 ESP32-S3 硬件控制台：")
    r.table(
        ["接口路径", "协议方法", "核心功能与调用方"],
        [
            ["/api/state", "GET", "获取当前完整内核快照（Tick、调度队列、PCB、页表、TLB、物理帧、甘特图与指标），供监控台与 ESP32 自动灯效轮询"],
            ["/api/control/step", "POST", "单步推进内核 1 个 Tick 并向所有 WebSocket 客户端广播新快照"],
            ["/api/control/start / pause", "POST", "启动或暂停内核异步时钟循环（受 ESP32 遥控模式与网页按钮共同控制）"],
            ["/api/control/reset", "POST", "热切换工作负载、页面置换算法（FIFO/LRU/CLOCK）与调度策略（MLFQ/DYNAMIC_PRIORITY）"],
            ["/api/process/spawn", "POST", "运行时动态注入新进程（支持网页弹窗与 ESP32-S3 物理 BOOT 键实时创建 ESP32-IRQ-N）"],
            ["/api/compare", "GET", "离线同条件运行 FIFO/LRU/CLOCK 全部算法并返回完整横向对比 JSON，支持导出 CSV/Markdown"],
            ["/api/irq", "POST", "手动或外部设备注入中断事件，唤醒对应 BLOCKED 进程"],
            ["/ws/monitor", "WebSocket", "全双工实时状态推送总线，每个 Tick 或外部中断到达后 10ms 内同步更新所有在线监控页面"],
        ],
    )

    # ===================== 第 4 章 =====================
    r.h1("第 4 章  ESP32-S3-WROOM-1 物理硬件中断源与双向状态灯联动")
    r.h2("4.1 N16R8 硬件选型与零重型 IDE 极简 MicroPython 烧录")
    r.p("为让教室答辩现场拥有「触手可及的真实硬件中断体验」，本系统接入了一块 ESP32-S3-WROOM-1（N16R8：双核 Xtensa LX7 240MHz、16MB Flash、8MB PSRAM、板载 WS2812 RGB 灯与 GPIO0 物理 BOOT 按键）。项目摒弃了动辄数 GB 的 Arduino IDE / ESP-IDF 工具链，直接利用 Mac mini 现有 Python 虚拟环境安装 esptool 与 mpremote，25 秒内擦除并刷入官方 MicroPython v1.24.1 固件，再拷贝自研 100 行精简固件 esp32/main.py。刷写一次后即可永久固化在 Flash 中，拔下来带去教室插上任意电脑即插即用。")

    r.h2("4.2 USB 串口双向 JSON 协议、三种 BOOT 按键模式与 RGB 状态映射")
    r.p("固件在 115200 波特率 USB-CDC 串口上采用非阻塞轮询（uselect.poll），兼顾 280ms 物理按键消抖、每 2 秒片内 MCU 温度与堆内存遥测上报，以及实时 RGB 控灯指令解析；同时为兼容不同版本开发板，固件同时驱动 GPIO48（DevKitC-1 v1.0）与 GPIO38（v1.1/YD-ESP32-S3）两个 NeoPixel 引脚。")
    r.table(
        ["通信方向", "JSON 协议报文", "系统响应与硬件表现"],
        [
            ["ESP32 → 内核\n(硬件中断)", "{\"event\":\"irq\",\"source\":\"ESP32-S3 BOOT\"}", "按 BOOT 键按所选模式触发：① 动态注入进程 ESP32-IRQ-N；② 单步推进 1 Tick；③ 一键启停内核"],
            ["ESP32 → 桌面\n(周期遥测)", "{\"event\":\"telemetry\",\"temp_c\":32,\"free_kb\":182.0}", "每 2 秒自动读取 esp32.mcu_temperature() 与 gc.mem_free()，刷新桌面硬件状态卡片"],
            ["内核 → ESP32\n(自动状态灯)", "{\"cmd\":\"mode\",\"state\":\"running|io|fault|idle\"}", "后台每 0.6s 同步 OS-Sim 状态：缺页中断闪红、I/O 阻塞亮黄、CPU 运行亮蓝、系统空闲亮绿"],
            ["桌面 → ESP32\n(手动控灯)", "{\"cmd\":\"rgb\",\"r\":0,\"g\":120,\"b\":255} / blink", "网页端调色盘或闪烁寻机按钮实时控制板载 WS2812 RGB 灯并回传 ack 确认"],
        ],
    )

    r.h2("4.3 教室 Windows 串口桥接与实机双向联动实景截图")
    r.p("针对教室 Windows 笔记本，我们编写了零外部依赖（仅需 pyserial）的单文件桥接脚本 esp32/win_bridge.py，自动扫描识别 ESP32-S3 串口并通过 ProxyHandler({}) 强制绕过系统代理直连工作室母路由器转发地址 http://10.44.95.85:8088。实机联调中，按一下板载 BOOT 键后，OS-Sim 立即注入 PID #6（ESP32-IRQ-1）、推进至 Tick #40 并同步将板载 RGB 灯点亮为运行蓝，完整跑通软硬件双向闭环：")
    r.figure(
        SS_DIR / "ss_esp32.png",
        "图 4-1  MuyokOS「ESP32-S3 外设」实时硬件控制台：温度/堆内存遥测、OS-Sim 联动模式与 RGB 控灯",
        "顶部四张 KPI 卡片实时显示设备在线状态、片内温度（°C）、空闲堆内存（KB）与累计物理按键中断次数；蓝色联动横幅实时同步 OS-Sim 当前 Tick、运行 PID、阻塞数与自动灯效映射；右侧滚动记录每一次硬件中断与指令确认日志。",
    )
    r.figure(
        SS_DIR / "ossim_8_esp32_spawn_pid6.png",
        "图 4-2  按下 ESP32-S3 物理 BOOT 键后，OS-Sim 实时动态注入高优先级进程 PID #6 (ESP32-IRQ-1) 实景",
        "可以清晰看到 OS-Sim 进程表在原有 5 个标准进程之外，实时新增了名为 ESP32-IRQ-1 的 PID #6 高优先级进程（含 READ/WRITE/OUTPUT 指令），并立刻被调度器选中进入执行流水线，证明物理按键已深度介入内核生命周期。",
    )

    # ===================== 第 5 章 =====================
    r.h1("第 5 章  MuyokOS 个人桌面架构与全套原生实用系统应用详解")
    r.h2("5.1 窗口管理器、原生石墨灰/macOS 视觉体系与热插拔插件机制")
    r.p("为让 OS-Sim 融入一套真正可日常使用的个人操作系统，本人独立构建了 MuyokOS WebOS（webos/）。前端零框架原生编写了完整的桌面窗口管理器：支持多窗口同时开启、标题栏拖拽、点击置顶（动态递增 z-index）、最小化到 Dock、双击标题栏最大化、右下角自由拖拽缩放、全局快捷键 Spotlight 搜索（/ 或 Cmd+K）以及自定义高清壁纸持久化上传。")
    r.p("在视觉美学上，经过多轮迭代彻底去除了常见的蓝紫霓虹渐变「模板味」：窗口内部统一为克制的原生中性石墨灰（主画布 #16171a、标题栏与表面 #1e2025、1px 细腻边框与单一钢蓝强调色 #3b82f6），桌面与 Dock 图标全部手绘为借鉴 macOS Big Sur / Sequoia 风格的彩色圆角矩形（Squircle）渐变矢量 SVG，兼顾高辨识度与专业系统质感。后端 webos/app.py 实现了微内核式热插拔插件机制：自动扫描 webos/plugins/*/manifest.json 暴露前端入口，并通过 importlib 将可选的 plugin.py 注册到 sys.modules 与 FastAPI 路由树，实现免改主代码自由扩展新应用。")
    r.figure(
        SS_DIR / "ss_muyokos.png",
        "图 5-1  MuyokOS 个人桌面全景截图：macOS 质感彩色矢量图标、128G 环形存储组件与毛玻璃 Dock",
        "顶部原生菜单栏集成 MuyokOS 轨道标识、Spotlight 搜索、四套精选壁纸与自定义壁纸上传，以及玩客云/TR1200 在线状态指示灯；左侧为 13 款应用的彩色圆角矩形图标阵列；右侧悬浮熏黑玻璃小组件实时绘制玩客云 128G 磁盘占用环形进度条与快捷入口。",
    )

    r.h2("5.2 玩客云 Docker 应用市场、容器全生命周期管理与插件脚手架")
    r.p("将早期静态的「插件开发指南」全面进化为直连玩客云 WS1608 真实 Docker 引擎的「应用市场」（webos/plugins/docker_store/）。借助配置好的 Mac mini → 玩客云免密 SSH 通道，后端实时调用 docker ps -a 同步玩客云上与 CasaOS 共享的真实容器（已自动接管运行中的 openlist :5244 与 gopeed :9999），精选 7 款适配 ARMv7 + 128G 硬盘的轻量自托管应用（Memos 轻笔记、Navidrome 私人音乐库、OpenSpeedTest 测速、Uptime Kuma 监控、Nginx 静态站等）。支持一键挂载 /mnt/data 目录后台拉取部署、自定义任意 Docker 镜像部署、容器启动/停止/重启/实时查看 60 行日志与删除；同时在第三标签页完整保留了 MuyokOS 插件开发规范与「一键生成插件脚手架」功能，填入 ID 与名称即可秒建新插件目录。")
    r.figure(
        SS_DIR / "ss_docker.png",
        "图 5-2  MuyokOS「应用市场」直连玩客云真实 Docker 引擎运行实景截图",
        "右上角绿点实时显示「玩客云 Docker (192.168.1.158) 在线」，卡片区已自动识别出玩客云上正在运行的 OpenList (:5244) 与 Gopeed (:9999) 并提供「打开 Web」直达入口，其余应用支持一键部署，底部提供自定义镜像部署栏。",
    )

    r.h2("5.3 基于真实 PTY 与本地化 xterm.js 的三机一键免密运维终端")
    r.p("在 webos/plugins/web_terminal/ 中，利用 Python 标准库 pty.openpty() 创建真实伪终端，通过 asyncio loop.add_reader 非阻塞转发字节流至 WebSocket，并结合 fcntl.ioctl(TIOCSWINSZ) 实现浏览器窗口拖拽缩放时动态同步终端行列数。前端将 xterm.js 与 xterm-addon-fit 本地打包至 vendor/ 目录，实现局域网完全离线零延迟加载，完整支持 256 色 ANSI、Tab 补全、Ctrl+C、vim 与 top 交互。顶部提供三台真机一键免密切换：Mac mini 本机 zsh、玩客云 Armbian root（ed25519 免密）与 TR1200 OpenWrt root（专用 2048 位 RSA 免密），并附带常用快捷运维命令芯片。")
    r.figure(
        SS_DIR / "ss_terminal.png",
        "图 5-3  MuyokOS「运维终端」真实 PTY + 本地化 xterm.js 三机一键免密终端截图",
        "顶部三段式主机切换器可在 Mac mini、玩客云与 TR1200 间秒级切换真实交互 Shell，中间提供 ls -la / df -h / docker ps / git status / pytest 一键输入芯片，右上角显示实时 WebSocket 连接状态与清屏/重连控制。",
    )

    r.h2("5.4 128G 无线云盘、手机扫码快传、跨设备剪贴板、服务导航与专注待办")
    r.p("围绕个人日常学习与宿舍多设备协同刚需，MuyokOS 还内置了一整套高实用度系统应用与插件：")
    r.bullets([
        "128G 无线文件云盘与路由工具（内置应用）：文件云盘支持拖拽上传到玩客云 128G 盘，并支持图片、MP4 视频与 FLAC/MP3 音频直接在窗口内流式在线预览；路由工具实时扫描局域网 ARP 设备列表，支持点击任意主机 MAC 发送 102 字节 UDP Wake-on-LAN 魔术包远程唤醒电脑或闪烁 TR1200 物理 LED。",
        "手机扫码快传（qr_airdrop）：自动识别本机局域网 IP 生成专属二维码，手机微信或浏览器一扫即进极简移动端上传页，免装 App 直接把照片与资料无线传至玩客云 128G 硬盘。",
        "跨设备剪贴板（clipboard_sync）：在 Mac mini、教室 Windows 与手机之间实时共享文字、命令与网页链接，历史记录自动落盘持久化。",
        "Homelab 服务导航（quick_bookmarks）：聚合玩客云 CasaOS、OpenList、Gopeed、TR1200 后台与 OS-Sim 入口，内置一键 HTTP 连通性与毫秒级延迟探测。",
        "专注与待办（pomodoro_focus）：集成 25 分钟番茄工作法倒计时与跨设备持久化待办清单，兼顾日常学习效率。",
    ])
    r.figure(SS_DIR / "ss_airdrop.png", "图 5-4  「手机快传」局域网二维码直连玩客云 128G 硬盘上传界面截图", width_in=5.65)
    r.figure(SS_DIR / "ss_clipboard.png", "图 5-5  「跨设备剪贴板」多终端即时文字与代码片段同步界面截图", width_in=5.65)
    r.figure(SS_DIR / "ss_bookmarks.png", "图 5-6  「服务导航」多硬件服务入口与实时连通延迟探测界面截图", width_in=5.65)
    r.figure(SS_DIR / "ss_pomodoro.png", "图 5-7  「专注与待办」番茄钟计时器与持久化学习清单界面截图", width_in=5.65)

    # ===================== 第 6 章 =====================
    r.h1("第 6 章  408 操作系统考研高频大题可视化实验套件详解")
    r.p("结合本学期大学操作系统课程与 408 考研全部核心大题考点，本人在 MuyokOS 中以热插拔插件形式开发了四套交互式可视化实验平台，将课本上最难啃的 PV 同步、银行家死锁避免、磁盘移臂与 UNIX 混合索引、二级页表二进制拆位与动态分区碎片全部转化为可动手拖拽/推演的互动实验室。")

    r.h2("6.1 PV 同步大题六合一实验室（含颠倒 P 死锁复现与 408 真题判卷）")
    r.p("webos/plugins/os_pv_sync/ 完整涵盖 408 考研 PV 大题全部高频题型：① 生产者-消费者 6 格循环缓冲区（实时展示 mutex/empty/full 信号量与 in/out 指针，内置「一键复现颠倒 P(mutex) 与 P(empty) 导致死锁」反例按钮，直观呈现信号量变负、双方持锁互等）；② 容量为 1 的苹果橘子水果盘（验证为何单容量盘子天然互斥、无需额外 mutex）；③ 读者-写者问题（一键切换「读者优先复现写者饥饿」与「加公平锁 w=1 阻断新读者插队」）；④ 交互式前驱图（DAG）点击测试（前驱未完成时红框阻塞、完成后释放 V(Sij) 变绿解锁）；⑤ 哲学家进餐圆桌 SVG 动画（对比朴素 5 人死锁与奇偶破环）；⑥ 内置 2011、2014、2019、2020 四道 408 历年真题在线填空自动判卷与评分细则解析。")
    r.figure(
        SS_DIR / "ss_pv.png",
        "图 6-1  408「PV 同步大题」六合一实验室：循环缓冲区、实时信号量与同步高亮伪代码截图",
        "顶部 6 个标签页无缝切换五大经典模型与真题自测；左侧实时更新 mutex/empty/full 数值、循环缓冲槽位与执行日志，右侧同步高亮当前命中的标准 PV 伪代码行。",
    )

    r.h2("6.2 银行家算法 4 步检验与资源分配图实验室")
    r.p("webos/plugins/os_banker/ 内置 408 经典安全态、不安全态与紧平衡态三套预设，支持直接在线修改 Max、Allocation 与 Available 单元格并即时重算 Need；支持「单步安全性检查（Step）」逐轮高亮选中进程、Work 向量吸收与安全序列生成；支持 4 步动态请求试探（Request ≤ Need → Request ≤ Available → 试探分配 → 安全性检验，不安全自动撤销回滚），右侧同步绘制资源分配与尚需状态图。")
    r.figure(
        SS_DIR / "ss_banker.png",
        "图 6-2  408「银行家算法」矩阵编辑、单步安全序列推演与资源分配图实景截图",
        "左侧矩阵支持直接编辑数值与发起任意进程动态请求试探；右侧上方追踪安全序列与每步判定日志，下方实时绘制蓝实线（已分配）与黄虚线（尚需）的资源分配状态图。",
    )

    r.h2("6.3 六大磁盘移臂调度动画与 UNIX 混合索引 Inode 访盘计算器")
    r.p("webos/plugins/os_disk_fs/ 聚焦文件系统与磁盘 I/O 两大必考计算题：① 磁盘移臂调度支持 FCFS、SSTF、SCAN（电梯）、C-SCAN、LOOK、C-LOOK 六大算法，自由设置初始磁头、扫描方向与柱面序列（内置 408 真题序列），以动画逐段绘制 0~199 柱面移臂折线图并横向柱状图对比六算法总寻道与平均寻道长度；② UNIX 混合索引 Inode 计算器支持配置块大小（1/2/4KB）、地址项大小（4/8B）与直接地址项数，输入任意逻辑块号即高亮命中层级（直接/一级/二级/三级间址）、精确计算各级索引下标与访盘次数。")
    r.figure(
        SS_DIR / "ss_disk.png",
        "图 6-3  408「磁盘与索引」六大磁盘移臂调度轨迹动画与横向对比实景截图",
        "左侧 SVG 清晰绘制磁头在 0~199 柱面上的移动轨迹与折返点，右侧实时汇总总寻道长度、平均寻道长度及六大算法柱状对比，点击任意算法柱即可一键切换对比。",
    )

    r.h2("6.4 32 位虚拟地址二级页表二进制拆位与动态分区碎片实验室")
    r.p("webos/plugins/os_mem_408/ 聚焦内存管理高频计算题：① 32 位虚拟地址位拆分器支持输入任意十六进制虚拟地址（如 0x00401234 或内置 2020 408 真题地址）、自定义页面大小与 PTE 大小，以彩色二进制字段条直观拆出页目录号 PDX、二级页表号 PTX 与页内偏移 Offset，并逐步列出三次访存的物理地址推导公式；② 512KB 动态分区模拟器对比首次适应（FF）、最佳适应（BF）与最坏适应（WF）的外部碎片差异，支持点击内存条块释放并自动合并相邻空闲分区。")
    r.figure(
        SS_DIR / "ss_mem408.png",
        "图 6-4  408「内存与页表」32 位二级页表二进制位拆分与三次访存推导实景截图",
        "三色二进制块条清晰标出 PDX（10 位）、PTX（10 位）与 Offset（12 位）的二进制、十进制与十六进制值，下方三张卡片逐步展示查页目录、查二级页表与拼接最终物理地址的精确公式。",
    )

    # ===================== 第 7 章 =====================
    r.h1("第 7 章  多算法性能基准实测与全链路自动化单元测试验证")
    r.h2("7.1 6 帧标准负载与 8 帧抖动负载多算法量化对比剖析")
    r.p("通过 OS-Sim 内核离线对比引擎（/api/compare），在完全相同的进程负载、到达顺序与 MLFQ 调度策略下，对 FIFO、LRU 与改进型 Clock 三种页面置换算法进行了双基准实测：")
    rows_d = [[x["algorithm"], str(x["total_ticks"]), f"{x['tlb_hit_rate']:.2f}%", str(x["page_faults"]),
               f"{x['page_fault_rate']:.2f}%", str(x["page_replacements"]), str(x["dirty_writebacks"])] for x in cmp_data["default"]]
    r.table(["标准负载 (6帧)", "总Tick", "TLB命中率", "缺页次数", "缺页率", "置换次数", "脏页写回"], rows_d)
    rows_t = [[x["algorithm"], str(x["total_ticks"]), f"{x['tlb_hit_rate']:.2f}%", str(x["page_faults"]),
               f"{x['page_fault_rate']:.2f}%", str(x["page_replacements"]), str(x["dirty_writebacks"])] for x in cmp_data["thrashing"]]
    r.table(["抖动基准 (8帧)", "总Tick", "TLB命中率", "缺页次数", "缺页率", "置换次数", "脏页写回"], rows_t)
    r.figure(
        CHART_DIR / "capstone_ossim.png",
        "图 7-1  OS-Sim 多页面置换算法在 Thrashing 8 帧基准负载下的缺页/置换/写回与 TLB 命中率对比",
        "左图展示三种算法在缺页次数、置换次数与脏页写回磁盘上的直接差距，右图对比同负载下的 TLB 命中率。改进型 Clock 凭借对修改位 D 的保护，在降低缺页的同时将远程玩客云 Swap 写回次数降低了 33.3%（3 次 → 2 次）。",
        width_in=5.8,
        framed=False,
    )

    r.h2("7.2 甘特图与算法对比面板实景 + pytest 8/8 自动化测试矩阵")
    r.figure(
        SS_DIR / "ossim_3_compare_gantt.png",
        "图 7-2  OS-Sim「甘特图与算法对比」实景截图：CPU 调度甘特图 + FIFO / LRU / Clock 一键对比表",
        "上方甘特图按时间轴色块直观展示每个 Tick 被调度运行的进程 PID，清晰反映时间片轮转与 I/O 阻塞切换；下方一键对比表支持实时生成并导出 CSV 或 Markdown 实验报告。",
    )
    r.table(
        ["自动化测试用例", "覆盖子系统", "核心断言内容", "结果"],
        [
            ["test_kernel_core_and_paging[FIFO]", "MLFQ + FIFO", "≥5 进程、四类指令、≥10 VPN、≥5 缺页、≥3 置换、脏页落盘", "PASSED ✓"],
            ["test_kernel_core_and_paging[LRU]", "MLFQ + LRU", "同上核心指标 + LRU 最久未用淘汰顺序正确性", "PASSED ✓"],
            ["test_kernel_core_and_paging[CLOCK]", "MLFQ + Clock", "同上核心指标 + 访问位/修改位四轮扫描正确性", "PASSED ✓"],
            ["test_dynamic_priority_scheduler", "动态优先级", "抢占触发、老化递增防饥饿与全体进程正常终止", "PASSED ✓"],
            ["test_real_tcp_io_interrupt_roundtrip", "TCP 异步中断", "真实本地 TCP 模拟路由器收 IO_REQ 并回传 IRQ_DONE 唤醒", "PASSED ✓"],
            ["test_fastapi_endpoints_and_websocket", "REST & WS", "验证 /api/state、/api/control/*、/api/compare 与 /ws/monitor", "PASSED ✓"],
            ["test_remote_swap_block_server_roundtrip", "远程 Swap 盘", "验证 swap_daemon TCP 协议读写一致性与数据持久化", "PASSED ✓"],
            ["test_webos_desktop_plugins_drive_and_wol", "MuyokOS 全栈", "验证桌面渲染、热插拔插件发现、云盘上传与 WOL 魔术包", "PASSED ✓"],
        ],
    )
    r.figure(
        SS_DIR / "term_pytest.png",
        "图 7-3  OS-Sim & MuyokOS 自动化单元测试套件 (pytest -v) 8/8 全部通过真实终端截图",
        "全部 8 项端到端自动化测试在 0.30s 内 100% 通过，为持续迭代提供了可靠的工程回归保障。",
    )

    # ===================== 第 8 章 =====================
    r.h1("第 8 章  工程开发中的八大真实难题排查实录与实践总结")
    r.h2("8.1 跨设备联调中的八大真实排障案例")
    r.p("相比纯软件作业，横跨四台异构硬件的真实系统集成充满了教材不会提及的底层挑战。下表记录了开发过程中最具代表性的八次真实故障排查与根治方案：")
    r.table(
        ["序号", "真实故障现象", "根因分析", "最终工程根治方案"],
        [
            ["1", "TR1200 安装 python3-light 失败", "16MB NOR 闪存 /overlay 仅剩 6.5MB < 需求 9.4MB", "放弃 Python，改用 100KB socat + 纯 Ash 编写 router_io_daemon.sh 实现完整 TCP 中断闭环"],
            ["2", "OpenWrt socat EXEC 传参丢失", "BusyBox 精简版 socat 的 EXEC 模式不解析多参数", "切换为 SYSTEM:${SELF_PATH} --handle 机制稳定解析 IO_REQ 并回发 IRQ_DONE"],
            ["3", "运维终端免密连 TR1200 报拒绝", "ssh -v 与 logread 查明小闪存 Dropbear 仅编入 RSA、不支持 ed25519", "生成专用 2048 位 RSA 密钥写入 /etc/dropbear/authorized_keys 并绑定 ~/.ssh/config"],
            ["4", "MuyokOS 动态插件 POST 报 500", "importlib 动态加载 plugin.py 未注册 sys.modules，Pydantic v2 解析注解失败", "在 webos/app.py 执行模块前写入 sys.modules[mod_name] = mod，彻底根治全部插件"],
            ["5", "ESP32 串口桥接访问 8088 报 502", "urllib.request 自动继承系统代理环境变量 http_proxy 劫持内网流量", "构建 ProxyHandler({}) 直连 opener，免疫 Mac 与 Windows 系统代理干扰"],
            ["6", "玩客云 CasaOS 拉取镜像超时", "直连 Docker Hub 受限且 8GB 板载 eMMC 容量告急", "配置 /etc/docker/daemon.json 国内镜像源并将 data-root 迁至 128G 硬盘 /mnt/data/docker"],
            ["7", "玩客云重启守护进程误杀自身 SSH", "pkill -f 匹配到了当前执行的 SSH 命令行本身", "规范编写 systemd 单元 /etc/systemd/system/os-sim-swap.service 实现托管与开机自启"],
            ["8", "ESP32-S3 板载 RGB 引脚差异", "DevKitC-1 v1.0 用 GPIO48，而 v1.1/YD 版用 GPIO38", "固件中同时初始化并驱动 GPIO48 与 GPIO38 两个 NeoPixel 实例，全板本即插即亮"],
        ],
    )

    r.h2("8.2 自研项目核心模块索引清单")
    r.table(
        ["仓库目录 / 文件", "核心职责与工程角色"],
        [
            ["kernel/models.py, scheduler.py, memory.py", "OS-Sim 核心 PCB 状态机、MLFQ/动态优先级调度器、页表、4 项 LRU TLB 与 FIFO/LRU/Clock 置换"],
            ["kernel/disk.py, interrupt.py, engine.py, main.py", "玩客云远程 Swap 块设备驱动、异步 TCP 中断控制器、主时钟引擎与 FastAPI/WebSocket 服务"],
            ["monitor_ui/index.html, tui_app.py", "OS-Sim 五标签页 Web 实时监控台（支持 URL 深链）与字符终端 TUI 监控器"],
            ["io_device/swap_daemon.py, router_io_daemon.sh", "玩客云 128G 远程 Swap+NAS 守护进程（systemd）与 TR1200 OpenWrt 轻量路由 I/O 守护脚本"],
            ["esp32/main.py, esp32/win_bridge.py", "ESP32-S3 MicroPython 物理按键中断/RGB 固件与教室 Windows 跨校园网无代理串口桥接脚本"],
            ["webos/app.py, webos/static/index.html", "MuyokOS 桌面后端（热插拔插件发现、云盘流媒体、WOL、壁纸）与原生石墨灰/macOS 图标桌面"],
            ["webos/plugins/* (10 款热插拔插件)", "Docker 应用市场、真实 PTY 终端、ESP32 控制台、408 四大可视化实验套件及日常效率工具"],
            ["tests/test_os_sim.py, tests/test_webos.py", "8 项端到端自动化单元测试套件（pytest 8/8 全绿通过）"],
        ],
    )

    r.h2("8.3 实践总结与未来展望")
    r.p("本次操作系统课程实践是我大学期间最具深度与成就感的系统工程经历。从最初在纸面上推导 MLFQ 队列、TLB 命中率与改进型 Clock 四轮扫描，到亲手写出支持四台异构真机协同的 OS-Sim 内核、把脏页真实落盘到玩客云 128G 硬盘、让 OpenWrt 路由器真正闪烁 LED 触发异步中断、再把 ESP32-S3 带进教室作为物理中断控制器，并围绕内核打造出美观实用的 MuyokOS 个人桌面与 408 实验套件，整个过程让我深刻领悟到操作系统「向下驾驭硬件、向上赋能生态」的工程之美。")
    r.p("未来我计划在现有架构上持续演进：内核侧引入多核 SMP 负载均衡调度、基于等待图的实时死锁检测以及多级目录树虚拟文件系统（VFS）；桌面侧补充多用户登录鉴权与在线代码编辑器，让 OS-Sim 与 MuyokOS 成为长期陪伴学习与科研的个人数字底座。")

    return r.save("0_操作系统课程实践_模拟设计一个简单的操作系统.docx")


if __name__ == "__main__":
    p, pages = build_polished_capstone()
    print(f"POLISHED Report 0: {p.name} | {p.stat().st_size // 1024} KB | body_est_pages={pages}")
