#!/usr/bin/env python3
"""可移植构建与质检脚本：生成极简纯黑白风格的工作汇报与实验报告（PDF + Word）。"""

from __future__ import annotations

import argparse
import importlib.util
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

import fitz
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

TEMPLATES_DIR = Path(__file__).resolve().parent
REPO_ROOT = TEMPLATES_DIR.parent

CONTENT_WIDTH_DXA = 9411  # A4(210mm) - 2*22mm = 166mm ≈ 9411 DXA
BLACK = RGBColor(0, 0, 0)


# ---------------------------------------------------------------------------
# 1. XeLaTeX 双遍编译与日志/PDF 色彩页数核检
# ---------------------------------------------------------------------------


def verify_grayscale_pixmap(pix: fitz.Pixmap, label: str) -> None:
    """检查渲染位图是否严格满足纯黑白/灰度（所有像素 R == G == B）。"""
    if pix.n < 3:
        return
    data = pix.samples
    step = pix.n
    if data[0::step] != data[1::step] or data[1::step] != data[2::step]:
        raise RuntimeError(f"[{label}] 检测到非黑白灰度像素！")


def compile_latex_pdf(tex_name: str, out_pdf: Path) -> Path:
    """对指定 .tex 执行双遍 xelatex 编译、零告警扫描与纯黑白验证，并清理编译残留。"""
    cmd = ["xelatex", "-interaction=nonstopmode", "-halt-on-error", tex_name]
    base = Path(tex_name).stem
    generated = [
        TEMPLATES_DIR / f"{base}{ext}"
        for ext in (".pdf", ".aux", ".log", ".out", ".toc", ".fls", ".fdb_latexmk")
    ]
    try:
        for pass_num in (1, 2):
            res = subprocess.run(
                cmd,
                cwd=TEMPLATES_DIR,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=120,
            )
            if res.returncode != 0:
                tail = "\n".join((res.stdout + "\n" + res.stderr).splitlines()[-40:])
                raise RuntimeError(f"[{tex_name}] 第 {pass_num} 遍编译失败:\n{tail}")

        src_pdf = TEMPLATES_DIR / f"{base}.pdf"
        out_pdf.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src_pdf, out_pdf)

        log_path = TEMPLATES_DIR / f"{base}.log"
        warnings: list[str] = []
        if log_path.exists():
            for line in log_path.read_text(encoding="utf-8", errors="replace").splitlines():
                if any(
                    key in line
                    for key in ("Overfull \\hbox", "Missing character:", "Undefined")
                ):
                    warnings.append(line.strip())
        if warnings:
            joined = "\n  ".join(warnings[:12])
            raise RuntimeError(f"[{tex_name}] 存在 {len(warnings)} 条编译告警:\n  {joined}")

        with fitz.open(out_pdf) as doc:
            if len(doc) != 2:
                raise RuntimeError(f"[{out_pdf.name}] 页数为 {len(doc)}，必须严格等于 2 页！")
            for idx, page in enumerate(doc, start=1):
                if "??" in page.get_text("text"):
                    raise RuntimeError(f"[{out_pdf.name}] 第 {idx} 页存在未解析 '??'！")
                pix = page.get_pixmap(dpi=140, colorspace=fitz.csRGB, alpha=False)
                verify_grayscale_pixmap(pix, f"{out_pdf.name}#p{idx}")

        print(f"[PASS] LaTeX PDF: {out_pdf.name} (2 pages, 0 warnings, 100% grayscale)")
        return out_pdf
    finally:
        for artifact in generated:
            if artifact.exists():
                artifact.unlink()


# ---------------------------------------------------------------------------
# 2. Word (python-docx + lxml + matplotlib) 公共底层构建器
# ---------------------------------------------------------------------------


def set_run_font(
    run,
    east_asia: str = "SimSun",
    ascii_font: str = "Times New Roman",
    size_pt: float = 10.5,
    bold: bool = False,
    subscript: bool = False,
) -> None:
    run.font.name = ascii_font
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.subscript = subscript
    run.font.color.rgb = BLACK
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), ascii_font)
    r_fonts.set(qn("w:hAnsi"), ascii_font)
    r_fonts.set(qn("w:eastAsia"), east_asia)
    r_fonts.set(qn("w:cs"), ascii_font)


def add_styled_run(
    para,
    text: str,
    east_asia: str = "SimSun",
    size_pt: float = 10.5,
    bold: bool = False,
    subscript: bool = False,
):
    run = para.add_run(text)
    set_run_font(
        run,
        east_asia=east_asia,
        size_pt=size_pt,
        bold=bold,
        subscript=subscript,
    )
    return run


def add_field_run(
    para, field_name: str, east_asia: str = "SimSun", size_pt: float = 9.0
) -> None:
    """向段落插入 Word 原生动态域（如 PAGE / NUMPAGES）。"""
    begin = parse_xml(f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="begin"/></w:r>')
    instr = parse_xml(
        f'<w:r {nsdecls("w")}><w:instrText xml:space="preserve"> {field_name} </w:instrText></w:r>'
    )
    sep = parse_xml(f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="separate"/></w:r>')
    val = parse_xml(f'<w:r {nsdecls("w")}><w:t>1</w:t></w:r>')
    end = parse_xml(f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="end"/></w:r>')
    for elem in (begin, instr, sep, val, end):
        r_pr = OxmlElement("w:rPr")
        r_fonts = OxmlElement("w:rFonts")
        r_fonts.set(qn("w:ascii"), "Times New Roman")
        r_fonts.set(qn("w:hAnsi"), "Times New Roman")
        r_fonts.set(qn("w:eastAsia"), east_asia)
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(int(size_pt * 2)))
        sz_cs = OxmlElement("w:szCs")
        sz_cs.set(qn("w:val"), str(int(size_pt * 2)))
        color = OxmlElement("w:color")
        color.set(qn("w:val"), "000000")
        r_pr.append(r_fonts)
        r_pr.append(sz)
        r_pr.append(sz_cs)
        r_pr.append(color)
        elem.insert(0, r_pr)
        para._p.append(elem)


def create_formal_bw_doc(footer_label: str) -> Document:
    """初始化 A4、四边 2.2cm、宋体/Times New Roman、纯净页脚的文档骨架。"""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.2)
    sec.left_margin = Cm(2.2)
    sec.right_margin = Cm(2.2)
    sec.header_distance = Cm(1.2)
    sec.footer_distance = Cm(1.2)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = BLACK
    r_pr = normal._element.get_or_add_rPr()
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Times New Roman")
    r_fonts.set(qn("w:hAnsi"), "Times New Roman")
    r_fonts.set(qn("w:eastAsia"), "SimSun")
    r_pr.insert(0, r_fonts)

    sec.header.paragraphs[0].text = ""
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.space_after = Pt(0)
    add_styled_run(fp, f"{footer_label}    第 ", east_asia="SimSun", size_pt=9.0)
    add_field_run(fp, "PAGE", size_pt=9.0)
    add_styled_run(fp, " 页（共 ", east_asia="SimSun", size_pt=9.0)
    add_field_run(fp, "NUMPAGES", size_pt=9.0)
    add_styled_run(fp, " 页）", east_asia="SimSun", size_pt=9.0)
    return doc


def add_header_block(
    doc: Document, sub_title: str, main_title: str, meta_prefix: str, meta_suffix: str
) -> None:
    p1 = doc.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(5)
    p1.paragraph_format.line_spacing = 1.2
    add_styled_run(p1, sub_title, east_asia="SimHei", size_pt=15.0, bold=True)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(5)
    p2.paragraph_format.line_spacing = 1.2
    add_styled_run(p2, main_title, east_asia="SimHei", size_pt=20.0, bold=True)

    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3.paragraph_format.space_before = Pt(0)
    p3.paragraph_format.space_after = Pt(6)
    p3.paragraph_format.line_spacing = 1.25
    add_styled_run(p3, meta_prefix, east_asia="SimSun", size_pt=10.5)
    add_field_run(p3, "NUMPAGES", size_pt=10.5)
    add_styled_run(p3, meta_suffix, east_asia="SimSun", size_pt=10.5)


def add_section_heading(doc: Document, title: str, lead: str = "") -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.line_spacing = 1.32
    p.paragraph_format.keep_with_next = True
    add_styled_run(p, title, east_asia="SimHei", size_pt=12.0, bold=True)
    if lead:
        add_styled_run(p, f"：{lead}", east_asia="SimSun", size_pt=10.5)


def add_body_p(
    doc: Document,
    segments: list[tuple[str, str, bool] | tuple[str, str, bool, bool]],
    indent: bool = True,
    space_before: float = 0.0,
    space_after: float = 2.0,
    line_spacing: float = 1.32,
):
    """按片段列表添加正文段落，每项为 (文本, 字体, 是否加粗[, 是否下标])。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if indent:
        p.paragraph_format.first_line_indent = Pt(21)
    for seg in segments:
        text, font_cn, bold = seg[0], seg[1], seg[2]
        sub = seg[3] if len(seg) > 3 else False
        add_styled_run(p, text, east_asia=font_cn, size_pt=10.5, bold=bold, subscript=sub)
    return p


def set_cell_borders(cell, **edges: tuple[str, int, str]) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = tc_pr.find(qn("w:tcBorders"))
    if tc_borders is not None:
        tc_pr.remove(tc_borders)
    tc_borders = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        val, sz, color = edges.get(side, ("none", 0, "auto"))
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        if val != "none":
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)
        tc_borders.append(el)
    tc_pr.append(tc_borders)


def set_cell_margins(cell, top_dxa: int = 45, bottom_dxa: int = 45, lr_dxa: int = 85) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.find(qn("w:tcMar"))
    if tc_mar is not None:
        tc_pr.remove(tc_mar)
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top_dxa), ("bottom", bottom_dxa), ("left", lr_dxa), ("right", lr_dxa)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        tc_mar.append(el)
    tc_pr.append(tc_mar)


def set_cell_shading_white(cell) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is not None:
        tc_pr.remove(shd)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "FFFFFF")
    tc_pr.append(shd)


def set_cell_valign_center(cell) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    valign = tc_pr.find(qn("w:vAlign"))
    if valign is not None:
        tc_pr.remove(valign)
    valign = OxmlElement("w:vAlign")
    valign.set(qn("w:val"), "center")
    tc_pr.append(valign)


def configure_table_grid(table, col_widths_dxa: list[int]) -> None:
    """设置表总宽、tblGrid 与固定 DXA 列宽。"""
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(sum(col_widths_dxa)))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_layout = tbl_pr.find(qn("w:tblLayout"))
    if tbl_layout is None:
        tbl_layout = OxmlElement("w:tblLayout")
        tbl_pr.append(tbl_layout)
    tbl_layout.set(qn("w:type"), "fixed")

    tbl_borders = tbl_pr.find(qn("w:tblBorders"))
    if tbl_borders is not None:
        tbl_pr.remove(tbl_borders)
    tbl_borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        tbl_borders.append(el)
    tbl_pr.append(tbl_borders)

    tbl_grid = table._tbl.tblGrid
    for old in list(tbl_grid):
        tbl_grid.remove(old)
    for w in col_widths_dxa:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w))
        tbl_grid.append(gc)


def populate_styled_table(
    doc: Document,
    caption: str,
    headers: list[str],
    rows: list[tuple[list[str], bool]],
    col_widths_dxa: list[int],
    alignments: list[WD_ALIGN_PARAGRAPH],
    three_line: bool,
) -> None:
    """写入纯黑白极简表（工作汇报为 0.5pt 全框细线，实验报告为标准三线表）。"""
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before = Pt(4)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    add_styled_run(cap, caption, east_asia="SimHei", size_pt=9.5, bold=True)

    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    configure_table_grid(table, col_widths_dxa)

    total_rows = 1 + len(rows)
    all_rows = [(headers, True, True)] + [(vals, emph, False) for vals, emph in rows]

    for r_idx, (cells_text, is_bold, is_header) in enumerate(all_rows):
        row_obj = table.rows[r_idx]
        tr_pr = row_obj._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))
        if is_header:
            tr_pr.append(OxmlElement("w:tblHeader"))

        for c_idx, val in enumerate(cells_text):
            cell = row_obj.cells[c_idx]
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(col_widths_dxa[c_idx]))
            tc_w.set(qn("w:type"), "dxa")

            set_cell_shading_white(cell)
            set_cell_margins(cell, top_dxa=38, bottom_dxa=38, lr_dxa=75)

            if three_line:
                edges: dict[str, tuple[str, int, str]] = {}
                if r_idx == 0:
                    edges["top"] = ("single", 12, "000000")
                    edges["bottom"] = ("single", 6, "000000")
                if r_idx == total_rows - 1:
                    edges["bottom"] = ("single", 12, "000000")
                set_cell_borders(cell, **edges)
            else:
                line = ("single", 4, "000000")
                set_cell_borders(cell, top=line, bottom=line, left=line, right=line)

            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if is_header else alignments[c_idx]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            add_styled_run(
                p,
                val,
                east_asia="SimHei" if is_header else "SimSun",
                size_pt=9.2,
                bold=(is_header or is_bold),
            )

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(2)
    sp.paragraph_format.line_spacing = 1.0
    add_styled_run(sp, "", size_pt=4.0)


def build_omml_formula_table(doc: Document, omath_inner_xml: str, eq_num: str) -> None:
    """用无边框三列隐形表居中呈现 Word 原生 OMML 公式并垂直居中对齐右侧编号。"""
    widths = [1100, 7211, 1100]
    table = doc.add_table(rows=1, cols=3)
    configure_table_grid(table, widths)
    row_obj = table.rows[0]
    row_obj._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))

    for c_idx in range(3):
        cell = row_obj.cells[c_idx]
        tc_pr = cell._tc.get_or_add_tcPr()
        tc_w = OxmlElement("w:tcW")
        tc_w.set(qn("w:w"), str(widths[c_idx]))
        tc_w.set(qn("w:type"), "dxa")
        tc_pr.append(tc_w)
        set_cell_borders(cell)
        set_cell_margins(cell, top_dxa=20, bottom_dxa=20, lr_dxa=20)
        set_cell_valign_center(cell)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        if c_idx == 1:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            omath_para = parse_xml(
                f'<m:oMathPara {nsdecls("m", "w")}>'
                f"<m:oMath>{omath_inner_xml}</m:oMath>"
                f"</m:oMathPara>"
            )
            p._p.append(omath_para)
        elif c_idx == 2:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            add_styled_run(p, eq_num, east_asia="SimSun", size_pt=10.5)


def omml_r(text: str, roman: bool = False) -> str:
    sty = '<m:rPr><m:sty m:val="p"/></m:rPr>' if roman else ""
    return (
        f'<m:r>{sty}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>'
        f'<w:sz w:val="21"/><w:szCs w:val="21"/><w:color w:val="000000"/></w:rPr>'
        f"<m:t>{text}</m:t></m:r>"
    )


def omml_sub(base_xml: str, sub_xml: str) -> str:
    return f"<m:sSub><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub></m:sSub>"


def omml_frac(num_xml: str, den_xml: str) -> str:
    return f"<m:f><m:num>{num_xml}</m:num><m:den>{den_xml}</m:den></m:f>"


def omml_nary_sum(sub_xml: str, sup_xml: str, expr_xml: str) -> str:
    return (
        '<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/>'
        "</m:naryPr>"
        f"<m:sub>{sub_xml}</m:sub><m:sup>{sup_xml}</m:sup><m:e>{expr_xml}</m:e></m:nary>"
    )


def build_lab_chart_png(out_png: Path) -> None:
    """生成 300 DPI 纯黑白实验对比折线图（与 TikZ 版同口径同数据）。"""
    plt.rcParams["font.sans-serif"] = ["SimSun", "Times New Roman"]
    plt.rcParams["axes.unicode_minus"] = False

    x = [0, 1, 2, 3]
    x_labels = [
        "256 tok\n（14.2 ms）",
        "512 tok\n（18.6 ms）",
        "768 tok\n（24.8 ms）",
        "1024 tok\n（33.5 ms）",
    ]
    recall = [81.4, 88.9, 89.3, 86.1]
    mrr100 = [68.4, 75.2, 73.1, 69.5]

    fig, ax = plt.subplots(figsize=(6.1, 2.35), dpi=300)
    fig.patch.set_facecolor("#FFFFFF")
    ax.set_facecolor("#FFFFFF")

    ax.plot(
        x,
        recall,
        color="#000000",
        linewidth=1.7,
        marker="o",
        markersize=5.2,
        markerfacecolor="#000000",
        markeredgecolor="#000000",
        label="Recall@5 (%)",
        zorder=4,
    )
    ax.plot(
        x,
        mrr100,
        color="#000000",
        linewidth=1.3,
        linestyle="--",
        marker="s",
        markersize=5.0,
        markerfacecolor="#FFFFFF",
        markeredgecolor="#000000",
        markeredgewidth=1.2,
        label="MRR@10 × 100",
        zorder=4,
    )

    for xi, r_val, m_val in zip(x, recall, mrr100):
        ax.annotate(
            f"{r_val:.1f}%",
            (xi, r_val),
            textcoords="offset points",
            xytext=(0, 6),
            ha="center",
            fontsize=8.5,
            fontweight="bold" if xi == 1 else "normal",
            color="#000000",
        )
        ax.annotate(
            f"{m_val:.1f}",
            (xi, m_val),
            textcoords="offset points",
            xytext=(0, 6),
            ha="center",
            fontsize=8.2,
            color="#000000",
        )

    ax.set_ylim(64, 96)
    ax.set_xlim(-0.4, 3.4)
    ax.set_yticks([65, 75, 85, 95])
    ax.set_yticklabels(["65%", "75%", "85%", "95%"], fontsize=8.5, color="#000000")
    ax.set_xticks(x)
    ax.set_xticklabels(x_labels, fontsize=8.5, color="#000000")
    ax.yaxis.grid(True, linestyle="--", linewidth=0.5, color="#B8B8B8", zorder=1)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#000000")
    ax.spines["left"].set_linewidth(0.9)
    ax.spines["bottom"].set_color("#000000")
    ax.spines["bottom"].set_linewidth(0.9)
    ax.tick_params(colors="#000000", width=0.8)

    leg = ax.legend(
        loc="upper right",
        frameon=True,
        facecolor="#FFFFFF",
        edgecolor="#000000",
        fontsize=8.2,
    )
    leg.get_frame().set_linewidth(0.6)

    plt.tight_layout(pad=0.35)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_png, dpi=300, facecolor="#FFFFFF")
    plt.close(fig)


# ---------------------------------------------------------------------------
# 3. 两份 Word 文档组装与清理
# ---------------------------------------------------------------------------


def clean_docx_zip_dirs(docx_path: Path) -> None:
    """移除 ZIP 内的空目录条目，确保跨平台 Office/云协作兼容打开。"""
    tmp_path = docx_path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(
        tmp_path, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            if not item.filename.endswith("/"):
                zout.writestr(item, zin.read(item.filename))
    tmp_path.replace(docx_path)


def generate_work_report_docx(out_docx: Path) -> None:
    doc = create_formal_bw_doc("工作汇报")
    add_header_block(
        doc,
        "基础平台部    专项汇报（TECH-RPT-2026-Q3-014）",
        "图像检索服务性能优化阶段汇报",
        "本汇报共 ",
        " 页，汇报人：林哲（基础架构与检索组），2026 年 10 月 15 日。",
    )
    add_body_p(
        doc,
        [
            ("核心结论：", "SimHei", True),
            (
                "2026 年 9 月 12 日至 10 月 10 日，检索组完成了商品图检索集群的向量量化与索引分片重构。"
                "在 10 月 9 日晚高峰 4 小时双倍流量回放压测中，P99 响应延迟由 184 ms 降至 76 ms（降幅 58.7%），"
                "单卡 A10 极限吞吐由 210 QPS 升至 345 QPS，显存峰值占用下降 18.2%。"
                "目前还剩冷启动抖动与纯文本截图召回偏低两个问题，需运维组于本周五（10 月 18 日）前协调下发 2 台灰度节点配合验证。",
                "SimSun",
                False,
            ),
        ],
        indent=False,
        space_after=4,
    )

    add_section_heading(
        doc, "一、优化实施内容", "本阶段围绕内存碎片治理、分片调度与重排并发共完成四项改造，不涉及底层模型权重重新训练。"
    )
    add_body_p(
        doc,
        [
            ("1. ", "Times New Roman", True),
            (
                "将全量 4,800 万条商品主图特征由 FP32 迁移至 SQ8 标量量化，并在 GPU 侧改用预分配连续内存池。"
                "改造前每次批处理拼接都会触发临时显存反复申请，单卡峰值常年在 19.8 GB 徘徊；切换连续池后，单卡显存峰值降到 16.2 GB，可为峰值请求预留约 7.8 GB 安全缓冲。",
                "SimSun",
                False,
            ),
        ],
    )
    add_body_p(
        doc,
        [
            ("2. ", "Times New Roman", True),
            (
                "将原有 32 个粗粒度索引分片合并为 8 个负载均衡分片，并拆开粗排与精排线程池，增加单次请求 120 ms 超时熔断机制。"
                "合并后单分片平均扫描耗时方差下降，晚高峰 P99 延迟从 184 ms 压低至 76 ms，请求超时报错率由 0.42% 降到 0.03%。",
                "SimSun",
                False,
            ),
        ],
    )
    add_body_p(
        doc,
        [
            ("3. ", "Times New Roman", True),
            (
                "重写 Top-100 精排阶段的特征解压缩算子，由逐条串行解包改为批内 CUDA 并行展开。"
                "单卡 A10 吞吐从 210 QPS 提升到 345 QPS，已高于双十一峰值预估基线（300 QPS）。",
                "SimSun",
                False,
            ),
        ],
    )
    add_body_p(
        doc,
        [
            ("4. ", "Times New Roman", True),
            (
                "于 10 月 9 日完成连续 4 小时晚高峰双倍流量回放演练。回放期间 CPU 负载稳定在 54% 以内，未发生 OOM 重启或单分片雪崩；"
                "业务侧抽检前 10 位商品主图点击命中率波动在 -0.2% 以内，处于正常统计误差区间。",
                "SimSun",
                False,
            ),
        ],
    )

    add_section_heading(
        doc,
        "二、压测指标与资源对照",
        "表 1 与表 2 汇总了三个候选版本在同一回放流量集下的实测性能与单机承载对比（测试硬件均为单卡 NVIDIA A10 24GB）。",
    )
    populate_styled_table(
        doc,
        "表 1    图像检索服务三阶段版本双倍回放压测指标对比",
        ["版本与配置", "P99 延迟", "单卡 QPS", "显存峰值", "Top-1 召回", "超时率"],
        [
            (["v2.4（FP32 基线）", "184 ms", "210", "19.8 GB", "94.6%", "0.42%"], False),
            (
                [
                    "v2.5-rc1（SQ8 压缩）",
                    "112 ms (-39.1%)",
                    "268 (+27.6%)",
                    "16.4 GB (-17.2%)",
                    "94.3%",
                    "0.11%",
                ],
                False,
            ),
            (
                [
                    "v2.5-rc3（SQ8+池化）",
                    "76 ms (-58.7%)",
                    "345 (+64.3%)",
                    "16.2 GB (-18.2%)",
                    "94.4%",
                    "0.03%",
                ],
                True,
            ),
        ],
        [2711, 1550, 1450, 1600, 1150, 950],
        [
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
        ],
        three_line=False,
    )
    populate_styled_table(
        doc,
        "表 2    集群资源占用与单机冗余核算（按峰值 4,200 QPS 测算）",
        ["部署方案", "需用卡数", "单卡负载率", "预留冗余", "资源回收说明"],
        [
            (["旧版全量（v2.4）", "24 张", "83.3%", "16.7%", "需常备 4 张热备卡应对突发抖动"], False),
            (["新版全量（v2.5-rc3）", "18 张", "67.6%", "32.4%", "全量切换后可释放 6 张闲置 A10 卡"], False),
        ],
        [2311, 1150, 1300, 1250, 3400],
        [
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.LEFT,
        ],
        three_line=False,
    )

    doc.add_page_break()

    add_section_heading(
        doc, "三、遗留问题与处置方案", "上线前复盘确认以下两项问题尚未从架构层根治，已制定短期规避方案并列入下月迭代。"
    )
    add_body_p(doc, [("1. ", "Times New Roman", True), ("服务冷启动阶段偶发延迟尖刺。", "SimSun", False)])
    add_body_p(
        doc,
        [
            ("【现象】", "SimHei", False),
            ("进程重启或新节点扩容后前 3 分钟，P99 延迟最高冲高至 240 ms，随后回落至 78 ms 左右，持续时间内伴随少量 120 ms 熔断告警。", "SimSun", False),
        ],
    )
    add_body_p(
        doc,
        [
            ("【根因】", "SimHei", False),
            ("排查内核 I/O 统计确认，进程启动时按需映射 IVF 倒排表文件，首波用户请求集中触发缺页中断与磁盘随机读取，阻塞了粗排工作线程。", "SimSun", False),
        ],
    )
    add_body_p(
        doc,
        [
            ("【措施】", "SimHei", False),
            ("已在启动脚本中加入自动预热环节：节点注册进网关摘流池前，强制本地回放 2,000 条高频 query 完成页缓存预载，实测预热耗时约 42 秒，预热结束后接入流量即可稳定在 80 ms 以内。", "SimSun", False),
        ],
    )

    add_body_p(doc, [("2. ", "Times New Roman", True), ("长尾纯文本说明书截图召回轻度下降。", "SimSun", False)], space_before=3)
    add_body_p(
        doc,
        [
            ("【现象】", "SimHei", False),
            ("离线评测显示整体 Top-1 召回仅波动 -0.2%，但占比约 3% 的白底黑字说明书、价目表截图类目，Top-5 召回单独下降了 1.4%。", "SimSun", False),
        ],
    )
    add_body_p(
        doc,
        [
            ("【根因】", "SimHei", False),
            ("SQ8 标量量化对高对比度文字边缘特征进行了线性区间截断，降低了相似版式纯文本图片的向量区分度。", "SimSun", False),
        ],
    )
    add_body_p(
        doc,
        [
            ("【措施】", "SimHei", False),
            ("短期在业务网关增加前置判定：对 OCR 文本框覆盖面积大于 65% 的查询图保留直连文本辅检分支，避免纯视觉召回漏单；长期计划在下月为文字密集类目切出独立的 FP16 轻量小索引（约占总特征体积 4%）。", "SimSun", False),
        ],
    )

    add_section_heading(
        doc, "四、上线排期与回滚预案", "请运维组配合提供 2 台 A10 灰度节点，按表 3 时间表推进切流与下线旧备机。"
    )
    populate_styled_table(
        doc,
        "表 3    十月下旬灰度验证与全量切换工作排期",
        ["时间节点", "具体事项与验收口径", "协同责任人"],
        [
            (["10 月 18 日（周五）", "完成 2 台灰度节点部署与预热脚本联动，观察 48 小时晚高峰 P99 与超时率。", "运维组供机、林哲发布"], False),
            (["10 月 23 日（周三）", "切换 20% 线上真实流量，连续 3 日复核说明书截图点击率与网关兜底命中数。", "检索组与商品搜索组"], False),
            (["10 月 28 日（周一）", "全量切换至 v2.5-rc3，静默观察 24 小时无异常后下线 6 张旧版 FP32 备机。", "检索组、容量组会签"], False),
        ],
        [1950, 5261, 2200],
        [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        three_line=False,
    )

    add_body_p(
        doc,
        [
            ("自动回滚条件：", "SimHei", True),
            ("灰度或全量切流期间，只要触发以下任一指标并持续 3 分钟以上，监控脚本将自动摘除 v2.5-rc3 并切回 v2.4 备机池：", "SimSun", False),
        ],
        indent=False,
        space_after=2,
    )
    for idx, cond in enumerate(
        [
            "服务 P99 响应延迟连续 3 分钟超过 120 ms，或单卡触发 OOM 重启；",
            "全链路接口超时报错率超过 0.20%（对比基线阈值为 0.42%）；",
            "网关分流后商品主图首位点击率较前一周同期基线下降超过 0.5%。",
        ],
        start=1,
    ):
        p = add_body_p(
            doc,
            [(f"{idx}. ", "Times New Roman", False), (cond, "SimSun", False)],
            indent=False,
            space_after=1.5,
        )
        p.paragraph_format.left_indent = Pt(22)
        p.paragraph_format.first_line_indent = Pt(-13)

    sign = doc.add_paragraph()
    sign.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    sign.paragraph_format.space_before = Pt(8)
    sign.paragraph_format.space_after = Pt(0)
    sign.paragraph_format.line_spacing = 1.32
    add_styled_run(sign, "基础平台部 · 视觉检索专项组", east_asia="SimSun", size_pt=10.5)
    sign2 = doc.add_paragraph()
    sign2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    sign2.paragraph_format.space_before = Pt(0)
    sign2.paragraph_format.space_after = Pt(0)
    sign2.paragraph_format.line_spacing = 1.32
    add_styled_run(sign2, "2026 年 10 月 15 日", east_asia="SimSun", size_pt=10.5)

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_docx)
    clean_docx_zip_dirs(out_docx)


def generate_lab_report_docx(out_docx: Path, chart_png: Path) -> None:
    doc = create_formal_bw_doc("实验报告")
    add_header_block(
        doc,
        "基础架构与检索组    离线评测报告（EXP-2026-1008）",
        "中文长文档分块长度实验报告",
        "本报告共 ",
        " 页，实验人：林哲，2026 年 10 月 12 日。",
    )

    p_note = doc.add_paragraph()
    p_note.paragraph_format.space_before = Pt(0)
    p_note.paragraph_format.space_after = Pt(2)
    p_note.paragraph_format.keep_with_next = True
    add_styled_run(p_note, "实验说明：", east_asia="SimHei", size_pt=10.5, bold=True)

    notes = [
        ("软硬件环境：", "Python 3.11、Faiss 1.8.0（IndexFlatIP）、BGE-M3 稠密向量（1024 维）、单卡 NVIDIA A10（24GB 显存）。"),
        ("评测数据集：", "抽取内部 1,240 篇中文技术文档（制度规范 420 篇、接口文档 480 篇、故障复盘 340 篇），人工标注 1,860 组“问题—唯一答案段落”评测对。"),
        ("核心结论：", "在固定 15% 切片重叠率条件下，512 token 在召回率、首位排序与检索耗时之间取得最优折中（Recall@5 = 88.9%，MRR@10 = 0.752，平均耗时 18.6 ms）。"),
    ]
    for idx, (lbl, txt) in enumerate(notes, start=1):
        p = add_body_p(
            doc,
            [(f"{idx}. ", "Times New Roman", False), (lbl, "SimSun", True), (txt, "SimSun", False)],
            indent=False,
            space_after=1.5,
        )
        p.paragraph_format.left_indent = Pt(22)
        p.paragraph_format.first_line_indent = Pt(-13)

    add_section_heading(
        doc, "一、实验目的与待验证假设", "现有知识库检索系统统一按 512 token 切分文本，需实测长短窗口对跨段落召回的实际影响。"
    )
    add_body_p(
        doc,
        [
            (
                "线上运维手册与设计规范的平均篇幅超过 6,400 字，包含大量连续配置片段与参数说明。"
                "近期用户反馈部分接口参数问题无法在首位命中完整说明，怀疑固定 512 token 切分截断了跨段落语义。"
                "本实验在同一评测集上对比 256、512、768 与 1024 token 四种切片窗口（统一保留 15% 相邻重叠窗口），"
                "重点检验两项假设：一是放大窗口至 768 或 1024 token 能否持续提高 Top-5 召回率；二是过长切片是否会稀释单段向量表征并拉低首位排序精度。",
                "SimSun",
                False,
            )
        ],
    )

    add_section_heading(doc, "二、实验设计与评价指标", "除切片长度外，向量模型、索引类型与检索并发条件全部保持一致。")
    add_body_p(
        doc,
        [
            ("1. ", "Times New Roman", True),
            (
                "样本筛选与标注口径。从线上知识库按业务模块分层抽样 1,240 篇已归档中文文档，剔除纯扫描件及跨两页以上的超长合并单元格表格，"
                "由 3 名研发工程师交叉标注 1,860 个真实工单问题及其唯一对应的完整答案段落（每段平均长度约 380 字）。",
                "SimSun",
                False,
            ),
        ],
    )
    add_body_p(
        doc,
        [
            ("2. ", "Times New Roman", True),
            (
                "固定实验变量。四组实验均采用 BGE-M3 单路稠密向量检索，不开启 BM25 稀疏分支、重排模型（Reranker）及查询改写，"
                "检索索引使用 Faiss IndexFlatIP 精确内积匹配（Top-K=10），单并发顺序执行测量耗时，排除批量并发队列排队干扰。",
                "SimSun",
                False,
            ),
        ],
    )
    add_body_p(
        doc,
        [
            ("3. ", "Times New Roman", True),
            (
                "核心评价指标。当答案段落与召回文本块的字符交并比（IoU）大于或等于 0.65 时判定为命中。"
                "定义 Top-5 召回率 Recall@5 与前 10 名平均倒数排名 MRR@10 如下：",
                "SimSun",
                False,
            ),
        ],
    )

    eq1_xml = (
        omml_r("Recall@5 = ", roman=True)
        + omml_frac(omml_r("1"), omml_r("N"))
        + omml_nary_sum(
            omml_r("i=1"),
            omml_r("N"),
            omml_r("I(", roman=True)
            + omml_sub(omml_r("rank", roman=True), omml_r("i"))
            + omml_r(" ≤ 5)"),
        )
    )
    eq2_xml = (
        omml_r("MRR@10 = ", roman=True)
        + omml_frac(omml_r("1"), omml_r("N"))
        + omml_nary_sum(
            omml_r("i=1"),
            omml_r("N"),
            omml_frac(
                omml_r("I(", roman=True)
                + omml_sub(omml_r("rank", roman=True), omml_r("i"))
                + omml_r(" ≤ 10)"),
                omml_sub(omml_r("rank", roman=True), omml_r("i")),
            ),
        )
    )
    build_omml_formula_table(doc, eq1_xml, "(1)")
    build_omml_formula_table(doc, eq2_xml, "(2)")

    add_body_p(
        doc,
        [
            ("其中 ", "SimSun", False),
            ("N = 1,860", "Times New Roman", False),
            (" 为评测问题总数，", "SimSun", False),
            ("rank", "Times New Roman", False),
            ("i", "Times New Roman", False, True),
            (" 表示第 ", "SimSun", False),
            ("i", "Times New Roman", False),
            (" 个问题首个命中的切片名次，", "SimSun", False),
            ("I(·)", "Times New Roman", False),
            (" 为示性函数。", "SimSun", False),
        ],
        indent=False,
        space_before=2,
        space_after=2,
    )

    doc.add_page_break()

    add_section_heading(
        doc, "三、实验结果与趋势对比", "表 1 与图 1 汇总了四组切片窗口下的召回率、排序质量、平均耗时与索引总分块数。"
    )
    populate_styled_table(
        doc,
        "表 1    四种分块窗口长度（重叠率 15%）在内部评测集上的检索表现",
        ["分块窗口（步长）", "Recall@5", "MRR@10", "平均耗时", "索引总分块数"],
        [
            (["256 token（步长 218）", "81.4%", "0.684", "14.2 ms", "41,860"], False),
            (["512 token（步长 435）", "88.9%", "0.752", "18.6 ms", "21,410"], True),
            (["768 token（步长 653）", "89.3%", "0.731", "24.8 ms", "14,520"], False),
            (["1024 token（步长 870）", "86.1%", "0.695", "33.5 ms", "10,980"], False),
        ],
        [3311, 1500, 1450, 1550, 1600],
        [
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
        ],
        three_line=True,
    )

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(2)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(chart_png), width=Cm(14.0))

    p_figcap = doc.add_paragraph()
    p_figcap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_figcap.paragraph_format.space_before = Pt(0)
    p_figcap.paragraph_format.space_after = Pt(4)
    add_styled_run(
        p_figcap,
        "图 1    不同分块窗口下的 Recall@5（实线）与 MRR@10×100（虚线）变化趋势",
        east_asia="SimSun",
        size_pt=9.2,
    )

    add_section_heading(doc, "四、误差归因、局限与落地建议", "依据上述数据与抽样人工复核结果，得出四点分析结论。")
    add_body_p(
        doc,
        [
            ("【最优窗口判定】", "SimHei", False),
            (
                "由表 1 可见，将切片长度从 256 token 增至 512 token 后，Recall@5 提高 7.5 个百分点，MRR@10 升至全组最高的 0.752，"
                "同时索引总块数几乎减半，单次检索耗时仅增加 4.4 ms。相比之下，768 token 的 Recall@5 仅微增 0.4 个百分点，"
                "MRR@10 却下降 0.021，平均耗时反而攀升 33.3%（从 18.6 ms 增至 24.8 ms），整体收益不足以抵消延时与排序成本。",
                "SimSun",
                False,
            ),
        ],
    )
    add_body_p(
        doc,
        [
            ("【长窗口回落原因】", "SimHei", False),
            (
                "人工抽查 1024 token 组未命中样本发现，单个长块中常常同时混入 2 至 3 个主题不相关的子章节。"
                "单向量池化后语义重心被无关段落拉偏，余弦相似度下降，导致原本可直接排在首位的答案段落跌出前五，两个指标同步回落。",
                "SimSun",
                False,
            ),
        ],
    )
    add_body_p(
        doc,
        [
            ("【实验局限】", "SimHei", False),
            (
                "本次测试集已事先剔除跨两页以上的超长合并单元格表格，且未叠加交叉编码器重排模块。"
                "对于大型参数表跨页断裂问题，单纯拉长 token 窗口仍会丢失上下文表头，不能靠改大切片解决。",
                "SimSun",
                False,
            ),
        ],
    )
    add_body_p(
        doc,
        [
            ("【落地建议】", "SimHei", False),
            (
                "生产环境维持默认 512 token（15% 重叠）切分方案不变，无需盲目调大窗口；"
                "下周针对含大表格的制度规范文档单独立项，测试“表格独立解析并附带上一级章节标题”的预处理规则。",
                "SimSun",
                False,
            ),
        ],
    )

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_docx)
    clean_docx_zip_dirs(out_docx)


# ---------------------------------------------------------------------------
# 4. 本机 Microsoft Word COM 真实导出 PDF 并核验页数、页码域与纯黑白像素
# ---------------------------------------------------------------------------


def verify_docx(docx_path: Path, temp_dir: Path, required_pages: int = 2) -> None:
    with zipfile.ZipFile(docx_path, "r") as zf:
        bad_dirs = [n for n in zf.namelist() if n.endswith("/")]
        if bad_dirs:
            raise RuntimeError(f"[{docx_path.name}] ZIP 中包含多余目录条目: {bad_dirs}")

    if sys.platform != "win32" or importlib.util.find_spec("win32com.client") is None:
        print(f"[SKIP] Word COM 渲染校验已跳过（非 Windows 或未安装 pywin32）: {docx_path.name}")
        return

    import win32com.client

    pdf_out = temp_dir / f"{docx_path.stem}.word_verify.pdf"
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    doc = None
    try:
        doc = word.Documents.Open(str(docx_path.resolve()), ReadOnly=True)
        doc.Repaginate()
        doc.Fields.Update()
        for sec in doc.Sections:
            for footer in sec.Footers:
                footer.Range.Fields.Update()
        doc.ExportAsFixedFormat(
            OutputFileName=str(pdf_out),
            ExportFormat=17,
            OpenAfterExport=False,
            OptimizeFor=0,
            CreateBookmarks=0,
        )
    finally:
        if doc is not None:
            doc.Close(SaveChanges=False)
        word.Quit()

    with fitz.open(pdf_out) as pdf_doc:
        if len(pdf_doc) != required_pages:
            raise RuntimeError(
                f"[{docx_path.name}] Word 实测渲染页数为 {len(pdf_doc)}，必须严格等于 {required_pages} 页！"
            )
        for idx, page in enumerate(pdf_doc, start=1):
            text = page.get_text("text")
            expected_mark = f"第 {idx} 页（共 {required_pages} 页）"
            if expected_mark not in text:
                raise RuntimeError(
                    f"[{docx_path.name}] 第 {idx} 页页脚未正确渲染 '{expected_mark}'"
                )
            pix = page.get_pixmap(dpi=140, colorspace=fitz.csRGB, alpha=False)
            verify_grayscale_pixmap(pix, f"{docx_path.name}#p{idx}")

    print(
        f"[PASS] Word DOCX: {docx_path.name} ({required_pages} pages, dynamic fields OK, 100% grayscale)"
    )


def main() -> int:
    parser = argparse.ArgumentParser(description="生成并校验极简纯黑白工作汇报与实验报告成品")
    parser.add_argument(
        "--out",
        default=str(REPO_ROOT / "examples"),
        help="输出基准成品目录（默认：<repo>/examples）",
    )
    args = parser.parse_args()
    out_dir = Path(args.out).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="formal_bw_") as tmp:
        tmp_dir = Path(tmp)
        compile_latex_pdf("sample_work_report.tex", out_dir / "work-report-formal-bw.pdf")
        compile_latex_pdf("sample_lab_report.tex", out_dir / "lab-report-formal-bw.pdf")

        chart_png = tmp_dir / "lab_chart_bw.png"
        build_lab_chart_png(chart_png)

        work_docx = out_dir / "work-report-formal-bw.docx"
        lab_docx = out_dir / "lab-report-formal-bw.docx"
        generate_work_report_docx(work_docx)
        generate_lab_report_docx(lab_docx, chart_png)

        verify_docx(work_docx, tmp_dir, required_pages=2)
        verify_docx(lab_docx, tmp_dir, required_pages=2)

    print("ALL 4 BENCHMARK ARTIFACTS BUILT AND VERIFIED.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
