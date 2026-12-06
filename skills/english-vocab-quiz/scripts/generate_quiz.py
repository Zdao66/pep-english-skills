#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""通用高中英语单词默写小测生成器（纯黑白 · 外实内虚连续框 · 同系词合框 · 智能多页分页）。

输入 JSON 格式：
{
  "title": "选必二U1单词小测",
  "answer_title": "参考答案",
  "page1_count": null,   // 可省略或设为 null/0 启用按视觉行数的全自动分页；也可传正整数固定第1页题数
  "items": [
    {"pos": "adj.", "zh": "...", "en": "severe", "ans": "severe", "derivs": [["adv.", "严重地", "severely"]]}
  ]
}

输出：
  <out_dir>/<stem>.docx
  <out_dir>/<stem>.pdf（除非传入 --docx-only）
"""

import argparse
import html
import json
import subprocess
import tempfile
from pathlib import Path

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BLACK = RGBColor(0x00, 0x00, 0x00)
DARK_GRAY = RGBColor(0x33, 0x33, 0x33)

HEX_OUTER = "222222"
HEX_INNER_DASH = "777777"

FONT_EN = "Times New Roman"
FONT_CN_BODY = "宋体"
FONT_CN_HEAD = "黑体"

CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

# 智能分页每页视觉行上限（每行 11.0mm / 31pt；适配 Word 与 WPS 排版，绝不拆散同系多派生词）
MAX_ROWS_PAGE1 = 19
MAX_ROWS_NEXT = 20
MAX_ANS_ROWS_PAGE1 = 20   # 双栏 => 第1页最多 40 题
MAX_ANS_ROWS_NEXT = 22    # 双栏 => 后续每页最多 44 题


def load_spec(spec_path: Path) -> dict:
    data = json.loads(spec_path.read_text(encoding="utf-8"))
    items = data.get("items", [])
    if not items:
        raise ValueError("spec.json 中 items 不能为空")
    raw_p1 = data.get("page1_count")
    page1_count = int(raw_p1) if raw_p1 else None
    return {
        "title": data["title"],
        "answer_title": data.get("answer_title", "参考答案"),
        "page1_count": page1_count,
        "items": items,
    }


def item_visual_rows(item: dict) -> int:
    return max(1, len(item.get("derivs", [])))


def split_student_pages(items: list, page1_count: int | None = None) -> list[tuple[int, int]]:
    """按视觉行数将全部题目智能切成若干学生卷页面，永不拆散同一题的双/多派生词。"""
    n = len(items)
    if n == 0:
        return []

    pages: list[tuple[int, int]] = []
    start = 0

    if page1_count and page1_count > 0:
        end1 = min(page1_count, n)
        pages.append((0, end1))
        start = end1

    while start < n:
        limit = MAX_ROWS_PAGE1 if len(pages) == 0 else MAX_ROWS_NEXT
        used = 0
        cur = start
        while cur < n:
            cost = item_visual_rows(items[cur])
            if cur > start and used + cost > limit:
                break
            used += cost
            cur += 1
        pages.append((start, cur))
        start = cur

    return pages


def split_answer_pages(n: int) -> list[tuple[int, int]]:
    """按双栏最大容量切分参考答案页面。"""
    pages: list[tuple[int, int]] = []
    start = 0
    while start < n:
        cap = (MAX_ANS_ROWS_PAGE1 if len(pages) == 0 else MAX_ANS_ROWS_NEXT) * 2
        end = min(start + cap, n)
        pages.append((start, end))
        start = end
    return pages


def expand_table_entries(items: list, start_idx: int, end_idx: int) -> list[dict]:
    entries = []
    for idx in range(start_idx, end_idx):
        it = items[idx]
        pos = it["pos"]
        zh = it["zh"]
        derivs = it.get("derivs", [])
        if not derivs:
            entries.append({
                "num_s": f"{idx + 1}.",
                "pos": pos, "zh": zh, "has_wb": True,
                "dpos": "", "dzh": "", "has_db": False,
                "top_edge": True, "bottom_edge": True,
            })
        else:
            for di, d in enumerate(derivs):
                dpos, dzh = d[0], d[1]
                entries.append({
                    "num_s": f"{idx + 1}." if di == 0 else "",
                    "pos": pos if di == 0 else "",
                    "zh": zh if di == 0 else "",
                    "has_wb": (di == 0),
                    "dpos": dpos, "dzh": dzh, "has_db": True,
                    "top_edge": (di == 0),
                    "bottom_edge": (di == len(derivs) - 1),
                })
    return entries


# ==================== DOCX 生成 ====================

def cm_to_dxa(cm: float) -> int:
    return int(round(cm * 567.0))


def set_run_fonts(run, cn_font=FONT_CN_BODY, en_font=FONT_EN):
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), en_font)
    rFonts.set(qn("w:hAnsi"), en_font)
    rFonts.set(qn("w:eastAsia"), cn_font)
    rFonts.set(qn("w:cs"), en_font)
    return run


def add_run(p, text, size=9.2, bold=False, italic=False, color=BLACK, cn_font=FONT_CN_BODY, en_font=FONT_EN):
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = en_font
    if color is not None:
        run.font.color.rgb = color
    set_run_fonts(run, cn_font=cn_font, en_font=en_font)
    return run


def add_para(container, text="", size=9.2, bold=False, italic=False, color=BLACK,
             align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=0, line=1.15,
             cn_font=FONT_CN_BODY, en_font=FONT_EN):
    p = container.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if text:
        add_run(p, text, size=size, bold=bold, italic=italic, color=color, cn_font=cn_font, en_font=en_font)
    return p


def set_cell_margins(cell, top=15, bottom=15, left=24, right=24):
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


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is not None:
        tcPr.remove(tcBorders)
    tcBorders = OxmlElement("w:tcBorders")
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        if spec is None:
            el = parse_xml(f'<w:{side} {nsdecls("w")} w:val="none" w:sz="0" w:space="0" w:color="auto"/>')
        else:
            val, sz, color = spec
            el = parse_xml(f'<w:{side} {nsdecls("w")} w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>')
        tcBorders.append(el)
    tcPr.append(tcBorders)


def set_cell_width(cell, width_cm: float):
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = tcPr.find(qn("w:tcW"))
    if tcW is not None:
        tcPr.remove(tcW)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(cm_to_dxa(width_cm)))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)


def set_row_height(row, pt_val: float, rule="atLeast"):
    trPr = row._tr.get_or_add_trPr()
    trHeight = trPr.find(qn("w:trHeight"))
    if trHeight is not None:
        trPr.remove(trHeight)
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(int(round(pt_val * 20))))
    trHeight.set(qn("w:hRule"), rule)
    trPr.append(trHeight)


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def disable_snap_to_grid(p):
    pPr = p._p.get_or_add_pPr()
    snap = pPr.find(qn("w:snapToGrid"))
    if snap is None:
        snap = OxmlElement("w:snapToGrid")
        pPr.append(snap)
    snap.set(qn("w:val"), "0")
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.05


def add_page_break_para(doc):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = Pt(1)
    pf.page_break_before = True
    pPr = p._p.get_or_add_pPr()
    snap = pPr.find(qn("w:snapToGrid"))
    if snap is None:
        snap = OxmlElement("w:snapToGrid")
        pPr.append(snap)
    snap.set(qn("w:val"), "0")
    rPr = pPr.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        pPr.append(rPr)
    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set(qn("w:val"), "2")
    add_run(p, "", size=1.0)
    return p


def configure_fixed_table(doc, rows: int, col_widths_cm: list[float]):
    tbl = doc.add_table(rows=rows, cols=len(col_widths_cm))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    tblPr = tbl._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is not None:
        tblPr.remove(tblW)
    total_dxa = sum(cm_to_dxa(w) for w in col_widths_cm)
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>'))

    tblLayout = tblPr.find(qn("w:tblLayout"))
    if tblLayout is not None:
        tblPr.remove(tblLayout)
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))

    tblGrid = tbl._tbl.tblGrid
    for child in list(tblGrid):
        tblGrid.remove(child)
    for w in col_widths_cm:
        tblGrid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{cm_to_dxa(w)}"/>'))

    tblBorders = tblPr.find(qn("w:tblBorders"))
    if tblBorders is not None:
        tblPr.remove(tblBorders)
    tblBorders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tblBorders.append(parse_xml(f'<w:{edge} {nsdecls("w")} w:val="none" w:sz="0" w:space="0" w:color="auto"/>'))
    tblPr.append(tblBorders)

    for row in tbl.rows:
        for i, w in enumerate(col_widths_cm):
            cell = row.cells[i]
            cell.width = Cm(w)
            set_cell_width(cell, w)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    return tbl


def populate_boxed_table(doc, items: list, start_idx: int, end_idx: int):
    col_w = [0.85, 4.25, 3.85, 0.65, 4.65, 3.85]
    entries = expand_table_entries(items, start_idx, end_idx)
    total_rows = len(entries)
    tbl = configure_fixed_table(doc, total_rows, col_w)

    outer_solid = ("single", 6, HEX_OUTER)
    inner_dash = ("dashed", 4, HEX_INNER_DASH)

    tblPr = tbl._tbl.tblPr
    tblBorders = tblPr.find(qn("w:tblBorders"))
    if tblBorders is not None:
        tblPr.remove(tblBorders)
    tblBorders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right"):
        tblBorders.append(parse_xml(f'<w:{edge} {nsdecls("w")} w:val="single" w:sz="6" w:space="0" w:color="{HEX_OUTER}"/>'))
    for edge in ("insideH", "insideV"):
        tblBorders.append(parse_xml(f'<w:{edge} {nsdecls("w")} w:val="none" w:sz="0" w:space="0" w:color="auto"/>'))
    tblPr.append(tblBorders)

    for r_i, ent in enumerate(entries):
        row = tbl.rows[r_i]
        set_row_height(row, 31.0, "exact")
        set_row_cant_split(row)

        top_b = outer_solid if r_i == 0 else (inner_dash if ent["top_edge"] else None)
        bot_b = outer_solid if r_i == total_rows - 1 else (inner_dash if ent["bottom_edge"] else None)

        for ci in range(6):
            c = row.cells[ci]
            disable_snap_to_grid(c.paragraphs[0])
            if ci == 3:
                set_cell_margins(c, top=0, bottom=0, left=0, right=0)
            else:
                c.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
                if ci == 0:
                    set_cell_margins(c, top=15, bottom=55, left=40, right=36)
                elif ci == 1:
                    set_cell_margins(c, top=15, bottom=55, left=44, right=24)
                elif ci in (2, 5):
                    right_pad = 55 if ci == 5 else 24
                    set_cell_margins(c, top=15, bottom=40, left=24, right=right_pad)
                else:
                    set_cell_margins(c, top=15, bottom=55, left=32, right=24)

            left_b = outer_solid if ci == 0 else None
            right_b = outer_solid if ci == 5 else None
            set_cell_borders(c, top=top_b, bottom=bot_b, left=left_b, right=right_b)

        p_num = row.cells[0].paragraphs[0]
        p_num.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_num.paragraph_format.space_after = Pt(0)
        if ent["num_s"]:
            add_run(p_num, ent["num_s"], size=9.2, bold=True, color=BLACK)

        p_word = row.cells[1].paragraphs[0]
        p_word.paragraph_format.space_after = Pt(0)
        if ent["has_wb"]:
            add_run(p_word, ent["pos"] + " ", size=8.8, italic=True, color=DARK_GRAY)
            add_run(p_word, ent["zh"], size=9.2, color=BLACK)

        p_wblk = row.cells[2].paragraphs[0]
        p_wblk.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_wblk.paragraph_format.space_after = Pt(0)
        if ent["has_wb"]:
            add_run(p_wblk, "_" * 17, size=9.2, color=BLACK)

        add_run(row.cells[3].paragraphs[0], "\u00A0", size=8.5, color=BLACK)

        p_dp = row.cells[4].paragraphs[0]
        p_dp.paragraph_format.space_after = Pt(0)
        if ent["has_db"]:
            add_run(p_dp, ent["dpos"] + " ", size=8.8, italic=True, color=DARK_GRAY)
            add_run(p_dp, ent["dzh"], size=9.2, color=BLACK)

        p_db = row.cells[5].paragraphs[0]
        p_db.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_db.paragraph_format.space_after = Pt(0)
        if ent["has_db"]:
            add_run(p_db, "_" * 17, size=9.2, color=BLACK)


def build_answer_pages(doc, spec: dict):
    items = spec["items"]
    ans_pages = split_answer_pages(len(items))

    for ap_i, (s_idx, e_idx) in enumerate(ans_pages):
        add_page_break_para(doc)

        if ap_i == 0:
            add_para(doc, spec["answer_title"], size=14.0, bold=True, color=BLACK,
                     align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=12, line=1.15, cn_font=FONT_CN_HEAD)

        chunk_n = e_idx - s_idx
        rows_cnt = (chunk_n + 1) // 2
        ans_w = [0.75, 3.45, 4.60, 0.50, 0.75, 3.45, 4.60]
        ans_tbl = configure_fixed_table(doc, rows_cnt, ans_w)

        for r in range(rows_cnt):
            row = ans_tbl.rows[r]
            set_row_height(row, 26.5, "atLeast")
            set_row_cant_split(row)
            for col_idx, base in enumerate((0, 4)):
                idx = s_idx + col_idx * rows_cnt + r
                cn_c, ce_c, cd_c = row.cells[base], row.cells[base + 1], row.cells[base + 2]
                if idx >= e_idx:
                    for c in (cn_c, ce_c, cd_c):
                        disable_snap_to_grid(c.paragraphs[0])
                        set_cell_margins(c, top=12, bottom=12, left=28, right=22)
                        set_cell_borders(c)
                    continue

                it = items[idx]
                ans = it.get("ans", it["en"])
                derivs = it.get("derivs", [])

                set_cell_margins(cn_c, top=12, bottom=12, left=28, right=22)
                set_cell_borders(cn_c)
                pn = cn_c.paragraphs[0]
                disable_snap_to_grid(pn)
                pn.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                add_run(pn, f"{idx + 1}.", size=9.0, bold=True, color=BLACK)

                if not derivs:
                    ce_c.merge(cd_c)
                    set_cell_width(ce_c, 3.45 + 4.60)
                    set_cell_margins(ce_c, top=12, bottom=12, left=28, right=22)
                    set_cell_borders(ce_c)
                    pe = ce_c.paragraphs[0]
                    disable_snap_to_grid(pe)
                    add_run(pe, ans, size=9.0, bold=True, color=BLACK)
                else:
                    for c in (ce_c, cd_c):
                        set_cell_margins(c, top=12, bottom=12, left=28, right=22)
                        set_cell_borders(c)
                    pe = ce_c.paragraphs[0]
                    disable_snap_to_grid(pe)
                    add_run(pe, ans, size=9.0, bold=True, color=BLACK)

                    pd = cd_c.paragraphs[0]
                    disable_snap_to_grid(pd)
                    pd.paragraph_format.line_spacing = 1.15
                    for di, d in enumerate(derivs):
                        dpos, _, dans = d[0], d[1], d[2]
                        if di > 0:
                            add_run(pd, "； ", size=8.4, color=DARK_GRAY)
                        add_run(pd, dans, size=8.8, bold=True, color=BLACK)
                        add_run(pd, f" ({dpos})", size=8.0, italic=True, color=DARK_GRAY)

            cg = row.cells[3]
            disable_snap_to_grid(cg.paragraphs[0])
            set_cell_margins(cg, top=0, bottom=0, left=0, right=0)
            set_cell_borders(cg)
            add_run(cg.paragraphs[0], "\u00A0", size=8.5, color=BLACK)


def build_docx(spec: dict, out_docx: Path):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.3)
    sec.bottom_margin = Cm(1.3)
    sec.left_margin = Cm(1.4)
    sec.right_margin = Cm(1.4)
    sec.header_distance = Cm(0.5)
    sec.footer_distance = Cm(0.5)

    sectPr = sec._sectPr
    old_grid = sectPr.find(qn("w:docGrid"))
    if old_grid is not None:
        sectPr.remove(old_grid)
    doc_grid = OxmlElement("w:docGrid")
    doc_grid.set(qn("w:type"), "default")
    sectPr.append(doc_grid)

    normal = doc.styles["Normal"]
    normal.font.name = FONT_EN
    normal.font.size = Pt(9.2)
    normal.font.color.rgb = BLACK
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), FONT_EN)
    rFonts.set(qn("w:hAnsi"), FONT_EN)
    rFonts.set(qn("w:eastAsia"), FONT_CN_BODY)
    rFonts.set(qn("w:cs"), FONT_EN)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    norm_pPr = normal._element.get_or_add_pPr()
    norm_snap = norm_pPr.find(qn("w:snapToGrid"))
    if norm_snap is None:
        norm_snap = OxmlElement("w:snapToGrid")
        norm_pPr.append(norm_snap)
    norm_snap.set(qn("w:val"), "0")

    pages = split_student_pages(spec["items"], spec["page1_count"])
    for p_i, (s_idx, e_idx) in enumerate(pages):
        if p_i == 0:
            add_para(doc, spec["title"], size=15.0, bold=True, color=BLACK,
                     align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=10, line=1.15, cn_font=FONT_CN_HEAD)
        else:
            add_page_break_para(doc)
        populate_boxed_table(doc, spec["items"], s_idx, e_idx)

    build_answer_pages(doc, spec)
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_docx)
    print(f"DOCX_SAVED={out_docx}")


# ==================== PDF 生成 ====================

def esc(s: str) -> str:
    return html.escape(s, quote=True)


def render_html_rows(items: list, start_idx: int, end_idx: int) -> str:
    entries = expand_table_entries(items, start_idx, end_idx)
    out = []
    for ent in entries:
        classes = ["item-row", "boxed"]
        if ent["top_edge"]:
            classes.append("box-top")
        if ent["bottom_edge"]:
            classes.append("box-bot")

        c0 = esc(ent["num_s"]) if ent["num_s"] else ""
        c1 = f'<span class="pos">{esc(ent["pos"])}</span><span class="zh">{esc(ent["zh"])}</span>' if ent["has_wb"] else ""
        c2 = '<div class="blank-line"></div>' if ent["has_wb"] else ""
        c4 = f'<span class="pos">{esc(ent["dpos"])}</span><span class="zh">{esc(ent["dzh"])}</span>' if ent["has_db"] else ""
        c5 = '<div class="blank-line"></div>' if ent["has_db"] else ""

        out.append(
            f'<tr class="{" ".join(classes)}">'
            f'<td class="c-num">{c0}</td>'
            f'<td class="c-word">{c1}</td>'
            f'<td class="c-line">{c2}</td>'
            '<td class="c-gap"></td>'
            f'<td class="c-dpro">{c4}</td>'
            f'<td class="c-line c-rline">{c5}</td>'
            "</tr>"
        )
    return "\n".join(out)


def render_html_ans_rows(items: list, s_idx: int, e_idx: int) -> str:
    chunk_n = e_idx - s_idx
    rows_cnt = (chunk_n + 1) // 2
    rows = []
    for r in range(rows_cnt):
        tds = []
        for col_idx in (0, 1):
            idx = s_idx + col_idx * rows_cnt + r
            if idx < e_idx:
                it = items[idx]
                ans = it.get("ans", it["en"])
                derivs = it.get("derivs", [])
                if not derivs:
                    tds.append(
                        f'<td class="ans-num">{idx + 1}.</td>'
                        f'<td class="ans-en" colspan="2">{esc(ans)}</td>'
                    )
                else:
                    parts = [f'<strong>{esc(d[2])}</strong> <span class="ans-pos">({esc(d[0])})</span>' for d in derivs]
                    d_html = "； ".join(parts)
                    tds.append(
                        f'<td class="ans-num">{idx + 1}.</td>'
                        f'<td class="ans-en">{esc(ans)}</td>'
                        f'<td class="ans-deriv">{d_html}</td>'
                    )
            else:
                tds.append('<td class="ans-num"></td><td class="ans-en"></td><td class="ans-deriv"></td>')
            if col_idx == 0:
                tds.append('<td class="col-gap"></td>')
        rows.append("<tr>" + "".join(tds) + "</tr>")
    return "\n".join(rows)


def build_html(spec: dict) -> str:
    pages = split_student_pages(spec["items"], spec["page1_count"])
    quiz_pages_html = []
    for p_i, (s_idx, e_idx) in enumerate(pages):
        cls = "page" if p_i == 0 else "page page-break"
        title_html = f'<h1 class="title">{esc(spec["title"])}</h1>' if p_i == 0 else ""
        quiz_pages_html.append(
            f'<div class="{cls}">\n'
            f"  {title_html}\n"
            f'  <table class="u-table"><tbody>\n{render_html_rows(spec["items"], s_idx, e_idx)}\n  </tbody></table>\n'
            f"</div>"
        )

    ans_pages = split_answer_pages(len(spec["items"]))
    ans_pages_html = []
    for ap_i, (s_idx, e_idx) in enumerate(ans_pages):
        title_html = f'<h2 class="ans-title">{esc(spec["answer_title"])}</h2>' if ap_i == 0 else ""
        ans_pages_html.append(
            f'<div class="page page-break">\n'
            f"  {title_html}\n"
            f'  <table class="ans"><tbody>\n{render_html_ans_rows(spec["items"], s_idx, e_idx)}\n  </tbody></table>\n'
            f"</div>"
        )

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>{esc(spec["title"])}</title>
<style>
  @page {{
    size: A4 portrait;
    margin: 13mm 14mm 13mm 14mm;
  }}
  * {{
    box-sizing: border-box;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }}
  body {{
    margin: 0;
    padding: 0;
    color: #000000;
    font-family: "Songti SC", "STSong", "PingFang SC", serif;
    font-size: 9.2pt;
    line-height: 1.25;
    background: #FFFFFF;
  }}
  .page {{
    width: 182mm;
    height: 270mm;
    overflow: visible;
  }}
  .page-break {{
    page-break-before: always;
    break-before: page;
  }}

  h1.title {{
    margin: 0 0 4.5mm 0;
    text-align: center;
    font-family: "PingFang SC", "Heiti SC", sans-serif;
    font-size: 15pt;
    font-weight: 700;
    color: #000000;
    letter-spacing: 1px;
  }}

  table.u-table {{
    width: 181.0mm;
    margin: 0 auto;
    border: 0.9px solid #222222;
    border-collapse: collapse;
    table-layout: fixed;
  }}
  tr.item-row {{
    height: 11.0mm;
  }}
  tr.item-row td {{
    padding: 0.7mm 0.8mm 1.2mm 0.8mm;
    vertical-align: bottom;
  }}
  tr.item-row td.c-line {{
    padding-bottom: 0.9mm;
  }}

  tr.boxed td:first-child {{
    border-left: 0.9px solid #222222;
  }}
  tr.boxed td:last-child {{
    border-right: 0.9px solid #222222;
  }}
  tr.box-top td {{
    border-top: 0.7px dashed #777777;
  }}
  tr.box-bot td {{
    border-bottom: 0.7px dashed #777777;
  }}
  table.u-table tbody tr:first-child td {{
    border-top: 0.9px solid #222222;
  }}
  table.u-table tbody tr:last-child td {{
    border-bottom: 0.9px solid #222222;
  }}

  .c-num {{
    width: 8.5mm;
    text-align: right;
    padding-left: 1.8mm !important;
    padding-right: 1.0mm !important;
    font-family: "Times New Roman", serif;
    font-weight: 700;
    font-size: 9.2pt;
    color: #000000;
  }}
  .c-word {{
    width: 42.5mm;
    font-size: 9.2pt;
  }}
  .c-line {{
    width: 38.5mm;
    text-align: center;
  }}
  .c-rline {{
    padding-right: 1.8mm !important;
  }}
  .c-gap {{
    width: 6.5mm;
    padding: 0 !important;
  }}
  .c-dpro {{
    width: 46.5mm;
    font-size: 9.2pt;
  }}

  .pos {{
    font-family: "Times New Roman", serif;
    font-style: italic;
    font-size: 8.8pt;
    color: #333333;
    margin-right: 1mm;
  }}
  .zh {{ color: #000000; }}

  .blank-line {{
    width: 35.0mm;
    height: 0;
    margin: 0 auto;
    border-bottom: 0.85px solid #000000;
  }}

  h2.ans-title {{
    margin: 0 0 5mm 0;
    text-align: center;
    font-family: "PingFang SC", "Heiti SC", sans-serif;
    font-size: 14pt;
    font-weight: 700;
    color: #000000;
  }}
  table.ans {{
    width: 181.0mm;
    margin: 0 auto;
    border-collapse: collapse;
    table-layout: fixed;
  }}
  table.ans tr {{
    height: 9.4mm;
  }}
  table.ans td {{
    padding: 0.6mm 0.8mm;
    vertical-align: middle;
    font-size: 8.9pt;
  }}
  .ans-num {{
    width: 7.5mm;
    text-align: right;
    padding-right: 1.2mm !important;
    font-family: "Times New Roman", serif;
    font-weight: 700;
    color: #000000;
  }}
  .ans-en {{
    width: 34.5mm;
    font-family: "Times New Roman", serif;
    font-weight: 700;
    color: #000000;
    font-size: 9.0pt;
  }}
  .ans-deriv {{
    width: 46.0mm;
    font-family: "Times New Roman", serif;
    color: #000000;
    font-size: 8.8pt;
  }}
  .ans-pos {{
    color: #333333;
    font-style: italic;
    font-size: 8.0pt;
  }}
  .col-gap {{
    width: 5.0mm;
  }}
</style>
</head>
<body>

{"".join(quiz_pages_html)}

{"".join(ans_pages_html)}

</body>
</html>
"""


def build_pdf(spec: dict, out_pdf: Path):
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_html = Path(tmpdir) / "quiz.html"
        tmp_html.write_text(build_html(spec), encoding="utf-8")
        subprocess.run(
            [
                CHROME,
                "--headless=new",
                "--disable-gpu",
                "--no-pdf-header-footer",
                f"--print-to-pdf={out_pdf}",
                tmp_html.resolve().as_uri(),
            ],
            check=True,
        )
    print(f"PDF_SAVED={out_pdf}")


def main():
    parser = argparse.ArgumentParser(description="生成纯黑白外实内虚单词小测 DOCX 与配套 PDF")
    parser.add_argument("spec_json", type=Path, help="题库 JSON 路径")
    parser.add_argument("--out-dir", type=Path, required=True, help="输出目录")
    parser.add_argument("--stem", type=str, default="", help="输出文件名前缀（不含扩展名）")
    parser.add_argument("--docx-only", action="store_true", help="仅生成 DOCX，不生成 PDF")
    args = parser.parse_args()

    spec = load_spec(args.spec_json)
    stem = args.stem or f"{spec['title']}（含词性转换与答案）"
    build_docx(spec, args.out_dir / f"{stem}.docx")
    if not args.docx_only:
        build_pdf(spec, args.out_dir / f"{stem}.pdf")


if __name__ == "__main__":
    main()
