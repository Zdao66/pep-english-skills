#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generate 福建师大附中-style high school English exam (.docx + print-ready .pdf) from a spec JSON."""

import argparse
import html
import json
import re
import subprocess
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
CN_BODY = "宋体"
CN_HEAD = "黑体"
EN_FONT = "Times New Roman"

BLACK = RGBColor(0x00, 0x00, 0x00)
DARK_GRAY = RGBColor(0x33, 0x33, 0x33)

PLACEHOLDER_RE = re.compile(r"\{(\d+)\}")


def parse_cn_segments(cn_val):
    """Parse cn cue from either [[text, bold], ...] or markdown-like 'plain **bold** text'."""
    if isinstance(cn_val, list):
        return [(str(t), bool(b)) for t, b in cn_val]
    text = str(cn_val or "")
    segs = []
    pos = 0
    for m in re.finditer(r"\*\*(.+?)\*\*", text):
        if m.start() > pos:
            segs.append((text[pos:m.start()], False))
        segs.append((m.group(1), True))
        pos = m.end()
    if pos < len(text):
        segs.append((text[pos:], False))
    return segs or [(text, False)]


def split_placeholder_runs(text: str):
    """Yield ('text', str) or ('blank', num_str) tokens for {num} placeholders."""
    pos = 0
    for m in PLACEHOLDER_RE.finditer(text):
        if m.start() > pos:
            yield ("text", text[pos:m.start()])
        yield ("blank", m.group(1))
        pos = m.end()
    if pos < len(text):
        yield ("text", text[pos:])


def strip_option_prefix(opt: str) -> str:
    return opt.strip()


def clean_heading_label(heading: str) -> str:
    return re.sub(r"[（(][^）)]*[）)]\s*$", "", heading).strip()


# ---------------------------------------------------------------------------
# Word (.docx) Helpers & Builder
# ---------------------------------------------------------------------------

def set_run_font(run, size=10.5, bold=False, italic=False, color=BLACK, cn_font=CN_BODY):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = EN_FONT
    run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), EN_FONT)
    rFonts.set(qn("w:hAnsi"), EN_FONT)
    rFonts.set(qn("w:eastAsia"), cn_font)
    rFonts.set(qn("w:cs"), EN_FONT)
    return run


def add_para(doc, text="", size=10.5, bold=False, color=BLACK, align=WD_ALIGN_PARAGRAPH.LEFT,
             before=0, after=0, line=1.35, left=0, first=0, keep_with_next=False,
             keep_together=False, cn_font=CN_BODY):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if left:
        pf.left_indent = Cm(left)
    if first:
        pf.first_line_indent = Cm(first)
    pf.keep_with_next = keep_with_next
    pf.keep_together = keep_together
    if text:
        set_run_font(p.add_run(text), size=size, bold=bold, color=color, cn_font=cn_font)
    return p


def add_bottom_border(p, color="222222", sz=6, space=3):
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def set_table_borders(table, color="222222", sz="6", visible=True):
    tblPr = table._tbl.tblPr
    val = "single" if visible else "none"
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_cell_margins(cell, top=60, bottom=60, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p.add_run("第 "), size=9, color=DARK_GRAY)
    fld = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls("w"))
    p._p.append(fld)
    set_run_font(p.add_run(" 页"), size=9, color=DARK_GRAY)


def add_ruled_lines_docx(doc, count: int):
    for _ in range(count):
        p = add_para(doc, "", size=10.5, before=0, after=0, line=Pt(24))
        add_bottom_border(p, color="444444", sz=4, space=1)


def append_placeholder_runs_docx(p, text: str, blank_str: str, size=10.5):
    for kind, val in split_placeholder_runs(text):
        if kind == "text":
            set_run_font(p.add_run(val), size=size, color=BLACK)
        else:
            set_run_font(p.add_run(f"{val} "), size=size, bold=True, color=BLACK)
            set_run_font(p.add_run(blank_str), size=size, color=BLACK)


def collect_answer_groups(sections):
    """Extract ordered answer & writing groups from sections for quick tables, explanations, and model essays."""
    qa_groups = []
    writing_groups = []

    for sec in sections:
        stype = sec["type"]
        heading = sec.get("heading", "")
        short_label = clean_heading_label(heading)

        if stype == "reading":
            items = []
            for psg in sec.get("passages", []):
                for q in psg.get("questions", []):
                    items.append((q["num"], q["ans"], q.get("exp", "")))
            qa_groups.append((heading, short_label, 5, items))
        elif stype == "seven_choose_five":
            items = [(a["num"], a["ans"], a.get("exp", "")) for a in sec.get("answers", [])]
            qa_groups.append((heading, short_label, 5, items))
        elif stype == "cloze":
            items = [(q["num"], q["ans"], q.get("exp", "")) for q in sec.get("questions", [])]
            qa_groups.append((heading, short_label, 5, items))
        elif stype == "single_sentence":
            items = [(it["num"], it["ans"], it.get("exp", "")) for it in sec.get("items", [])]
            qa_groups.append((heading, short_label, 5, items))
        elif stype == "phrase_box":
            items = [(it["num"], it["ans"], it.get("exp", "")) for it in sec.get("items", [])]
            qa_groups.append((heading, short_label, 2, items))
        elif stype == "complete_sentence":
            items = [(it["num"], it["ans"], it.get("exp", "")) for it in sec.get("items", [])]
            qa_groups.append((heading, short_label, 2, items))
        elif stype == "textbook_recite":
            if "answers" in sec:
                items = [(a["num"], a["ans"], a.get("exp", "")) for a in sec["answers"]]
            else:
                items = [(it["num"], it["ans"], it.get("exp", "")) for it in sec.get("items", [])]
            qa_groups.append((heading, short_label, 2, items))
        elif stype == "grammar_cloze":
            items = [(a["num"], a["ans"], a.get("exp", "")) for a in sec.get("answers", [])]
            qa_groups.append((heading, short_label, 5, items))
        elif stype == "writing":
            writing_groups.append(sec)

    return qa_groups, writing_groups


def build_docx(spec: dict, out_path: Path):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(1.6)
    sec.right_margin = Cm(1.6)
    sec.footer_distance = Cm(0.8)
    add_page_number_footer(sec)

    # Header block (minimalist by default: NO student info bar unless show_student_info=true)
    if spec.get("eyebrow"):
        add_para(doc, spec["eyebrow"], size=9.5, color=DARK_GRAY,
                 align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=1.5, line=1.15)
    p_title = add_para(doc, spec["title"], size=14.5, bold=True, color=BLACK,
                       align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=2.5, line=1.2, cn_font=CN_HEAD)
    p_bottom = p_title
    if spec.get("meta"):
        p_bottom = add_para(doc, spec["meta"], size=9.5, color=DARK_GRAY,
                            align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=4, line=1.15)
    if spec.get("show_student_info", False):
        stu_line = spec.get("student_line") or "班级：____________　　姓名：____________　　座号：________　　得分：________"
        p_bottom = add_para(doc, stu_line, size=10, color=BLACK,
                            align=WD_ALIGN_PARAGRAPH.CENTER, before=1, after=5, line=1.15)
    add_bottom_border(p_bottom, color="000000", sz=10, space=4)

    # Sections
    for s_idx, s in enumerate(spec.get("sections", [])):
        stype = s["type"]
        before_gap = 6 if s_idx == 0 else 8
        add_para(doc, s["heading"], size=11, bold=True, color=BLACK,
                 before=before_gap, after=1.5 if s.get("note") else 4,
                 line=1.25, keep_with_next=True, cn_font=CN_HEAD)
        if s.get("note"):
            add_para(doc, s["note"], size=9.5, color=DARK_GRAY,
                     before=0, after=4, line=1.18, keep_with_next=True)

        if stype == "reading":
            for psg in s.get("passages", []):
                if psg.get("label"):
                    add_para(doc, psg["label"], size=10.5, bold=True, color=BLACK,
                             before=3, after=2, line=1.2, keep_with_next=True)
                if psg.get("title"):
                    add_para(doc, psg["title"], size=11, bold=True, color=BLACK,
                             align=WD_ALIGN_PARAGRAPH.CENTER, before=1, after=3, line=1.2, keep_with_next=True)
                for para_txt in psg.get("paragraphs", []):
                    add_para(doc, para_txt, size=10.5, color=BLACK,
                             before=0, after=3, line=1.38, first=0.74)
                for q in psg.get("questions", []):
                    p_stem = add_para(doc, "", size=10.5, color=BLACK,
                                      before=2, after=1.5, line=1.35, left=0.65, first=-0.65,
                                      keep_with_next=True, keep_together=True)
                    set_run_font(p_stem.add_run(f"{q['num']}. "), size=10.5, bold=True, color=BLACK)
                    set_run_font(p_stem.add_run(q["stem"]), size=10.5, color=BLACK)
                    opts = q.get("options", [])
                    if len(opts) == 4 and all(len(o) <= 30 for o in opts):
                        opt_tbl = doc.add_table(rows=2, cols=2)
                        opt_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                        opt_tbl.autofit = False
                        set_table_borders(opt_tbl, visible=False)
                        for r in range(2):
                            row = opt_tbl.rows[r]
                            row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
                            for c in range(2):
                                cell = row.cells[c]
                                cell.width = Cm(8.6)
                                set_cell_margins(cell, top=15, bottom=15, left=120, right=60)
                                cp = cell.paragraphs[0]
                                cp.paragraph_format.space_before = Pt(0)
                                cp.paragraph_format.space_after = Pt(0)
                                cp.paragraph_format.line_spacing = 1.25
                                set_run_font(cp.add_run(opts[r * 2 + c]), size=10, color=BLACK)
                    else:
                        for opt in opts:
                            add_para(doc, opt, size=10, color=BLACK,
                                     before=0, after=1, line=1.25, left=0.8, keep_together=True)

        elif stype == "seven_choose_five":
            for para_txt in s.get("paragraphs", []):
                p = add_para(doc, "", size=10.5, color=BLACK,
                             before=0.5, after=3.5, line=1.45, first=0.74)
                append_placeholder_runs_docx(p, para_txt, "__________", size=10.5)
            box_tbl = doc.add_table(rows=len(s.get("options", [])), cols=1)
            box_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            box_tbl.autofit = False
            set_table_borders(box_tbl, color="222222", sz="6")
            for idx, opt in enumerate(s.get("options", [])):
                row = box_tbl.rows[idx]
                row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
                cell = row.cells[0]
                cell.width = Cm(17.8)
                set_cell_margins(cell, top=40, bottom=40, left=120, right=120)
                cp = cell.paragraphs[0]
                cp.paragraph_format.space_before = Pt(0)
                cp.paragraph_format.space_after = Pt(0)
                cp.paragraph_format.line_spacing = 1.25
                set_run_font(cp.add_run(opt), size=10, color=BLACK)

        elif stype == "cloze":
            for para_txt in s.get("paragraphs", []):
                p = add_para(doc, "", size=10.5, color=BLACK,
                             before=0.5, after=3.5, line=1.45, first=0.74)
                append_placeholder_runs_docx(p, para_txt, "________", size=10.5)
            qs = s.get("questions", [])
            if qs:
                ctbl = doc.add_table(rows=len(qs), cols=5)
                ctbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                ctbl.autofit = False
                set_table_borders(ctbl, visible=False)
                for r_idx, q in enumerate(qs):
                    row = ctbl.rows[r_idx]
                    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
                    c0 = row.cells[0]
                    c0.width = Cm(1.0)
                    set_cell_margins(c0, top=25, bottom=25, left=20, right=40)
                    p0 = c0.paragraphs[0]
                    p0.paragraph_format.space_before = Pt(0)
                    p0.paragraph_format.space_after = Pt(0)
                    set_run_font(p0.add_run(f"{q['num']}."), size=10, bold=True, color=BLACK)
                    for c_i in range(4):
                        cell = row.cells[c_i + 1]
                        cell.width = Cm(4.2)
                        set_cell_margins(cell, top=25, bottom=25, left=40, right=40)
                        cp = cell.paragraphs[0]
                        cp.paragraph_format.space_before = Pt(0)
                        cp.paragraph_format.space_after = Pt(0)
                        cp.paragraph_format.line_spacing = 1.2
                        set_run_font(cp.add_run(q["options"][c_i]), size=10, color=BLACK)

        elif stype == "single_sentence":
            for it in s.get("items", []):
                p = add_para(doc, "", size=10.5, color=BLACK, before=1.5, after=4.5,
                             line=1.75, left=0.65, first=-0.65, keep_together=True)
                set_run_font(p.add_run(f"{it['num']}. "), size=10.5, bold=True, color=BLACK)
                set_run_font(p.add_run(it["stem"]), size=10.5, color=BLACK)

        elif stype == "phrase_box":
            box = s.get("box", [])
            if box:
                cols = len(box[0])
                col_w = round(17.7 / max(1, cols), 2)
                box_tbl = doc.add_table(rows=len(box), cols=cols)
                box_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                box_tbl.autofit = False
                set_table_borders(box_tbl, color="222222", sz="6")
                for r_idx, row_vals in enumerate(box):
                    row = box_tbl.rows[r_idx]
                    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
                    for c_idx, phrase in enumerate(row_vals):
                        cell = row.cells[c_idx]
                        cell.width = Cm(col_w)
                        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                        set_cell_margins(cell, top=70, bottom=70, left=90, right=90)
                        cp = cell.paragraphs[0]
                        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        cp.paragraph_format.space_before = Pt(0)
                        cp.paragraph_format.space_after = Pt(0)
                        cp.paragraph_format.line_spacing = 1.15
                        set_run_font(cp.add_run(phrase), size=10.5, color=BLACK)
                add_para(doc, "", size=4, before=0, after=2, line=1.0)
            for it in s.get("items", []):
                p = add_para(doc, "", size=10.5, color=BLACK, before=1.5, after=4.5,
                             line=1.75, left=0.65, first=-0.65, keep_together=True)
                set_run_font(p.add_run(f"{it['num']}. "), size=10.5, bold=True, color=BLACK)
                set_run_font(p.add_run(it["stem"]), size=10.5, color=BLACK)

        elif stype == "complete_sentence":
            for it in s.get("items", []):
                p_en = add_para(doc, "", size=10.5, color=BLACK, before=2, after=2,
                                line=1.75, left=0.65, first=-0.65,
                                keep_with_next=True, keep_together=True)
                set_run_font(p_en.add_run(f"{it['num']}. "), size=10.5, bold=True, color=BLACK)
                set_run_font(p_en.add_run(it["en"]), size=10.5, color=BLACK)

                p_cn = add_para(doc, "", size=9.5, color=DARK_GRAY, before=0, after=5.5,
                                line=1.3, left=0.65, keep_together=True)
                for seg_text, is_bold in parse_cn_segments(it["cn"]):
                    set_run_font(p_cn.add_run(seg_text), size=9.5, bold=is_bold,
                                 color=BLACK if is_bold else DARK_GRAY)

        elif stype == "textbook_recite":
            if "paragraphs" in s:
                for para_txt in s["paragraphs"]:
                    p = add_para(doc, "", size=10.5, color=BLACK, before=1.5, after=5,
                                 line=1.95, first=0.74)
                    append_placeholder_runs_docx(p, para_txt, "________________________", size=10.5)
            else:
                for it in s.get("items", []):
                    p = add_para(doc, "", size=10.5, color=BLACK, before=1.5, after=4.5,
                                 line=1.8, left=0.65, first=-0.65, keep_together=True)
                    set_run_font(p.add_run(f"{it['num']}. "), size=10.5, bold=True, color=BLACK)
                    set_run_font(p.add_run(it["stem"]), size=10.5, color=BLACK)

        elif stype == "grammar_cloze":
            for para_txt in s.get("paragraphs", []):
                p = add_para(doc, "", size=10.5, color=BLACK, before=1.5, after=5,
                             line=1.95, first=0.74)
                append_placeholder_runs_docx(p, para_txt, "________________", size=10.5)

        elif stype == "writing":
            add_para(doc, s["prompt"], size=10.5, color=BLACK,
                     before=1, after=4, line=1.38)
            subtype = s.get("subtype", "practical")
            if subtype == "continuation":
                for p_txt in s.get("passage", []):
                    add_para(doc, p_txt, size=10.5, color=BLACK,
                             before=0, after=3.5, line=1.38, first=0.74)
                lines_each = int(s.get("lines", 9))
                add_para(doc, f"Paragraph 1: {s.get('para1_starter', '')}",
                         size=10.5, bold=True, color=BLACK, before=3, after=1, line=1.35)
                add_ruled_lines_docx(doc, lines_each)
                add_para(doc, f"Paragraph 2: {s.get('para2_starter', '')}",
                         size=10.5, bold=True, color=BLACK, before=4, after=1, line=1.35)
                add_ruled_lines_docx(doc, lines_each)
            else:
                add_ruled_lines_docx(doc, int(s.get("lines", 11)))

    # Hard page break before Answer Key
    doc.add_page_break()

    ans_title = spec.get("answer_title", "参考答案与解析")
    p_ans_title = add_para(doc, ans_title, size=14, bold=True, color=BLACK,
                           align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=6, line=1.2, cn_font=CN_HEAD)
    add_bottom_border(p_ans_title, color="000000", sz=8, space=4)

    qa_groups, writing_groups = collect_answer_groups(spec.get("sections", []))

    if qa_groups:
        add_para(doc, "一、速查答案总览", size=11, bold=True, color=BLACK,
                 before=4, after=3, line=1.2, keep_with_next=True, cn_font=CN_HEAD)
        for heading, _, cols, items in qa_groups:
            if not items:
                continue
            add_para(doc, heading, size=9.5, bold=True, color=BLACK,
                     before=4, after=2, line=1.2, keep_with_next=True)
            rows_n = (len(items) + cols - 1) // cols
            tbl = doc.add_table(rows=rows_n, cols=cols)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl.autofit = False
            set_table_borders(tbl, color="444444", sz="4")
            col_w = round(17.6 / cols, 2)
            for r in range(rows_n):
                row = tbl.rows[r]
                row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
                for c in range(cols):
                    idx = r * cols + c
                    cell = row.cells[c]
                    cell.width = Cm(col_w)
                    set_cell_margins(cell, top=42, bottom=42, left=70, right=70)
                    cp = cell.paragraphs[0]
                    cp.paragraph_format.space_before = Pt(0)
                    cp.paragraph_format.space_after = Pt(0)
                    cp.paragraph_format.line_spacing = 1.15
                    if idx < len(items):
                        num, ans, _ = items[idx]
                        set_run_font(cp.add_run(f"{num}. "), size=9.5, bold=True, color=BLACK)
                        set_run_font(cp.add_run(ans), size=9.5, color=BLACK)

        add_para(doc, "二、逐题详细解析与考点点拨", size=11, bold=True, color=BLACK,
                 before=8, after=3, line=1.2, keep_with_next=True, cn_font=CN_HEAD)
        for _, short_label, _, items in qa_groups:
            if not items:
                continue
            num_range = f"{items[0][0]}–{items[-1][0]}" if len(items) > 1 else f"{items[0][0]}"
            add_para(doc, f"{short_label}（{num_range}）", size=10, bold=True, color=BLACK,
                     before=5, after=2, line=1.2, keep_with_next=True, cn_font=CN_HEAD)
            for num, ans, exp in items:
                p = add_para(doc, "", size=9.5, color=BLACK, before=0.5, after=1.5,
                             line=1.28, left=0.55, first=-0.55, keep_together=True)
                set_run_font(p.add_run(f"{num}. "), size=9.5, bold=True, color=BLACK)
                set_run_font(p.add_run(ans), size=9.5, bold=True, color=BLACK)
                if exp:
                    set_run_font(p.add_run(f" — {exp}"), size=9.5, color=DARK_GRAY)

    if writing_groups:
        part_cn = "三" if qa_groups else "一"
        add_para(doc, f"{part_cn}、参考范文与写作指导", size=11, bold=True, color=BLACK,
                 before=8, after=3, line=1.2, keep_with_next=True, cn_font=CN_HEAD)
        for w in writing_groups:
            add_para(doc, clean_heading_label(w["heading"]), size=10, bold=True, color=BLACK,
                     before=4, after=2, line=1.2, keep_with_next=True, cn_font=CN_HEAD)
            pts = w.get("scoring_points")
            if pts:
                if isinstance(pts, list):
                    for pt in pts:
                        add_para(doc, f"• {pt}", size=9.5, color=DARK_GRAY,
                                 before=0, after=1.5, line=1.25, left=0.4)
                else:
                    add_para(doc, str(pts), size=9.5, color=DARK_GRAY,
                             before=0, after=2, line=1.25)
            if w.get("sample_title"):
                add_para(doc, w["sample_title"], size=9.8, bold=True, color=BLACK,
                         before=2, after=1.5, line=1.2, keep_with_next=True)
            for sp in w.get("sample_paragraphs", []):
                add_para(doc, sp, size=9.5, color=BLACK, before=0, after=2, line=1.32, first=0.6)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    print(f"DOCX_SAVED={out_path}")


# ---------------------------------------------------------------------------
# HTML -> PDF Helpers & Builder
# ---------------------------------------------------------------------------

def esc(text: str) -> str:
    return html.escape(str(text), quote=True)


def format_blanks_html(text: str) -> str:
    """Convert runs of underscores into non-breaking inline-block spans glued to prefix letters and trailing punctuation."""
    escaped = esc(text)

    def repl(m):
        prefix = m.group(1) or ""
        underscores = m.group(2)
        suffix = m.group(3) or ""
        width_mm = max(21, round(len(underscores) * 1.8, 1))
        return f'<span class="nowrap">{prefix}<span class="blank" style="min-width:{width_mm}mm;">&nbsp;</span>{suffix}</span>'

    return re.sub(r"([A-Za-z]?)(_+)([.,?!]?)", repl, escaped)


def render_placeholder_para_html(text: str, blank_width_mm: float) -> str:
    parts = []
    for kind, val in split_placeholder_runs(text):
        if kind == "text":
            parts.append(esc(val))
        else:
            parts.append(
                f'<span class="nowrap">'
                f'<strong class="cloze-num">{esc(val)}</strong>'
                f'<span class="blank" style="min-width:{blank_width_mm}mm;">&nbsp;</span>'
                f'</span>'
            )
    return "".join(parts)


def build_html(spec: dict) -> str:
    header_parts = []
    if spec.get("eyebrow"):
        header_parts.append(f'<div class="eyebrow">{esc(spec["eyebrow"])}</div>')
    header_parts.append(f'<h1 class="title">{esc(spec["title"])}</h1>')
    if spec.get("meta"):
        header_parts.append(f'<div class="meta">{esc(spec["meta"])}</div>')
    if spec.get("show_student_info", False):
        stu = spec.get("student_line") or "班级：____________　　姓名：____________　　座号：________　　得分：________"
        header_parts.append(f'<div class="student-line">{esc(stu)}</div>')

    sections_html = []
    for s in spec.get("sections", []):
        stype = s["type"]
        sections_html.append(f'<h2 class="sec-head">{esc(s["heading"])}</h2>')
        if s.get("note"):
            sections_html.append(f'<div class="sec-note">{esc(s["note"])}</div>')

        if stype == "reading":
            for psg in s.get("passages", []):
                if psg.get("label"):
                    sections_html.append(f'<div class="psg-label">{esc(psg["label"])}</div>')
                if psg.get("title"):
                    sections_html.append(f'<div class="psg-title">{esc(psg["title"])}</div>')
                for p_txt in psg.get("paragraphs", []):
                    sections_html.append(f'<p class="psg-p">{esc(p_txt)}</p>')
                for q in psg.get("questions", []):
                    opts = q.get("options", [])
                    grid_cls = "mcq-opts-2col" if (len(opts) == 4 and all(len(o) <= 30 for o in opts)) else "mcq-opts-1col"
                    opts_html = "".join(f'<div class="mcq-opt">{esc(o)}</div>' for o in opts)
                    sections_html.append(
                        f'<div class="mcq-item">'
                        f'<div class="mcq-stem"><span class="num">{q["num"]}.</span>{esc(q["stem"])}</div>'
                        f'<div class="{grid_cls}">{opts_html}</div>'
                        f'</div>'
                    )

        elif stype == "seven_choose_five":
            for p_txt in s.get("paragraphs", []):
                sections_html.append(f'<p class="psg-p">{render_placeholder_para_html(p_txt, 16.0)}</p>')
            opt_items = "".join(f'<div class="scf-opt">{esc(o)}</div>' for o in s.get("options", []))
            sections_html.append(f'<div class="scf-box">{opt_items}</div>')

        elif stype == "cloze":
            for p_txt in s.get("paragraphs", []):
                sections_html.append(f'<p class="psg-p">{render_placeholder_para_html(p_txt, 12.0)}</p>')
            rows = []
            for q in s.get("questions", []):
                tds = f'<td class="cloze-qnum">{q["num"]}.</td>' + "".join(
                    f'<td>{esc(o)}</td>' for o in q.get("options", [])
                )
                rows.append(f"<tr>{tds}</tr>")
            sections_html.append(f'<table class="cloze-opts"><tbody>{"".join(rows)}</tbody></table>')

        elif stype == "single_sentence":
            for it in s.get("items", []):
                sections_html.append(
                    f'<div class="item"><span class="num">{it["num"]}.</span>{format_blanks_html(it["stem"])}</div>'
                )

        elif stype == "phrase_box":
            box = s.get("box", [])
            if box:
                box_rows = "\n".join(
                    "<tr>" + "".join(f"<td>{esc(cell)}</td>" for cell in row) + "</tr>"
                    for row in box
                )
                sections_html.append(f'<table class="phrase-box"><tbody>{box_rows}</tbody></table>')
            for it in s.get("items", []):
                sections_html.append(
                    f'<div class="item"><span class="num">{it["num"]}.</span>{format_blanks_html(it["stem"])}</div>'
                )

        elif stype == "complete_sentence":
            for it in s.get("items", []):
                cn_html = "".join(
                    f'<strong class="cn-hl">{esc(t)}</strong>' if b else esc(t)
                    for t, b in parse_cn_segments(it["cn"])
                )
                sections_html.append(
                    f'<div class="sec3-item">'
                    f'<div class="item"><span class="num">{it["num"]}.</span>{format_blanks_html(it["en"])}</div>'
                    f'<div class="cn-line">{cn_html}</div>'
                    f'</div>'
                )

        elif stype == "textbook_recite":
            if "paragraphs" in s:
                for p_txt in s["paragraphs"]:
                    sections_html.append(f'<p class="cloze-p">{render_placeholder_para_html(p_txt, 43.0)}</p>')
            else:
                for it in s.get("items", []):
                    sections_html.append(
                        f'<div class="item recite-item"><span class="num">{it["num"]}.</span>{format_blanks_html(it["stem"])}</div>'
                    )

        elif stype == "grammar_cloze":
            for p_txt in s.get("paragraphs", []):
                sections_html.append(f'<p class="cloze-p">{render_placeholder_para_html(p_txt, 28.8)}</p>')

        elif stype == "writing":
            sections_html.append(f'<div class="writing-prompt">{esc(s["prompt"])}</div>')
            if s.get("subtype") == "continuation":
                for p_txt in s.get("passage", []):
                    sections_html.append(f'<p class="psg-p">{esc(p_txt)}</p>')
                n_lines = int(s.get("lines", 9))
                lines_html = "".join('<div class="ruled-line"></div>' for _ in range(n_lines))
                sections_html.append(
                    f'<div class="starter-line">Paragraph 1: {esc(s.get("para1_starter", ""))}</div>'
                    f'<div class="ruled-block">{lines_html}</div>'
                    f'<div class="starter-line">Paragraph 2: {esc(s.get("para2_starter", ""))}</div>'
                    f'<div class="ruled-block">{lines_html}</div>'
                )
            else:
                n_lines = int(s.get("lines", 11))
                lines_html = "".join('<div class="ruled-line"></div>' for _ in range(n_lines))
                sections_html.append(f'<div class="ruled-block">{lines_html}</div>')

    # Answer Key HTML
    qa_groups, writing_groups = collect_answer_groups(spec.get("sections", []))
    ans_title = spec.get("answer_title", "参考答案与解析")
    ans_parts = [f'<h2 class="ans-title">{esc(ans_title)}</h2>']

    if qa_groups:
        ans_parts.append('<h3 class="ans-part">一、速查答案总览</h3>')
        for heading, _, cols, items in qa_groups:
            if not items:
                continue
            ans_parts.append(f'<h4 class="ans-tbl-label">{esc(heading)}</h4>')
            rows_html = []
            for r in range(0, len(items), cols):
                tds = []
                for c in range(cols):
                    idx = r + c
                    if idx < len(items):
                        num, ans, _ = items[idx]
                        tds.append(f'<td><strong>{num}.</strong> {esc(ans)}</td>')
                    else:
                        tds.append('<td></td>')
                rows_html.append("<tr>" + "".join(tds) + "</tr>")
            ans_parts.append(f'<table class="quick-ans"><tbody>{"".join(rows_html)}</tbody></table>')

        ans_parts.append('<h3 class="ans-part">二、逐题详细解析与考点点拨</h3>')
        for _, short_label, _, items in qa_groups:
            if not items:
                continue
            num_range = f"{items[0][0]}–{items[-1][0]}" if len(items) > 1 else f"{items[0][0]}"
            ans_parts.append(f'<h4 class="exp-sub">{esc(short_label)}（{esc(num_range)}）</h4>')
            for num, ans, exp in items:
                exp_tail = f" — {esc(exp)}" if exp else ""
                ans_parts.append(
                    f'<div class="exp-item"><span class="exp-num">{num}.</span><strong>{esc(ans)}</strong>{exp_tail}</div>'
                )

    if writing_groups:
        part_cn = "三" if qa_groups else "一"
        ans_parts.append(f'<h3 class="ans-part">{part_cn}、参考范文与写作指导</h3>')
        for w in writing_groups:
            ans_parts.append(f'<h4 class="exp-sub">{esc(clean_heading_label(w["heading"]))}</h4>')
            pts = w.get("scoring_points")
            if pts:
                if isinstance(pts, list):
                    for pt in pts:
                        ans_parts.append(f'<div class="w-point">• {esc(pt)}</div>')
                else:
                    ans_parts.append(f'<div class="w-point">{esc(pts)}</div>')
            if w.get("sample_title"):
                ans_parts.append(f'<div class="sample-title">{esc(w["sample_title"])}</div>')
            for sp in w.get("sample_paragraphs", []):
                ans_parts.append(f'<p class="sample-p">{esc(sp)}</p>')

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>{esc(spec["title"])}</title>
<style>
  @page {{
    size: A4 portrait;
    margin: 14.5mm 16mm 15.5mm 16mm;
    @bottom-center {{
      content: "第 " counter(page) " 页";
      font-family: "Songti SC", "STSong", "Times New Roman", serif;
      font-size: 8.8pt;
      color: #333333;
    }}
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
    background: #FFFFFF;
    font-family: "Times New Roman", "Songti SC", "STSong", serif;
    font-size: 10.5pt;
    line-height: 1.75;
  }}
  .nowrap {{
    white-space: nowrap;
  }}
  .header-block {{
    text-align: center;
    padding-bottom: 2.5mm;
    margin-bottom: 3.5mm;
    border-bottom: 1.2pt solid #000000;
    line-height: 1.3;
  }}
  .eyebrow {{
    font-size: 9pt;
    color: #333333;
    margin-bottom: 0.8mm;
  }}
  h1.title {{
    margin: 0 0 1.2mm 0;
    font-family: "PingFang SC", "Heiti SC", "STHeiti", sans-serif;
    font-size: 14.5pt;
    font-weight: 700;
    color: #000000;
    letter-spacing: 0.4px;
  }}
  .meta {{
    font-size: 9pt;
    color: #333333;
    margin-bottom: 0.8mm;
  }}
  .student-line {{
    font-size: 9.6pt;
    color: #000000;
    margin-top: 0.8mm;
  }}

  h2.sec-head {{
    font-family: "PingFang SC", "Heiti SC", "STHeiti", sans-serif;
    font-size: 10.6pt;
    font-weight: 700;
    color: #000000;
    line-height: 1.3;
    margin: 4.2mm 0 2mm 0;
    break-after: avoid;
    page-break-after: avoid;
  }}
  .sec-note {{
    font-size: 9.2pt;
    color: #333333;
    line-height: 1.3;
    margin: -1mm 0 2mm 0;
    break-after: avoid;
    page-break-after: avoid;
  }}

  .psg-label {{
    font-weight: 700;
    font-size: 10.5pt;
    line-height: 1.3;
    margin: 2mm 0 1mm 0;
    break-after: avoid;
  }}
  .psg-title {{
    text-align: center;
    font-weight: 700;
    font-size: 10.8pt;
    line-height: 1.3;
    margin: 1mm 0 1.8mm 0;
    break-after: avoid;
  }}
  .psg-p {{
    margin: 0 0 2mm 0;
    text-indent: 2em;
    line-height: 1.44;
    text-align: justify;
  }}
  .mcq-item {{
    margin-bottom: 2.2mm;
    line-height: 1.38;
    break-inside: avoid;
  }}
  .mcq-stem {{
    padding-left: 6.5mm;
    text-indent: -6.5mm;
    margin-bottom: 0.8mm;
  }}
  .mcq-opts-2col {{
    display: grid;
    grid-template-columns: 1fr 1fr;
    column-gap: 4mm;
    row-gap: 0.5mm;
    padding-left: 6.5mm;
    font-size: 10pt;
    line-height: 1.3;
  }}
  .mcq-opts-1col {{
    padding-left: 6.5mm;
    font-size: 10pt;
    line-height: 1.32;
  }}

  .scf-box {{
    border: 0.75pt solid #222222;
    padding: 2mm 3mm;
    margin: 2mm 0 3mm 0;
    line-height: 1.38;
    font-size: 10pt;
    break-inside: avoid;
  }}
  .scf-opt {{
    margin-bottom: 0.8mm;
  }}
  .scf-opt:last-child {{
    margin-bottom: 0;
  }}

  table.cloze-opts {{
    width: 100%;
    border-collapse: collapse;
    table-layout: fixed;
    margin: 1.5mm 0 2.5mm 0;
  }}
  table.cloze-opts tr {{
    break-inside: avoid;
  }}
  table.cloze-opts td {{
    padding: 0.8mm 1mm;
    font-size: 9.8pt;
    line-height: 1.3;
    vertical-align: top;
  }}
  table.cloze-opts td.cloze-qnum {{
    width: 8mm;
    font-weight: 700;
  }}

  .item {{
    padding-left: 6.5mm;
    text-indent: -6.5mm;
    line-height: 1.78;
    margin-bottom: 2.5mm;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .num {{
    font-family: "Times New Roman", serif;
    font-weight: 700;
    display: inline-block;
    min-width: 6.5mm;
    text-indent: 0;
  }}
  .blank {{
    display: inline-block;
    border-bottom: 0.8pt solid #000000;
    line-height: 1.0;
    vertical-align: -0.6mm;
    margin: 0 0.4mm;
  }}

  table.phrase-box {{
    width: 100%;
    border-collapse: collapse;
    table-layout: fixed;
    margin: 1.5mm 0 2.8mm 0;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  table.phrase-box td {{
    border: 0.75pt solid #222222;
    text-align: center;
    padding: 1.6mm 2mm;
    font-family: "Times New Roman", serif;
    font-size: 10.2pt;
    line-height: 1.25;
  }}

  .sec3-item {{
    margin-bottom: 3.2mm;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .sec3-item .item {{
    line-height: 1.75;
    margin-bottom: 1.0mm;
  }}
  .cn-line {{
    padding-left: 6.5mm;
    font-size: 9.5pt;
    color: #333333;
    line-height: 1.32;
  }}
  .cn-hl {{
    color: #000000;
    font-weight: 700;
  }}

  .cloze-p {{
    margin: 0 0 3.0mm 0;
    text-indent: 2em;
    line-height: 1.98;
    text-align: justify;
  }}
  .cloze-num {{
    font-family: "Times New Roman", serif;
    font-weight: 700;
    margin-right: 0.5mm;
  }}

  .writing-prompt {{
    line-height: 1.44;
    margin-bottom: 2.5mm;
  }}
  .starter-line {{
    font-weight: 700;
    line-height: 1.38;
    margin: 2.5mm 0 0.5mm 0;
    break-after: avoid;
  }}
  .ruled-block {{
    margin-bottom: 2.5mm;
  }}
  .ruled-line {{
    height: 8.8mm;
    border-bottom: 0.65pt solid #444444;
  }}

  .page-break {{
    break-before: page;
    page-break-before: always;
  }}
  .ans-section {{
    font-size: 9pt;
    line-height: 1.28;
  }}

  h2.ans-title {{
    margin: 0 0 2.2mm 0;
    padding-bottom: 1.6mm;
    text-align: center;
    font-family: "PingFang SC", "Heiti SC", "STHeiti", sans-serif;
    font-size: 13pt;
    font-weight: 700;
    border-bottom: 1pt solid #000000;
  }}
  h3.ans-part {{
    font-family: "PingFang SC", "Heiti SC", "STHeiti", sans-serif;
    font-size: 10.1pt;
    font-weight: 700;
    margin: 2.2mm 0 1.2mm 0;
    break-after: avoid;
  }}
  h4.ans-tbl-label {{
    font-size: 9pt;
    font-weight: 700;
    margin: 1.6mm 0 0.8mm 0;
    break-after: avoid;
  }}
  table.quick-ans {{
    width: 100%;
    border-collapse: collapse;
    table-layout: fixed;
    margin-bottom: 1.2mm;
    break-inside: avoid;
  }}
  table.quick-ans td {{
    border: 0.6pt solid #444444;
    padding: 0.85mm 1.5mm;
    font-size: 8.8pt;
    line-height: 1.2;
    vertical-align: top;
  }}

  h4.exp-sub {{
    font-family: "PingFang SC", "Heiti SC", "STHeiti", sans-serif;
    font-size: 9.4pt;
    font-weight: 700;
    margin: 2mm 0 0.9mm 0;
    break-after: avoid;
  }}
  .exp-item {{
    padding-left: 5.2mm;
    text-indent: -5.2mm;
    margin-bottom: 0.75mm;
    font-size: 8.85pt;
    line-height: 1.26;
    color: #222222;
    break-inside: avoid;
  }}
  .exp-num {{
    display: inline-block;
    min-width: 5.5mm;
    font-weight: 700;
    color: #000000;
    text-indent: 0;
  }}
  .w-point {{
    font-size: 8.9pt;
    line-height: 1.3;
    color: #222222;
    margin-bottom: 0.8mm;
  }}
  .sample-title {{
    font-weight: 700;
    font-size: 9.2pt;
    margin: 1.5mm 0 0.8mm 0;
    break-after: avoid;
  }}
  .sample-p {{
    margin: 0 0 1.2mm 0;
    text-indent: 1.8em;
    font-size: 9pt;
    line-height: 1.35;
  }}
</style>
</head>
<body>

<div class="header-block">
  {"".join(header_parts)}
</div>

{"".join(sections_html)}

<div class="page-break ans-section">
  {"".join(ans_parts)}
</div>

</body>
</html>
"""


def build_pdf(spec: dict, out_pdf: Path):
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_html = Path(tmpdir) / "exam.html"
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
    parser = argparse.ArgumentParser(description="生成仿福建师大附中风格高中英语试卷（DOCX + PDF）")
    parser.add_argument("spec_json", type=Path, help="试卷 JSON 路径")
    parser.add_argument("--out-dir", type=Path, required=True, help="输出目录")
    parser.add_argument("--stem", type=str, default="", help="输出文件名前缀（不含扩展名）")
    parser.add_argument("--docx-only", action="store_true", help="仅生成 DOCX，不生成 PDF")
    args = parser.parse_args()

    spec = json.loads(args.spec_json.read_text(encoding="utf-8"))
    stem = args.stem or spec["title"]
    build_docx(spec, args.out_dir / f"{stem}.docx")
    if not args.docx_only:
        build_pdf(spec, args.out_dir / f"{stem}.pdf")


if __name__ == "__main__":
    main()
