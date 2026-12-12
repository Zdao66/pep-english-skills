#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""通用单词小测 DOCX 校验脚本：支持任意词量多页自动分页校验。"""

import argparse
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).parent))
import generate_quiz as gen


def visual_units(text: str) -> float:
    return sum(0.52 if ord(ch) < 128 else 1.0 for ch in text)


def verify(docx_path: Path, spec_path: Path):
    assert docx_path.exists(), f"Missing DOCX: {docx_path}"
    spec = gen.load_spec(spec_path)
    doc = Document(docx_path)

    student_pages = gen.split_student_pages(spec["items"], spec["page1_count"])
    ans_pages = gen.split_answer_pages(len(spec["items"]))
    total_pages = len(student_pages) + len(ans_pages)
    expected_breaks = total_pages - 1
    expected_tables = total_pages

    br_count = 0
    for p in doc.paragraphs:
        if p.paragraph_format.page_break_before:
            br_count += 1
        pPr = p._p.find(qn("w:pPr"))
        assert pPr is None or pPr.find(qn("w:pBdr")) is None, "禁止在段落添加下划线或边框"
        for r in p.runs:
            for br in r._r.findall(qn("w:br")):
                if br.get(qn("w:type")) == "page":
                    br_count += 1
    assert br_count == expected_breaks, f"分页数不符：期望 {expected_breaks}，实际 {br_count}"

    assert doc.paragraphs[0].text == spec["title"], f"标题不符：{doc.paragraphs[0].text}"
    assert len(doc.tables) == expected_tables, f"表格数不符：期望 {expected_tables}，实际 {len(doc.tables)}"
    doc_grid = doc.sections[0]._sectPr.find(qn("w:docGrid"))
    assert doc_grid is not None and doc_grid.get(qn("w:linePitch")) is None, "必须关闭节文档网格 linePitch"

    all_text = [p.text for p in doc.paragraphs] + [
        c.text for t in doc.tables for r in t.rows for c in r.cells
    ]
    joined = "\n".join(all_text)
    for banned in ("→", "—", "[黑体]", "[非黑体]", "[白体]"):
        assert banned not in joined, f"发现禁止字符或内部标签：{banned}"

    for t_idx, (s_idx, e_idx) in enumerate(student_pages):
        tbl = doc.tables[t_idx]
        tbl_borders = {
            el.tag.split("}")[-1]: el.get(qn("w:val"))
            for el in tbl._tbl.tblPr.find(qn("w:tblBorders"))
        }
        for edge in ("top", "left", "bottom", "right"):
            assert tbl_borders.get(edge) == "single", f"Page {t_idx+1} 表格外框 {edge} 必须为 single"
        entries = gen.expand_table_entries(spec["items"], s_idx, e_idx)
        assert len(tbl.rows) == len(entries)
        total_rows = len(entries)
        for r_i, (row, ent) in enumerate(zip(tbl.rows, entries)):
            assert row._tr.trPr.find(qn("w:cantSplit")) is not None, f"Page {t_idx+1} Row {r_i} 缺少 w:cantSplit"
            trH = row._tr.trPr.find(qn("w:trHeight"))
            assert trH is not None and trH.get(qn("w:val")) == "620" and trH.get(qn("w:hRule")) == "exact", "每行必须固定为 31pt (620 dxa, exact)"
            assert row.cells[1].paragraphs[0]._p.pPr.find(qn("w:snapToGrid")) is not None, f"Page {t_idx+1} Row {r_i} 缺少 snapToGrid=0"
            w_left = row.cells[2].text.strip()
            w_right = row.cells[5].text.strip()
            if w_left:
                assert w_left == "_" * 17
            if w_right:
                assert w_right == "_" * 17

            b0 = {el.tag.split("}")[-1]: el.get(qn("w:val")) for el in row.cells[0]._tc.tcPr.find(qn("w:tcBorders"))}
            b5 = {el.tag.split("}")[-1]: el.get(qn("w:val")) for el in row.cells[5]._tc.tcPr.find(qn("w:tcBorders"))}
            assert b0["left"] == "single" and b5["right"] == "single"
            exp_top = "single" if r_i == 0 else ("dashed" if ent["top_edge"] else "none")
            exp_bot = "single" if r_i == total_rows - 1 else ("dashed" if ent["bottom_edge"] else "none")
            assert b0["top"] == exp_top, f"Page {t_idx+1} Row {r_i} top border {b0['top']} != {exp_top}"
            assert b0["bottom"] == exp_bot, f"Page {t_idx+1} Row {r_i} bottom border {b0['bottom']} != {exp_bot}"

            stripped = row.cells[4].text
            for tok in ("adj.", "adv.", "vt.", "vi.", "v.", "n."):
                stripped = stripped.replace(tok, "")
            assert not any(ch.isascii() and ch.isalpha() for ch in stripped), f"词性转换栏疑似泄题：{row.cells[4].text}"

            if ent["has_wb"]:
                u_l = visual_units(f"{ent['pos']} {ent['zh']}")
                assert u_l <= 12.4, f"左栏释义过长可能折行 ({u_l:.1f}): {ent['pos']} {ent['zh']}"
            if ent["has_db"]:
                u_r = visual_units(f"{ent['dpos']} {ent['dzh']}")
                assert u_r <= 13.5, f"右栏释义过长可能折行 ({u_r:.1f}): {ent['dpos']} {ent['dzh']}"

    for a_idx in range(len(student_pages), expected_tables):
        atbl = doc.tables[a_idx]
        for r_i, row in enumerate(atbl.rows):
            assert row._tr.trPr.find(qn("w:cantSplit")) is not None, f"Answer table {a_idx+1} Row {r_i} 缺少 w:cantSplit"

    print(
        f"VERIFIED_OK: {docx_path.name} "
        f"({total_pages} pages = {len(student_pages)} quiz + {len(ans_pages)} ans, {len(spec['items'])} items)"
    )


def main():
    parser = argparse.ArgumentParser(description="校验单词默写小测 DOCX")
    parser.add_argument("docx_path", type=Path)
    parser.add_argument("spec_json", type=Path)
    args = parser.parse_args()
    verify(args.docx_path, args.spec_json)


if __name__ == "__main__":
    main()
