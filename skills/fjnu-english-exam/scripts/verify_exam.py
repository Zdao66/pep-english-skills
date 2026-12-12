#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Validate generated Word (.docx) exam against its spec JSON."""

import argparse
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


def extract_expected_numbers(spec: dict):
    nums = []
    writings = []
    for sec in spec.get("sections", []):
        stype = sec["type"]
        if stype == "reading":
            for psg in sec.get("passages", []):
                for q in psg.get("questions", []):
                    nums.append(int(q["num"]))
        elif stype in ("seven_choose_five", "grammar_cloze"):
            for a in sec.get("answers", []):
                nums.append(int(a["num"]))
        elif stype == "cloze":
            for q in sec.get("questions", []):
                nums.append(int(q["num"]))
        elif stype in ("single_sentence", "phrase_box", "complete_sentence"):
            for it in sec.get("items", []):
                nums.append(int(it["num"]))
        elif stype == "textbook_recite":
            if "answers" in sec:
                for a in sec["answers"]:
                    nums.append(int(a["num"]))
            else:
                for it in sec.get("items", []):
                    nums.append(int(it["num"]))
        elif stype == "writing":
            writings.append(sec)
    return nums, writings


def main():
    parser = argparse.ArgumentParser(description="Verify generated FJNU-style exam DOCX against JSON spec")
    parser.add_argument("docx_path", type=Path)
    parser.add_argument("spec_json", type=Path)
    args = parser.parse_args()

    errors = []
    if not args.docx_path.exists():
        print(f"FAIL: DOCX not found: {args.docx_path}", file=sys.stderr)
        sys.exit(1)

    doc = Document(str(args.docx_path))
    spec = json.loads(args.spec_json.read_text(encoding="utf-8"))
    ans_title = spec.get("answer_title", "参考答案与解析")

    paras = [p.text for p in doc.paragraphs]
    try:
        ans_idx = next(i for i, t in enumerate(paras) if ans_title in t)
    except StopIteration:
        print(f"FAIL: Answer title '{ans_title}' not found in DOCX paragraphs.", file=sys.stderr)
        sys.exit(1)

    has_page_break = any(
        len(p._p.findall(".//" + qn("w:br"))) > 0
        for p in doc.paragraphs[:ans_idx]
    )
    if not has_page_break:
        errors.append(f"Missing hard page break before '{ans_title}'")

    student_paras_text = "\n".join(paras[:ans_idx])
    student_tables_text = "\n".join(
        cell.text
        for tbl in doc.tables
        for row in tbl.rows
        for cell in row.cells
    )
    # Check raw {num} placeholders did not leak into student text
    leaked = re.findall(r"\{\d+\}", student_paras_text)
    if leaked:
        errors.append(f"Raw placeholder braces leaked into student DOCX: {leaked[:5]}")

    all_doc_text = "\n".join(paras) + "\n" + student_tables_text
    for banned_tag in ("[黑体]", "[非黑体]", "[白体]"):
        if banned_tag in all_doc_text:
            errors.append(f"Internal vocab tag leaked into DOCX: {banned_tag}")

    answer_paras_text = "\n".join(paras[ans_idx:])

    expected_nums, writings = extract_expected_numbers(spec)
    student_combined = student_paras_text + "\n" + student_tables_text
    missing_student = [
        n for n in expected_nums
        if not re.search(rf"(?<!\d){n}(?:\.|[\s_])", student_combined)
    ]
    missing_table = [
        n for n in expected_nums
        if not re.search(rf"(?<!\d){n}\.", student_tables_text)
    ]
    missing_exp = [
        n for n in expected_nums
        if not re.search(rf"(?<!\d){n}\.", answer_paras_text)
    ]

    if missing_student:
        errors.append(f"Missing item numbers in student section: {missing_student}")
    if missing_table:
        errors.append(f"Missing item numbers in quick-answer tables: {missing_table}")
    if missing_exp:
        errors.append(f"Missing item numbers in detailed explanations: {missing_exp}")

    for w in writings:
        for sp in w.get("sample_paragraphs", []):
            snippet = sp.strip()[:30]
            if snippet and snippet not in answer_paras_text:
                errors.append(f"Missing writing sample paragraph snippet: {snippet!r}")

    if errors:
        for err in errors:
            print(f"FAIL: {err}", file=sys.stderr)
        sys.exit(1)

    print(
        f"PASS: sections={len(spec.get('sections', []))}, "
        f"numbered_items={len(expected_nums)}, "
        f"writing_sections={len(writings)}, "
        f"hard_page_break=True"
    )


if __name__ == "__main__":
    main()
