#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""查询内置人教版（2019）高中英语全套 7 册（必修 1–3 + 选择性必修 1–4）单词库。

用法示例：
  python3 query_vocab.py --list
  python3 query_vocab.py --unit-options 必修二 选必二
  python3 query_vocab.py 必修一 U1
  python3 query_vocab.py 选必二 U1 U2
  python3 query_vocab.py --multi "必修二:U1,U2" "选必二:U1"
"""

import argparse
import json
import re
from pathlib import Path

RES_DIR = Path(__file__).resolve().parent.parent / "resources" / "pep2019"

# (文件名, 完整中文名, 短前缀名, 别名列表)
BOOK_FILES = [
    ("01_必修第一册.json", "必修第一册", "必修一", ["必修一", "必修1", "必修第一册", "b1", "bx1", "1"]),
    ("02_必修第二册.json", "必修第二册", "必修二", ["必修二", "必修2", "必修第二册", "b2", "bx2", "2"]),
    ("03_必修第三册.json", "必修第三册", "必修三", ["必修三", "必修3", "必修第三册", "b3", "bx3", "3"]),
    ("04_选择性必修第一册.json", "选择性必修第一册", "选必一", ["选必一", "选修一", "选必1", "选修1", "选择性必修第一册", "选择性必修1", "xb1", "xx1", "4"]),
    ("05_选择性必修第二册.json", "选择性必修第二册", "选必二", ["选必二", "选修二", "选必2", "选修2", "选择性必修第二册", "选择性必修2", "xb2", "xx2", "5"]),
    ("06_选择性必修第三册.json", "选择性必修第三册", "选必三", ["选必三", "选修三", "选必3", "选修3", "选择性必修第三册", "选择性必修3", "xb3", "xx3", "6"]),
    ("07_选择性必修第四册.json", "选择性必修第四册", "选必四", ["选必四", "选修四", "选必4", "选修4", "选择性必修第四册", "选择性必修4", "xb4", "xx4", "7"]),
]

# 补全选必二~四缺失的官方英文单元主题名
EXTRA_THEMES = {
    "选择性必修第二册": {
        "Unit 1": "Science and Scientists",
        "Unit 2": "Bridging Cultures",
        "Unit 3": "Food and Culture",
        "Unit 4": "Journey Across a Vast Land",
        "Unit 5": "First Aid",
    },
    "选择性必修第三册": {
        "Unit 1": "Art",
        "Unit 2": "Healthy Lifestyle",
        "Unit 3": "Environmental Protection",
        "Unit 4": "Adversity and Courage",
        "Unit 5": "Poems",
    },
    "选择性必修第四册": {
        "Unit 1": "Science Fiction",
        "Unit 2": "Iconic Attractions",
        "Unit 3": "Sea Exploration",
        "Unit 4": "Sharing",
        "Unit 5": "Launching Your Career",
    },
}


def resolve_book(query: str) -> tuple[Path, str, str]:
    q = re.sub(r"[\s_\-·]+", "", query.strip().lower())
    for fname, cname, short_name, aliases in BOOK_FILES:
        if any(q == a.lower() for a in aliases) or cname in query:
            return RES_DIR / fname, cname, short_name
    raise SystemExit(f"未识别的册别：{query!r}。可选：必修一~三、选必一~四（或 b1~b3 / xb1~xb4）。")


def format_unit_label(cname: str, short_name: str, raw_title: str) -> str:
    ut = raw_title.strip()
    if "welcome" in ut.lower():
        return f"{short_name} Welcome Unit · 预备单元"
    m = re.match(r"^Unit\s*(\d+)(?:\s+(.*))?$", ut, flags=re.IGNORECASE)
    if m:
        num = m.group(1)
        theme = (m.group(2) or "").strip() or EXTRA_THEMES.get(cname, {}).get(f"Unit {num}", "")
        return f"{short_name} U{num}" + (f" · {theme}" if theme else "")
    return f"{short_name} {ut}"


def match_unit(unit_title: str, query: str) -> bool:
    ut = unit_title.strip().lower()
    q = query.strip().lower()
    if q in ("welcome", "welcomeunit", "wu", "u0", "0"):
        return "welcome" in ut
    m = re.fullmatch(r"(?:unit\s*|u)?(\d+)", q)
    if m:
        num = m.group(1)
        return bool(re.match(rf"^unit\s*{re.escape(num)}(?:\b|\s|$)", ut))
    return q == ut or ut.startswith(q)


def list_all():
    total_units = 0
    total_words = 0
    print("人教版（2019）高中英语全套 7 册内置词库目录：")
    for fname, cname, short_name, _ in BOOK_FILES:
        data = json.loads((RES_DIR / fname).read_text(encoding="utf-8"))
        units = data.get("units", [])
        w_cnt = sum(len(u.get("words", [])) for u in units)
        total_units += len(units)
        total_words += w_cnt
        u_desc = ", ".join(
            f"{format_unit_label(cname, short_name, u.get('title', '')).replace(short_name + ' ', '')}({len(u.get('words', []))})"
            for u in units
        )
        print(f"- {short_name}（{cname}）：{len(units)} 单元，{w_cnt} 词  [{u_desc}]")
    print(f"合计：{len(BOOK_FILES)} 册，{total_units} 个单元，{total_words} 条词汇。")


def show_unit_options(books: list[str], as_json: bool = False):
    grouped = []
    for b in books:
        fpath, cname, short_name = resolve_book(b)
        data = json.loads(fpath.read_text(encoding="utf-8"))
        opts = []
        for u in data.get("units", []):
            label = format_unit_label(cname, short_name, u.get("title", ""))
            opts.append(f"{label}（{len(u.get('words', []))}词）")
        grouped.append({"book": short_name, "full_name": cname, "options": opts})

    if as_json:
        print(json.dumps(grouped, ensure_ascii=False, indent=2))
        return

    for g in grouped:
        print(f"[{g['book']}]")
        for opt in g["options"]:
            print(f"  - {opt}")


def print_units(book_query: str, unit_queries: list[str], as_json: bool = False):
    fpath, cname, short_name = resolve_book(book_query)
    data = json.loads(fpath.read_text(encoding="utf-8"))
    units = data.get("units", [])

    if not unit_queries:
        print(f"{short_name}（{cname}，共 {len(units)} 单元）：")
        for u in units:
            label = format_unit_label(cname, short_name, u.get("title", ""))
            print(f"  - {label}：{len(u.get('words', []))} 词")
        return

    selected = []
    for q in unit_queries:
        hits = [u for u in units if match_unit(u.get("title", ""), q)]
        if not hits:
            avail = ", ".join(format_unit_label(cname, short_name, u.get("title", "")) for u in units)
            raise SystemExit(f"{cname} 中未找到单元 {q!r}。可选：{avail}")
        for h in hits:
            if h not in selected:
                selected.append(h)

    if as_json:
        print(json.dumps({"book": cname, "short_name": short_name, "units": selected}, ensure_ascii=False, indent=2))
        return

    for u in selected:
        words = u.get("words", [])
        label = format_unit_label(cname, short_name, u.get("title", ""))
        print(f"=== {label}（共 {len(words)} 词条）===")
        for idx, w in enumerate(words, 1):
            print(f"{idx:02d}. {w.get('en', '')}  {w.get('phonetic', '')}  |  {w.get('zh', '')}")


def run_multi(specs: list[str], as_json: bool = False):
    results = []
    for spec in specs:
        if ":" in spec:
            book_part, unit_part = spec.split(":", 1)
            unit_queries = [x.strip() for x in unit_part.split(",") if x.strip()]
        else:
            book_part, unit_queries = spec.strip(), []
        fpath, cname, short_name = resolve_book(book_part)
        data = json.loads(fpath.read_text(encoding="utf-8"))
        units = data.get("units", [])
        if not unit_queries:
            selected = units
        else:
            selected = []
            for q in unit_queries:
                hits = [u for u in units if match_unit(u.get("title", ""), q)]
                if not hits:
                    avail = ", ".join(format_unit_label(cname, short_name, u.get("title", "")) for u in units)
                    raise SystemExit(f"{cname} 中未找到单元 {q!r}。可选：{avail}")
                for h in hits:
                    if h not in selected:
                        selected.append(h)
        for u in selected:
            results.append({
                "book": cname,
                "short_name": short_name,
                "label": format_unit_label(cname, short_name, u.get("title", "")),
                "unit": u,
            })

    if as_json:
        print(json.dumps(results, ensure_ascii=False, indent=2))
        return

    for item in results:
        words = item["unit"].get("words", [])
        print(f"=== {item['label']}（共 {len(words)} 词条）===")
        for idx, w in enumerate(words, 1):
            print(f"{idx:02d}. {w.get('en', '')}  {w.get('phonetic', '')}  |  {w.get('zh', '')}")


def main():
    parser = argparse.ArgumentParser(description="检索内置人教版高中英语全套单词库")
    parser.add_argument("--list", action="store_true", help="列出全套 7 册 36 单元目录与词数统计")
    parser.add_argument("--unit-options", nargs="+", metavar="BOOK", help="按所选册别输出带册别前缀的弹窗单元选项")
    parser.add_argument("--multi", nargs="+", metavar="BOOK:U1,U2", help="跨册批量查询多个单元（如：\"必修二:U1,U2\" \"选必二:U1\"）")
    parser.add_argument("book", nargs="?", help="册别（如：必修一、必修2、选必二、选修四）")
    parser.add_argument("units", nargs="*", help="单元（如：U1、Unit 2、Welcome；留空则输出整册各单元摘要）")
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出")
    args = parser.parse_args()

    if args.unit_options:
        show_unit_options(args.unit_options, as_json=args.json)
        return
    if args.multi:
        run_multi(args.multi, as_json=args.json)
        return
    if args.list or not args.book:
        list_all()
        return

    print_units(args.book, args.units, as_json=args.json)


if __name__ == "__main__":
    main()
