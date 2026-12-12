#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Deterministic single-popup wizard payload builder for fjnu-english-exam.

Supports both DeepSeek Harness (`--format dsh`, default, `ask_user_question`
schema) and generic clients (`--format generic`, `ask_question` schema) so
users can select cross-book units + vocab scope + section types + FJNU-native volume +
difficulty in ONE popup, with identical card structure across models.

Usage examples:
  python3 build_wizard.py
  python3 build_wizard.py --format dsh
  python3 build_wizard.py --format generic --books 选必一 选必二
  python3 build_wizard.py --format dsh --skip units,difficulty
"""

import argparse
import json
import re
import sys

BOOK_CATALOG = [
    (
        "必修一",
        ["必修一", "必修1", "必修第一册", "b1", "bx1", "1"],
        [
            "必修一 Welcome Unit · 预备单元",
            "必修一 U1 · Teenage Life",
            "必修一 U2 · Travelling Around",
            "必修一 U3 · Sports and Fitness",
            "必修一 U4 · Natural Disasters",
            "必修一 U5 · Languages Around the World",
        ],
    ),
    (
        "必修二",
        ["必修二", "必修2", "必修第二册", "b2", "bx2", "2"],
        [
            "必修二 U1 · Cultural Heritage",
            "必修二 U2 · Wildlife Protection",
            "必修二 U3 · The Internet",
            "必修二 U4 · History and Traditions",
            "必修二 U5 · Music",
        ],
    ),
    (
        "必修三",
        ["必修三", "必修3", "必修第三册", "b3", "bx3", "3"],
        [
            "必修三 U1 · Festivals and Celebrations",
            "必修三 U2 · Morals and Virtues",
            "必修三 U3 · Diverse Cultures",
            "必修三 U4 · Space Exploration",
            "必修三 U5 · The Value of Money",
        ],
    ),
    (
        "选必一",
        ["选必一", "选修一", "选必1", "选修1", "选择性必修第一册", "选择性必修1", "xb1", "xx1", "4"],
        [
            "选必一 U1 · People of Achievement",
            "选必一 U2 · Looking into the Future",
            "选必一 U3 · Fascinating Parks",
            "选必一 U4 · Body Language",
            "选必一 U5 · Working the Land",
        ],
    ),
    (
        "选必二",
        ["选必二", "选修二", "选必2", "选修2", "选择性必修第二册", "选择性必修2", "xb2", "xx2", "5"],
        [
            "选必二 U1 · Science and Scientists",
            "选必二 U2 · Bridging Cultures",
            "选必二 U3 · Food and Culture",
            "选必二 U4 · Journey Across a Vast Land",
            "选必二 U5 · First Aid",
        ],
    ),
    (
        "选必三",
        ["选必三", "选修三", "选必3", "选修3", "选择性必修第三册", "选择性必修3", "xb3", "xx3", "6"],
        [
            "选必三 U1 · Art",
            "选必三 U2 · Healthy Lifestyle",
            "选必三 U3 · Environmental Protection",
            "选必三 U4 · Adversity and Courage",
            "选必三 U5 · Poems",
        ],
    ),
    (
        "选必四",
        ["选必四", "选修四", "选必4", "选修4", "选择性必修第四册", "选择性必修4", "xb4", "xx4", "7"],
        [
            "选必四 U1 · Science Fiction",
            "选必四 U2 · Iconic Attractions",
            "选必四 U3 · Sea Exploration",
            "选必四 U4 · Sharing",
            "选必四 U5 · Launching Your Career",
        ],
    ),
]

BOOK_MAP = {name: units for name, _, units in BOOK_CATALOG}

DEFAULT_UNIT_GROUPS = [
    ("bx_units", "必修一～三", "【必修一～三】要考查哪些单元？", ["必修一", "必修二", "必修三"]),
    ("xb12_units", "选必一～二", "【选必一～二】要考查哪些单元？", ["选必一", "选必二"]),
    ("xb34_units", "选必三～四", "【选必三～四】要考查哪些单元？", ["选必三", "选必四"]),
]

GENERIC_CONFIG_TEMPLATES = {
    "vocab_scope": {
        "question": "词汇与拼写考查是否包含教材非黑体（白体）词？",
        "is_multi_select": False,
        "options": [
            "(Recommended) 仅黑体课标核心词（单句拼写与词形转换仅考教材黑体课标词）",
            "包含非黑体词（全单元含白体拓展词一并考查）",
        ],
    },
    "sections": {
        "question": "本次试卷包含哪些题型板块？",
        "is_multi_select": True,
        "options": [
            "(Recommended) 单句拼写与语法填空",
            "(Recommended) 动词短语选词填空",
            "(Recommended) 根据中文意思完成句子",
            "(Recommended) 语篇语法填空",
            "课文背诵填空",
            "阅读理解",
            "阅读七选五",
            "完形填空",
            "应用文写作",
            "读后续写",
        ],
    },
    "volume": {
        "question": "各板块题量偏好？",
        "is_multi_select": False,
        "options": [
            "(Recommended) 与附中原题量一致（单句16–18题、短语8题、完成句子8题、课文10–13空、语篇10空等）",
            "偏少 / 轻量快练（约为附中原题量的 60%–70%，适合随堂小测）",
            "偏多 / 加量刷题（约为附中原题量的 130%–150%，适合阶段强化）",
        ],
    },
    "difficulty": {
        "question": "难度倾向？",
        "is_multi_select": False,
        "options": [
            "(Recommended) 附中标准（紧扣名校考纲、语境变形与报刊语境）",
            "基础过关（偏重课内原词、基础词形与显性词块）",
            "拔高冲刺（强化熟词生义、复杂非谓语与长难句从句）",
        ],
    },
}

DSH_CONFIG_TEMPLATES = {
    "vocab_scope": {
        "id": "vocab_scope",
        "header": "词汇范围",
        "question": "词汇与拼写考查是否包含教材非黑体（白体）词？",
        "multi_select": False,
        "options": [
            {
                "label": "仅黑体课标核心词（推荐）",
                "description": "单句拼写、词形转换与完成句子仅考教材黑体课标词，不默写非黑体认知词",
            },
            {
                "label": "包含非黑体词（全单元覆盖）",
                "description": "教材白体拓展词也纳入词汇与拼写考查范围",
            },
        ],
    },
    "sections": {
        "id": "sections",
        "header": "题型板块",
        "question": "本次试卷包含哪些题型板块？",
        "multi_select": True,
        "options": [
            {"label": "单句拼写与语法填空（推荐）"},
            {"label": "动词短语选词填空（推荐）"},
            {"label": "根据中文意思完成句子（推荐）"},
            {"label": "语篇语法填空（推荐）"},
            {"label": "课文背诵填空"},
            {"label": "阅读理解"},
            {"label": "阅读七选五"},
            {"label": "完形填空"},
            {"label": "应用文写作"},
            {"label": "读后续写"},
        ],
    },
    "volume": {
        "id": "volume",
        "header": "题量偏好",
        "question": "各板块题量偏好？",
        "multi_select": False,
        "options": [
            {
                "label": "与附中原题量一致（推荐）",
                "description": "单句16–18题、短语8题、完成句子8题、课文10–13空、语篇10空等",
            },
            {
                "label": "偏少 / 轻量快练",
                "description": "约为附中原题量的 60%–70%，适合随堂小测",
            },
            {
                "label": "偏多 / 加量刷题",
                "description": "约为附中原题量的 130%–150%，适合阶段强化",
            },
        ],
    },
    "difficulty": {
        "id": "difficulty",
        "header": "难度倾向",
        "question": "难度倾向？",
        "multi_select": False,
        "options": [
            {
                "label": "附中标准（推荐）",
                "description": "紧扣名校考纲、语境变形与报刊语境",
            },
            {
                "label": "基础过关",
                "description": "偏重课内原词、基础词形与显性词块",
            },
            {
                "label": "拔高冲刺",
                "description": "强化熟词生义、复杂非谓语与长难句从句",
            },
        ],
    },
}

VALID_SKIP_KEYS = {"units", "bx_units", "xb12_units", "xb34_units", "vocab_scope", "sections", "volume", "difficulty"}


def resolve_book(query: str) -> tuple[str, list[str]]:
    q = re.sub(r"[\s_\-·]+", "", query.strip().lower())
    for short_name, aliases, units in BOOK_CATALOG:
        if any(q == a.lower() for a in aliases):
            return short_name, units
    raise SystemExit(f"未识别的册别：{query!r}。可选：必修一~三、选必一~四。")


def make_unit_question(fmt: str, q_id: str, header: str, title: str, options: list[str]) -> dict:
    if fmt == "dsh":
        return {
            "id": q_id,
            "header": header,
            "question": title,
            "multi_select": True,
            "options": [{"label": opt} for opt in options],
        }
    return {
        "question": title,
        "is_multi_select": True,
        "options": options,
    }


def build_payload(fmt: str, book_queries: list[str] | None, skip_keys: set[str]) -> dict:
    questions = []

    if "units" not in skip_keys:
        if book_queries:
            resolved = []
            seen = set()
            for b in book_queries:
                short_name, units = resolve_book(b)
                if short_name not in seen:
                    seen.add(short_name)
                    resolved.append((short_name, units))

            if len(resolved) <= 2:
                merged_options = []
                for _, units in resolved:
                    merged_options.extend(units)
                questions.append(
                    make_unit_question(fmt, "units", "考查单元", "请勾选本次试卷要考查的单元", merged_options)
                )
            else:
                for idx, (short_name, units) in enumerate(resolved, 1):
                    questions.append(
                        make_unit_question(
                            fmt,
                            f"units_{idx}",
                            short_name,
                            f"请勾选【{short_name}】要考查的单元",
                            units,
                        )
                    )
        else:
            for key, header, title, book_names in DEFAULT_UNIT_GROUPS:
                if key in skip_keys:
                    continue
                opts = ["本组不考"]
                for bname in book_names:
                    opts.extend(BOOK_MAP[bname])
                questions.append(make_unit_question(fmt, key, header, title, opts))

    cfg_map = DSH_CONFIG_TEMPLATES if fmt == "dsh" else GENERIC_CONFIG_TEMPLATES
    for key in ("vocab_scope", "sections", "volume", "difficulty"):
        if key not in skip_keys:
            questions.append(cfg_map[key])

    return {"questions": questions}


def main():
    parser = argparse.ArgumentParser(description="生成 fjnu-english-exam 单弹窗载荷（支持 dsh / generic）")
    parser.add_argument(
        "--format",
        choices=("dsh", "generic"),
        default="dsh",
        help="输出格式：dsh (DeepSeek Harness ask_user_question, 默认) 或 generic (通用 ask_question)",
    )
    parser.add_argument(
        "--books",
        nargs="+",
        metavar="BOOK",
        help="若用户已指定册别，仅展示指定册别的单元卡（无本组不考）",
    )
    parser.add_argument(
        "--skip",
        type=str,
        default="",
        help="逗号分隔要跳过的维度（units,bx_units,xb12_units,xb34_units,vocab_scope,sections,volume,difficulty）",
    )
    args = parser.parse_args()

    skip_keys = {x.strip().lower() for x in args.skip.split(",") if x.strip()}
    unknown = skip_keys - VALID_SKIP_KEYS
    if unknown:
        print(f"未知的 --skip 键：{sorted(unknown)}", file=sys.stderr)
        sys.exit(2)

    payload = build_payload(args.format, args.books, skip_keys)
    print(json.dumps(payload, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
