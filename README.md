# PEP High School English Skills

**English** | [简体中文](./README.zh-CN.md)

> The Affiliated High School of Fujian Normal University (FJNU) has officially entered the Great AI Era—teachers use AI to grade papers, assign homework, make slides, and run AI learning analytics on AI-compiled data… Honestly, there's nothing wrong with that. So I had AI reverse-engineer FJNU's English exam patterns and built this skill so an AI agent can generate practice papers in the school's exact style. As everyone knows, FJNU loves testing basic drills, subjective questions, and rote dictation that are basically deadweight for the actual Gaokao—and those questions drove me crazy. So I built this skill to make reviewing easier.

Agent Skills for **DeepSeek Harness** and any AI agent compatible with the `SKILL.md` specification. Built for Chinese senior high school English teachers and learners, bundling the full **PEP (2019) Senior High English vocabulary corpus across 7 books and 36 units (Compulsory 1–3 & Selective Compulsory 1–4, 2,622 entries, with official PDF-verified bold vs. non-bold curriculum tags: 1,783 bold core entries)**.

## Included Skills

| Skill | Typical Prompts | Key Capabilities |
|---|---|---|
| [`english-vocab-quiz`](./skills/english-vocab-quiz/SKILL.md) | `出一份默写` / `出选必二 U2 单词默写` | Two-step interactive book/unit picker that asks whether to include non-bold recognition words (`--bold-only` for bold core words recommended by default, or full-unit inclusion on request); merges word families into headword + derivative clues without leaking roots; auto-pagination; print-ready B&W Word (`.docx`) + identical-layout PDF (`.pdf`) + two-column answer key |
| [`fjnu-english-exam`](./skills/fjnu-english-exam/SKILL.md) | `出一份卷子` / `仿附中出卷` | FJNU-style (Fujian Normal University Affiliated High School) unit/midterm/final exam generator; single-popup cross-book unit/vocab-scope (whether to include non-bold words; bold core words recommended)/section/volume/difficulty wizard; covers Paper I (Reading, 7-choose-5, Cloze) and Paper II (Single-sentence spelling & grammar, Phrase bank, Sentence completion, Textbook recitation, Grammar cloze, Practical writing & Continuation writing); includes quick-check answer table, per-item explanations, and model essays |

## Repository Structure

```text
pep-english-skills/
├── README.md                     # English documentation
├── README.zh-CN.md               # Chinese documentation
└── skills/
    ├── english-vocab-quiz/
    │   ├── SKILL.md
    │   ├── examples/
    │   ├── resources/pep2019/    # PEP (2019) 7 books, 36 units vocabulary JSON
    │   └── scripts/
    │       ├── query_vocab.py    # Vocabulary query (single/multi-book & picker options)
    │       ├── generate_quiz.py  # Word .docx + Chrome print-ready .pdf generator
    │       ├── verify_quiz.py    # Pagination, border, anti-leak & line-width verifier
    │       └── pdf_to_png.swift  # macOS PDF-to-PNG renderer (optional visual QA)
    └── fjnu-english-exam/
        ├── SKILL.md
        ├── examples/
        ├── references/fjnu_paper_blueprint.md
        └── scripts/
            ├── build_wizard.py   # Single-popup wizard payload builder (--format dsh / generic)
            ├── generate_exam.py  # Word .docx + Chrome print-ready .pdf generator
            ├── verify_exam.py    # Exam completeness & hard-page-break verifier
            └── pdf_to_png.swift  # macOS PDF-to-PNG renderer (optional visual QA)
```

## Prerequisites

- **Python 3** + **`python-docx`**: `pip install python-docx` (pre-installed in the DeepSeek Harness default Python runtime)
- **Google Chrome**: Used to export print-ready PDFs from rendered HTML (defaults to `/Applications/Google Chrome.app/Contents/MacOS/Google Chrome` on macOS)
- **macOS `swift` (optional)**: Only needed when running `pdf_to_png.swift` for page-by-page PNG visual inspection

## Installation

`fjnu-english-exam` invokes `../english-vocab-quiz/scripts/query_vocab.py` via sibling directory structure, so copy both directories under `skills/` together:

### 1. Workspace-Scoped (Recommended)
- **DeepSeek Harness**: Copy to `<your-workspace>/.dsh/skills/`
- **Generic Agent Skills**: Copy to `<your-workspace>/.agents/skills/`

```bash
git clone https://github.com/Zdao66/pep-english-skills.git
cp -R pep-english-skills/skills/* <your-workspace>/.dsh/skills/      # DeepSeek Harness
cp -R pep-english-skills/skills/* <your-workspace>/.agents/skills/   # Generic Agent Skills
```

### 2. Global Installation
- **DeepSeek Harness**: Copy to `~/.dsh/skills/`
- **Generic Agent Skills**: Copy to `~/.agents/skills/`

## Usage Examples

- Vocabulary dictation: `出一份默写` or `出选必二 U2 单词默写` (or `/english-vocab-quiz` in DeepSeek Harness)
- FJNU-style exam: `出一份卷子` or `出选必一 U5 + 选必二 U1 的附中风格测试卷` (or `/fjnu-english-exam` in DeepSeek Harness)
