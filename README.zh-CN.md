# PEP High School English Skills（人教版高中英语出卷与单词默写 Skills）

[English](./README.md) | **简体中文**

> 福建师范大学附属中学已进入大ai时代，老师用ai改卷、用ai布置作业、用ai做ppt、用ai统计的数据给学生做ai学情分析……诚然，这并没有什么不好，因此我让ai扒了福建师大附中的英语出题规律，做了这样一个skill，让ai agent能够仿照附中的题型出一份卷子。众所周知，附中最喜欢考高考从来都是滚木的基础题、主观题，乃至背默，如此题目让本人痛苦不堪，因此本人做了这样一个skill，方便复习。

面向 **DeepSeek Harness** 及其他兼容 `SKILL.md` 规范的 AI Agent 的高中英语教学辅助技能包，内置**人教版（2019）高中英语必修 1–3 + 选择性必修 1–4 共 7 册 36 单元词库（2,622 词条，已按官方教材 PDF 字体精确标注黑体课标词 1,783 条与非黑体认知词）**。

## 包含技能

| Skill | 触发场景 | 核心能力 |
|---|---|---|
| [`english-vocab-quiz`](./skills/english-vocab-quiz/SKILL.md) | “出一份默写”“来份单词默写”“出某册某单元词测” | 两步弹窗懒人选单元并询问是否包含非黑体词（推荐仅测教材黑体课标核心词 `--bold-only`，也可勾选全单元含白体拓展词全测）；同族词自动合并为「主词 + 词性转换」；全自动智能分页；纯黑白外实内虚连续框 Word（`.docx`）+ 同版式 PDF（`.pdf`）+ 独立双栏参考答案 |
| [`fjnu-english-exam`](./skills/fjnu-english-exam/SKILL.md) | “出一份卷子”“仿附中出卷”“出某单元测试卷” | 仿福建师大附中风格的同步/阶段/期中/期末试卷；单次固定弹窗（支持跨课本跨单元、是否包含非黑体词、题型板块、题量与难度）；覆盖一卷（阅读理解、七选五、完形填空）与二卷全部核心题型（单句拼写与语法填空、动词短语选词填空、完成句子、课文背诵、语篇语法填空、应用文与读后续写）；含速查表、逐题解析与范文 |

## 仓库结构

```text
pep-english-skills/
├── README.md                     # English documentation
├── README.zh-CN.md               # 中文说明文档
└── skills/
    ├── english-vocab-quiz/
    │   ├── SKILL.md
    │   ├── examples/
    │   ├── resources/pep2019/    # 人教版 2019 全套 7 册 36 单元词库 JSON
    │   └── scripts/
    │       ├── query_vocab.py    # 词库查询（支持单册/跨册多单元与弹窗选项生成）
    │       ├── generate_quiz.py  # Word .docx + Chrome 打印级 .pdf 生成
    │       ├── verify_quiz.py    # 分页/边框/防泄题/单行宽度自动校验
    │       └── pdf_to_png.swift  # macOS PDF 逐页渲染 PNG（可选视觉自检）
    └── fjnu-english-exam/
        ├── SKILL.md
        ├── examples/
        ├── references/fjnu_paper_blueprint.md
        └── scripts/
            ├── build_wizard.py   # 单弹窗向导载荷生成（支持 --format dsh / generic）
            ├── generate_exam.py  # Word .docx + Chrome 打印级 .pdf 生成
            ├── verify_exam.py    # 试卷完整性与分页校验
            └── pdf_to_png.swift  # macOS PDF 逐页渲染 PNG（可选视觉自检）
```

## 运行环境要求

- **Python 3** + **`python-docx`**：`pip install python-docx`（DeepSeek Harness 默认运行时已内置 `python-docx`）
- **Google Chrome**：用于将排版 HTML 导出为打印级 PDF（macOS 默认读取 `/Applications/Google Chrome.app/Contents/MacOS/Google Chrome`）
- **macOS `swift`（可选）**：仅在使用 `pdf_to_png.swift` 进行 PDF 逐页转图视觉自检时需要

## 安装方式

两个技能之间通过相对结构关联（`fjnu-english-exam` 会调用同级 `../english-vocab-quiz/scripts/query_vocab.py`），建议将 `skills/` 下的两个目录一并复制到目标位置：

### 1. 仅在某个工作区启用（推荐）
- **DeepSeek Harness**：复制到 `<你的工作区>/.dsh/skills/`
- **通用 Agent Skills 目录**：复制到 `<你的工作区>/.agents/skills/`
- 最推荐：直接把本仓库地址丢给agent助手让它自己装

```bash
git clone https://github.com/Zdao66/pep-english-skills.git
cp -R pep-english-skills/skills/* <你的工作区>/.dsh/skills/      # DeepSeek Harness
cp -R pep-english-skills/skills/* <你的工作区>/.agents/skills/   # 通用 Agent Skills
```

### 2. 全局安装
- **DeepSeek Harness**：复制到 `~/.dsh/skills/`
- **通用 Agent Skills 目录**：复制到 `~/.agents/skills/`

## 使用示例

- 单词默写：直接发送 `出一份默写` 或 `出选必二 U2 单词默写`（DeepSeek Harness 也可用 `/english-vocab-quiz`）
- 仿附中试卷：直接发送 `出一份卷子` 或 `出选必一 U5 + 选必二 U1 的附中风格测试卷`（DeepSeek Harness 也可用 `/fjnu-english-exam`）
