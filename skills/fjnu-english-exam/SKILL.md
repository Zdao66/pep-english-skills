---
name: fjnu-english-exam
description: >-
  为中国高中英语教师命制仿福建师大附中风格的同步/期中/期末/阶段测试卷（对接人教版 2019 必修 1–3 与选择性必修 1–4 共 7 册 36 单元词库），支持跨课本跨单元组合出卷，通过单次弹窗一次性选完跨册单元、词汇范围（是否含非黑体词）、题型板块、附中题量与难度；覆盖第Ⅰ卷客观题及第Ⅱ卷全题型（拼写/语填、短语、完成句子、课文背诵、语篇语填、书面表达）。
  当用户说“出一份卷子”“出套英语试卷”“仿附中出卷”“出某单元练习卷/测试卷”或生成带答案解析的 Word/PDF 高中英语试卷时使用；纯单词默写交由 english-vocab-quiz。
user-invocable: true
---

# 仿福建师大附中高中英语出卷技能

本技能将高中英语试卷（支持跨课本跨单元、全卷客观题 + 附中二卷全题型）固化为**极简纯黑白、宽松手写空间、自然分页、含独立分页参考答案与解析**的标准工作流，同时输出可编辑 Word（`.docx`）和打印级 PDF（`.pdf`）。

> **技能根目录与词库路径**：
> - `{skill_root}` 为当前实际加载的 `SKILL.md` 所在绝对目录（用于定位 `./scripts/`、`./references/`、`./examples/`）。
> - `{vocab_skill_root}` 为同仓库/同级安装目录下的 `english-vocab-quiz` 根目录（默认 `{skill_root}/../english-vocab-quiz`），用于定位 `query_vocab.py`。
> - 运行 Python 脚本需 `python-docx`（若当前 Python 未安装，可在 `/tmp/fjnu-english-exam/.venv` 或宿主 scratch 目录创建虚拟环境安装，切勿改动用户工作区）；生成 PDF 需本机已安装 Google Chrome。

---

## 一、默认版式与书写空间铁律

1. **极简纯黑白卷头**：默认不印 `班级/姓名/座号/得分` 栏（`show_student_info: false`），仅保留居中标题、副标题/用时分值说明与 `1pt` 底线；仅当用户明确要求时才开启学生信息栏。
2. **宽松手写空间**：正文统一 `10.5pt`（Times New Roman / 宋体），单句题与完成句子 `1.75–1.78` 倍行距，语篇填空/课文背诵 `1.95–1.98` 倍行距；逐词空 ≥ 12 下划线（`21.6mm`）、单词/语篇空 ≥ 16 下划线（`28.8mm`）、短语空 ≥ 26 下划线（`46.8mm`）；书面表达附带真实横线答题区（`8.8mm` 行高）。
3. **自然分页、答案独立分页**：按所选题量与宽松手写空间自然排版，**严禁为了凑偶数页或硬挤进固定页数而压缩行距、缩小字号或随意增减题量**；仅在 `参考答案与解析` 前强制分页（含速查答案表格、逐题解析与范文指导），方便单独印制学生卷。

---

## 二、标准执行流程

### Step 1：真·单次固定弹窗（永远至多弹 1 次窗，跨模型零漂移）

> **跨模型防漂移铁律**：
> 1. 必须运行 [build_wizard.py](./scripts/build_wizard.py) 获取单弹窗 JSON，并**原样**传入当前客户端的交互提问工具：
>    - **DeepSeek Harness（`ask_user_question`）**：传 `--format dsh`（默认）
>    - **其他兼容客户端（`ask_question`）**：传 `--format generic`
>    - **无弹窗工具环境（如 headless）**：按相同题干与选项文本输出等待用户回复，或按已指定范围执行。
> 2. **严禁改写、合并、删减任何题干或选项文本，严禁更改 `multi_select` / `is_multi_select` 布尔值，严禁手写选项序号或添加“其他/Other”选项。**
> 3. 调用弹窗前**不要输出多余铺垫文字**，直接运行脚本并发起调用。

按用户首句已给出的信息分流（**永远至多弹 1 次窗**）：
- **情况 A（纯说“出一份卷子”，未指明册别与单元）**：获取全量 **7 题锁定 JSON**（含三组单元、`vocab_scope`、题型板块、题量、难度）；收集回复时自动忽略 `"本组不考"`，将三组选中的单元合并：
  ```bash
  # DeepSeek Harness 用 --format dsh（默认）；通用 ask_question 用 --format generic
  python3 "{skill_root}/scripts/build_wizard.py" --format <dsh|generic>
  ```
- **情况 B（已指明册别但未指明单元，如“出选必一和选必二的卷子”）**：在 **1 次弹窗**中直接呈现指定册别单元 + 其余未明维度（若已指明其他维度如是否含非黑体词，可用 `--skip vocab_scope,...` 跳过）：
  ```bash
  python3 "{skill_root}/scripts/build_wizard.py" --format <dsh|generic> --books 选必一 选必二 [--skip ...]
  ```
- **情况 C（已明确具体单元，如“出选必一 U5 + 选必二 U1 的卷子”）**：在 **1 次弹窗**中确认剩余未明维度（含 `vocab_scope` 等；若已明确某维度则追加到 `--skip`）：
  ```bash
  python3 "{skill_root}/scripts/build_wizard.py" --format <dsh|generic> --skip units[,...]
  ```
- **情况 D（单元、词汇范围、题型、题量、难度全部已明确）**：跳过弹窗直接进入 Step 2。

---

### Step 2：检索教材词库并编写试卷 JSON
1. 查询内置人教版（2019）词库（支持单册或跨册多单元拉取；根据 Step 1 中 `vocab_scope` 选择决定是否加 `--bold-only`）：
   ```bash
   # 仅黑体课标核心词（用户选择“仅黑体课标核心词（推荐）”时使用）
   python3 "{vocab_skill_root}/scripts/query_vocab.py" --bold-only 选必一 U5
   # 跨册多单元仅黑体词
   python3 "{vocab_skill_root}/scripts/query_vocab.py" --bold-only --multi "选必一:U4,U5" "选必二:U1,U2"
   # 若用户选择“包含非黑体词（全单元覆盖）”，去掉 --bold-only 即可拉取全单元词汇
   python3 "{vocab_skill_root}/scripts/query_vocab.py" --multi "选必一:U4,U5" "选必二:U1,U2"
   ```
2. 阅读题型配分、跨册均衡命题规范与完整 JSON Schema：[fjnu_paper_blueprint.md](./references/fjnu_paper_blueprint.md)。
3. 将精校后的全卷题干、答案、解析与范文写入宿主 scratch 目录或 `/tmp/fjnu-english-exam/<stem>.json`（绝不把 `.json`/`.html`/`.py` 临时文件写入用户工作区）。严禁照搬机翻词典释义，跨册出卷须兼顾各册各单元高频词、短语与语法点均衡分布。根据用户在 Step 1 中选择的 `vocab_scope` 决定选词范围：若选择“仅黑体课标核心词（推荐）”，单句拼写、词性转换与完成句子均以 `--bold-only` 结果为准（如需全单元背景词辅助阅读或完形语境，可另行不加 `--bold-only` 参考）；若选择“包含非黑体词（全单元覆盖）”，直接不加 `--bold-only` 拉取全单元词汇并一并纳入命题。`query_vocab.py` 输出行首的 `[黑体]` / `[非黑体]` 仅供命题选词内部参考，**严禁将 `[黑体]`、`[非黑体]`、“黑体/白体”等标签显示在试卷题目、题干提示、中文释义或参考答案与解析中**。

### Step 3：生成 Word（`.docx`）与打印 PDF（`.pdf`）
运行 [generate_exam.py](./scripts/generate_exam.py)：
```bash
python3 "{skill_root}/scripts/generate_exam.py" \
  "/tmp/fjnu-english-exam/<stem>.json" \
  --out-dir "<用户目标输出目录>" \
  --stem "<输出文件名不含扩展名>"
```
若用户未指定输出目录，优先写入当前工作区目录。

### Step 4：程序校验与逐页视觉自检
1. **必跑**：运行 [verify_exam.py](./scripts/verify_exam.py) 校验 `.docx` 完整性：
   ```bash
   python3 "{skill_root}/scripts/verify_exam.py" \
     "<out_dir>/<stem>.docx" "/tmp/fjnu-english-exam/<stem>.json"
   ```
2. **视觉自检（macOS + 支持看图时执行）**：运行 [pdf_to_png.swift](./scripts/pdf_to_png.swift) 将 PDF 渲染为高清 PNG 至 `/tmp/fjnu-english-exam/preview/`（或宿主 Artifact 目录），并按客户端工具逐页检查每张图片：
   ```bash
   swift "{skill_root}/scripts/pdf_to_png.swift" \
     "<out_dir>/<stem>.pdf" "/tmp/fjnu-english-exam/preview"
   ```
   - DeepSeek Harness 若当前模型支持图像输入可使用 `read_image` 检查（其他支持看图的客户端可使用对应图像读取工具；若不支持图像输入或非 macOS 环境，以 `verify_exam.py` 通过且 `.pdf` 生成成功为准，不阻塞交付）。
   - 检查重点：书写线宽与行高是否充裕、首字母与标点是否与下划线绑定无折行、阅读/完形/七选五选项是否整齐、学生卷与答案是否清晰独立分页（坚持自然分页，不要为了硬凑固定页数去压缩学生书写空间）。

### Step 5：交付成果
- 调用 `present` 工具（若当前会话提供了该工具）交付 `.docx` 与 `.pdf` 文件，并在最终回复中列出文件路径，简明汇总考查范围、题型、分值与页数分布。
