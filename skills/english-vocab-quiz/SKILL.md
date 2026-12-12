---
name: english-vocab-quiz
description: >-
  内置中国高中人教版（2019）必修 1–3 与选择性必修 1–4 全套 7 册 36 单元单词库（2,622 词条，精确区分教材黑体课标词与非黑体认知词），
  支持懒人弹窗选单元，默认仅测黑体核心词并按实际词数自动排版，生成纯黑白外实内虚 Word .docx + 同版式 .pdf。
  当用户说“出一份默写”“来份单词默写”“做个默写”“出单词小测”或按人教版高中英语课本出词测时使用。
user-invocable: true
---

# 高中英语单词默写小测（懒人弹窗版 · 全套人教版词库）

本技能支持“一句话懒人出卷”：当用户未指明册别/单元时，自动用两步弹窗引导勾选；当用户已说清范围时直接跳过弹窗出卷。输出 **可打印 Word（`.docx`）＋ 同版式 PDF（`.pdf`）**（绝不在用户工作目录留下 `.json`、`.html` 或临时脚本）。

> **技能根目录 `{skill_root}` 与 Python 环境**：
> - 执行任何脚本前，将 `{skill_root}` 解析为当前实际加载的 `SKILL.md` 所在绝对目录，所有 `./scripts/...`、`./resources/...`、`./examples/...` 均基于 `{skill_root}` 定位。
> - 运行 Python 脚本需安装 `python-docx`（若当前 Python 缺少 `python-docx`，可在系统临时目录 `/tmp/english-vocab-quiz/.venv` 或宿主 scratch 目录创建虚拟环境安装，切勿写入用户工作目录）。生成 PDF 需本机已安装 Google Chrome（macOS 默认路径 `/Applications/Google Chrome.app/Contents/MacOS/Google Chrome`）。

---

## 一、懒人式交互触发流程（Step 0）

在执行取词前，先判断用户提问是否已给出明确册别与单元：

1. **已说清册别和单元**（如“出选必二 U2 默写”“出必修一 U1 和 U2”）：**直接跳过弹窗**，进入 Step 1。
2. **只说了册别、没说单元**（如“出必修二默写”）：跳过第 1 个弹窗，直接执行下方「弹窗 2」。
3. **只说“出一份默写”等懒人口令**：根据当前宿主客户端能力选择对应弹窗方式（若无弹窗工具则直接在对话中简短询问）：
   - **DeepSeek Harness（`ask_user_question`）**：
     - **弹窗 1**：传入 `questions: [{ id: "books", header: "选择册别", question: "想出哪几册课本的单词默写？", multi_select: true, options: [{ label: "必修一" }, ..., { label: "选必四" }] }]`。
     - **弹窗 2**：运行 `query_vocab.py --unit-options ... --json` 后，将每项转为 `{ "label": "<选项文本>" }`，传入唯一 `id`（如 `units` 或 `units_b1`）与 `multi_select: true`。
   - **其他兼容客户端（`ask_question`）**：
     - **弹窗 1**：立即调用 `ask_question`（`question: "想出哪几册课本的单词默写？"`、`is_multi_select: true`、`options: ["必修一", "必修二", "必修三", "选必一", "选必二", "选必三", "选必四"]`）。
     - **弹窗 2**：先运行 `python3 "{skill_root}/scripts/query_vocab.py" --unit-options <弹窗1选中的册别...> --json`，再调用 `ask_question`（`is_multi_select: true`）：选中 1–2 册合并为 1 题（`"请勾选要默写的单元"`）；选中 3 册及以上在同一个 `questions` 数组中按每册 1 题分组展示。
4. **默认保存位置**：
   - 若用户指定了路径，存到指定目录；
   - 否则优先存到当前工作区目录（若无明确工作区，再由用户指定或询问保存路径）。

---

## 二、定稿版式规范（不可改动）

1. **极简纯黑白**：全卷仅用 `#000000`、`#222222`/`#333333` 与虚线 `#777777`；零彩色、零底纹、零班级姓名栏、零分数框、零表头文字、零页眉页脚。
2. **唯一大标题**：第 1 页顶部仅居中显示一个黑体大标题（如 `选必二U2单词小测`、`必修一U1-U2单词小测`），无下划线。
3. **外实内虚、同系合框**：
   - 每页学生卷表格外框四周为实线（Word `single sz="6" #222222`；PDF `0.9px solid #222222`）。
   - 相邻不同题号之间为水平虚线（Word `dashed sz="4" #777777`；PDF `0.7px dashed #777777`）。
   - 同词系有 2 个及以上派生词时，拆成独立等高续行且**框内不加横线**，自然合为一框；框内不加任何竖线。
4. **等高大行距、左右等宽且下沉书写线**：
   - 每一内容行统一高 `31pt / 11mm`，左右书写横线完全等宽（`3.85 cm` / 17 个 `_`）。
   - 书写横线下沉靠近行底（上方净高约 `9.5 mm`，下方留约 `0.9 mm` 不压虚线）。
   - 词性转换栏**仅给 `词性 + 中文`（不加 `→` 箭头、不给英文词根防止泄题）**；无派生词的右侧留空不填 `—`。
5. **全自动智能分页**（支持任意题量）：`page1_count` 省略或设为 `null` 时，脚本自动按第 1 页上限 19 视觉行、后续每页上限 20 视觉行分页，**绝不把同一题的双派生词拆跨两页**；参考答案同样按双栏每页上限 40/44 题自动分页。

---

## 三、标准执行步骤

### Step 1：从内置人教版全套词库取词并人工精校（默认仅测黑体核心词）
1. 运行 [query_vocab.py](./scripts/query_vocab.py) 拉取所选全部单元原词（内置 `./resources/pep2019/`，含 7 册 36 单元 2,622 词条，其中教材黑体课标词 1,783 条；**默认加 `--bold-only` 只取黑体核心词**，仅当用户明确要求包含非黑体词/全单元全默时才去掉 `--bold-only`）：
   ```bash
   # 默认仅拉取教材黑体课标词（单册单/多单元）
   python3 "{skill_root}/scripts/query_vocab.py" --bold-only 选必二 U2
   # 跨册多单元（仅黑体课标词）
   python3 "{skill_root}/scripts/query_vocab.py" --bold-only --multi "必修二:U1,U2" "选必二:U1"
   # 若用户明确要求包含非黑体词，去掉 --bold-only 即可（输出会标注 [黑体] / [非黑体]）
   ```
2. **黑体核心词默写与人工精校原则（严禁照搬机翻词典）**：
   - **默认仅默黑体课标核心词**：人教版教材词汇表中的白体（非黑体）词属于阅读认知拓展词，默认不放入默写卷；保留所选单元内全部**黑体课标核心单词**（仅剔除多词短语及纯人名/地名专有名词；仅当用户明确要求“包含非黑体词”或“全单元全默”时才纳入非黑体词）。
   - **同族合并去重**：若同一词族的多个词在课本词汇表中同时出现（如 `qualify` 与 `qualification`、`ambition` 与 `ambitious`），合并为同一题的「主词 + 词性转换」，避免同族重复占两题；同时补充常见高考语法填空派生词。
   - **人工精校中文释义**：必须校对为标准人教版教材简明中文，并控制单行防折行（主词 `词性 + 中文` 视觉宽度 `<= 12.2` 单位，约 11 汉字以内；词性转换 `词性 + 中文` `<= 13.0` 单位，约 12 汉字以内）。

### Step 2：编写题库 JSON
将精校后的全部词条写入宿主 scratch 目录或 `/tmp/english-vocab-quiz/<spec>.json`（绝不写入用户工作区；`page1_count` 留空不传或设为 `null` 以启用全量自动分页）：
```json
{
  "title": "选必二U2单词小测",
  "answer_title": "参考答案",
  "items": [
    {
      "pos": "adj.",
      "zh": "复杂的；难懂的",
      "en": "complex",
      "ans": "complex",
      "derivs": [["n.", "复杂性", "complexity"]]
    }
  ]
}
```
格式参考示例 [pep2019_xb2_u1.json](./examples/pep2019_xb2_u1.json)。

### Step 3：运行脚本生成 `.docx` 与 `.pdf`
运行 [generate_quiz.py](./scripts/generate_quiz.py)：
```bash
python3 "{skill_root}/scripts/generate_quiz.py" \
  "/tmp/english-vocab-quiz/<spec>.json" \
  --out-dir "<目标输出目录>" \
  --stem "<title>（含词性转换与答案）"
```

### Step 4：程序校验与视觉自检
1. **必跑**：运行 [verify_quiz.py](./scripts/verify_quiz.py) 校验全部页面分页、外实内虚边框、行高一致、防泄题及单行宽度：
   ```bash
   python3 "{skill_root}/scripts/verify_quiz.py" \
     "<out_dir>/<stem>.docx" "/tmp/english-vocab-quiz/<spec>.json"
   ```
2. **视觉自检（macOS + 支持看图时执行）**：运行 [pdf_to_png.swift](./scripts/pdf_to_png.swift) 导出所有页面 PNG 到临时目录 `/tmp/english-vocab-quiz/preview/`（或宿主 Artifact 目录），然后按客户端工具逐页检查：
   ```bash
   swift "{skill_root}/scripts/pdf_to_png.swift" \
     "<out_dir>/<stem>.pdf" "/tmp/english-vocab-quiz/preview"
   ```
   - DeepSeek Harness 若当前模型支持图像输入可使用 `read_image` 检查（其他支持看图的客户端可使用对应图像读取工具；若模型不支持图像输入或非 macOS 环境，以 `verify_quiz.py` 通过且 `.pdf` 生成成功为准，不阻塞交付）。

### Step 5：交付成果
- 调用 `present` 工具（若当前会话提供了该工具）交付 `.docx` 与 `.pdf` 文件，并在回复中给出文件路径、总词数与页数汇总。
