# 提交说明 — paper-to-academic-ppt（论文转学术 PPT）

本作品是一个可被 Agent 调用的 Skill：把一篇科研论文（PDF，或 markdown/txt 稿件）
连同给定的模板 / 起始草稿，转换成**可编辑的学术汇报 PPT**，并同时给出**页级证据映射、
讲解备注、渲染预览、自检报告和结构化 result.json**。

**核心方向：确定性引擎 + Agent 内容生成。** 引擎（纯标准库脚本）负责抽取、排版、
原生表格拟合、证据与数字核验、渲染校验和契约镜像，一条 `run` 命令就给出可核验的底稿；
Agent 负责规则判断不了的内容质量——在 `work/slide_spec.json` 上改写主张式标题、精简
要点、重写讲稿备注、把小数值表写成 `table_data`、给证据补 `supports/confidence/caveat`——
用 `spec-check` 秒级回检（原句、数字、表格单元格全部对论文核验），再 `run --spec`
确定性重建。改过的每一句、每个数字都重新过同一套校验，版式与字体由引擎重新拟合。

- 入口：`SKILL.md`；命令行：`scripts/p2s.py`（纯 Python 标准库，可选组件自动探测）。
- 提交包内全部为文本文件；不包含预制答案、正式测试输出、账号凭证或 API Key。

---

## 好任务

论文是连续叙述，学术 PPT 是页级表达。这个转换的真实难点不是"生成幻灯片"，而是
让每一页**主张**都挂在论文的图、表或句子上，排进单位/会议的模板里，讲得通、可核验、
可编辑。题目列出的典型失败在真实科研流程里随处可见：摘要按段落贴进页面导致主线丢失；
图表编号与正文引用错位；示意图被当实验数据；数值和单位在搬运中被改写；长句溢出或
被缩成看不清的字号；模板的母版、页脚、配色被覆盖；备注缺失或只是复读页面；导出后
字体替换、版面崩坏。

它值得做，是因为几乎所有课题组每周都在做 journal club / 组会 / 答辩汇报，而现有通用
PPT 生成只对"看起来像 PPT"负责，不对"每页能回溯到论文哪一处、是否还在模板里、换台
机器能否打开"负责。本作品聚焦其中的六件事：主线提取、页结构与信息分层、图表引用与
证据保留、讲解逻辑与备注、模板约束与版面适配、导出渲染与可编辑性。

## 好作品

### 怎么用

```bash
python3 /skills/weekly-skill/scripts/p2s.py run \
    --input /input --output /app/output --workdir /app/work
```

输入：`/input/case.json`、`/input/task.md`、`/input/materials/`（论文 PDF；可选模板
`.pptx/.potx`；可选起始草稿 `.pptx`）。约束（听众、时长、页数上限/精确页数、语言）
来自 `case.json`，缺失时从 `task.md` 的中英文表述解析，再缺省则给出带来源标记的推导值。

输出（`/app/output`）：`deck.pptx`、`deck.pdf`、`previews/slide-NN.png`、
`evidence_map.json/.md`、`slide_outline.json`、`speaker_notes.md/.json`、
`validation_report.json`、`self_check.md`、`result.json`（含 `case_id`、`status`、
`summary`、`sources`、`uncertainties`、`change_log` 及 `output_contract` 要求的全部
文件名与字段），以及 `render_manifest.json`、`build_report.json`、`contract_check.json`、
`uncertainties.json`、`change_log.jsonl`、`source_manifest.json`。

### 关键流程与设计

1. **recon / analyze**：识别论文、模板、起始草稿与约束；按 PyMuPDF → poppler
   `pdftotext -bbox-layout` → pypdfium2 → xpdf → pypdf 的顺序抽取逐页文本与版面块，
   识别标题、章节、图/表题注，按题注位置**裁剪图、表区域为 PNG（裁剪区不含题注文字）**，
   并剔除页眉页脚、图表区域内文字对正文的污染；有 PyMuPDF 时另用
   `page.find_tables()` 读取带框线的表格网格，仅当网格形状合规且**每个数字都在论文
   文本中出现**才保留为 `table_data`（无框线表格仍为裁剪图）。
2. **draft**：从论文结构确定性生成 `work/slide_spec.json` —— 标题页、路线图、动机、
   方法、按文档顺序的结果页（一图/表/节一主张，题注仅在无未用引用句时兜底；题注兜底
   标题去掉 "(mean, n = 4)" 类统计括注）、讨论、局限、结论。每页带：
   - `evidence`：出处类型/编号/页码/原句，以及语义字段 `kind`（figure/table/abstract/text）、
     `confidence`、`supports`（支撑的主张或要点）、`caveat`（题注统计/条件）；
   - **内容化备注**（中英文两套模板）：`say` = 本页主张 + 从标题/要点抽出的关键"数字+单位"
     （如 `0.21 mg/kg, 0.115 mg/kg, 20 t/ha`）+ 题注 caveat（如"Bars are means of four
     replicates and error bars show SD"）；示意图明确讲"不是实验数据"；`qa` 由题注拆分
     （`caption_parts`：首句=展示了什么，后续统计句/"(mean, n = 4)"括注=可靠度）生成
     "这张图展示什么 / 这个比较有多可靠"的备答，而非套话；`transition` 由下一页标题生成。
3. **build**：在模板包内就地编辑 OOXML（zipfile + ElementTree，无 lxml/python-pptx 依赖）：
   按占位符类型为每页打分选布局；标题/正文/图片/题注分别填入；估算文本高度并按 5% 步长
   缩字（下限 12pt，记录是否缩放）；标题卫生（去句首连接词、不带省略号/句末标点、≤95 字符、
   不重复；初稿自动规范化）；**原生表格**：带合规 `table_data` 的表格页写入真正的
   PowerPoint 表格（`a:graphicFrame/a:tbl`，可编辑，python-pptx 可读），按 16→9pt 逐档
   试排取能放进框的最大字号，列宽下限为列内最长单词宽度（避免拆词换行），行高按换行数
   估算；9pt 仍放不下则回退为题注裁剪图（`build_report.table_placement` 记录
   `native_table{rows,cols,font_pt,fits}` 或 `picture`）；主题 accent1 表头白字加粗、
   隔行浅底、细边框；含 CJK 的 run 写 `lang="zh-CN"` 与显式 `<a:ea>` 字体
   （主题 EA 字体 → 已安装的微软雅黑/宋体/Noto Sans CJK 等 → 告警），表格单元格同样处理；
   删除未用占位符；起始草稿按序改写、保留非占位符设计元素、多余页删除；讲解备注写入
   真实 notesSlide，notesMaster 使用**独立主题副本**（修正 PowerPoint 报文件损坏的问题）。
   母版/布局/主题/页面尺寸不变，重建字节级确定。
4. **render**：PowerPoint COM（Windows）或 LibreOffice 导出 `deck.pdf` 与逐页 PNG，记录
   deck/PDF 的 sha256；两者都没有时如实记为 `partial` 并写明原因。渲染成功后再对 PDF 做
   **几何审计**（`render_manifest.json["geometry"]`）：跨文本块重叠、越出页面四边、
   与母版/布局非占位符装饰形状（页脚条/Logo 等 keep-out 区）碰撞、空白页、替换符/缺字、
   最小字号 <8pt；模板自身绘制的页脚文字（经母版/布局文本识别）进入白名单，不误报。
5. **evidence**：逐条核验证据原句（exact / normalized / fuzzy / missing）并把语义字段
   带入 `evidence_map.json/.md`（置信度缺省：未核验→low，fuzzy→medium，其余→high）；
   slide 上每个数字（含原生表格的表头与单元格）须在论文文本中找到（标题页的讲者/时长
   元信息除外），未核验项进入 `uncertainties.json` 并使对应检查失败。
   `p2s_evidence.check_spec_content` 对未构建的 spec 做同一套原句+数字回检，供
   `spec-check` 使用。
6. **validate**：确定性检查（页数、标题、备注存在且非复读、CJK `<a:ea>` 字体、
   占位符提示/空占位符、图片嵌入（原生表格视为图形）、溢出估算、证据、数字、
   PDF/PNG 预览、渲染后 PDF 几何（重叠/越界/keep-out 碰撞/空白页/页数一致/缺字/
   最小字号 8pt）、模板保持、起始草稿适配、字体、python-pptx 独立回读、output_contract、
   交付文件）→ `validation_report.json` + `self_check.md`；全部通过才是 `complete`，
   否则 `partial`，无可用论文则 `blocked`（SKIP 不算失败）。`validate_spec` 的
   错误/警告（超页数、备注复读标题或要点、notes 缺 say、`table_data` 非矩形/超限）
   另记为 `uncertainties.json` 的 `spec_error` / `spec_warning`。
7. **contract / result**：解析任意常见形态的 `output_contract`（dict/list/JSON-schema/
   映射/裸字段名列表 `required_fields`/布尔标记 `{"deck": true}`），把产物镜像为它要求的
   文件名，并把字段写入 `result.json`（映射不到的裸字段镜像为 null 并记 warning，不判失败）；
   `result.json` 另含可核验顶层字段 `rendering`（renderer/pages/previews/deck_sha256/
   pdf_sha256/几何计数）、`notes`、`changes`、`provenance`（契约同名字段优先）。
   两遍校验确保 `validation_report.json` 自身也被镜像。

**Agent 内容精修循环**（规则见 `references/authoring_rules.md`）：
`run`（或 `draft`）→ 读 `work/slide_spec.json` / `work/paper_text.txt` → 改写标题/要点/
备注、补 `table_data` 与证据语义字段 → `p2s.py spec-check --workdir WORK`（秒级，只跑
`validate_spec` + 原句/数字回检，输出 JSON：`ok / errors / warnings / unverified_quotes /
unverified_numbers / slides_without_evidence / native_table_slides`，干净退出码 0）→
`p2s.py run ... --spec WORK/slide_spec.json` → 读 `self_check.md` 与 `evidence_map.md`。

### 可复用资源与质量保障

- `scripts/selftest.py`：30 项纯标准库回归测试（加 `--render` 共 31 项，约 6 秒），覆盖
  OOXML 引擎、备注主题隔离、字节确定性、中英文约束与标题卫生、contract 形态（含裸字段
  列表/布尔标记）、CJK `<a:ea>` 注入（含表格单元格）、母版 keep-out 区、渲染后 PDF 几何
  审计、证据核验与语义字段、内容化备注（主张+数字+caveat，中英文）、`validate_spec` 备注/
  表格警告、原生表格构建/回退/大纲校验、`spec-check` CLI（干净退出 0；虚构原句/数字退出 1）、
  表格网格检测（PyMuPDF `find_tables`，可选）、合成 PDF 端到端、markdown 回退、
  缺 PDF/损坏 PDF 的 blocked 路径、中文草稿与精确页数。
- `references/`：`authoring_rules.md`（Agent 内容精修规则与 `spec-check` 循环）、case
  接口与 contract 形态、slide_spec schema、evidence schema、工作流、模板与排版规则；
  `examples/minimal/`：可直接运行的纯文本示例（输出标明为示例）。
- 适用条件：文本型 PDF 或文本稿件；标准 PowerPoint 母版/布局模板。限制：draft 是规则
  化初稿（有效、可核验、备注由本页内容生成），主张式标题、更紧的要点和讲稿措辞由 Agent
  内容精修提升；图片为页面区域光栅裁剪而非矢量重绘；原生表格仅用于有 `table_data` 且能在
  ≥9pt 下不拆词放下的表格，过大/过宽仍用裁剪图；数字检查是词元级（保证"论文里出现过"），
  不判断语义是否一致；SmartArt/图表等仅在设计元素未被改动时保留。这些限制在 `README.md`
  中同样写明。

## 好效果

**说明：以下均为本地合成演示数据，不是官方固定案例的结果；官方与基础 Agent 的对照由
平台生成，本作品不提供也不虚构任何基准分数。**

本地合成演示案例（4 页合成论文 PDF「生物炭降低稻米镉积累的两季田间试验」+ 7 布局模板
+ 4 页起始草稿 + `case.json`：10 分钟、≤12 页、本科生听众）：

| 指标 | 实测结果 |
|---|---|
| 一条命令端到端（含 PowerPoint 导出） | 约 7 秒，`status = complete` |
| 页数 | 11 页（起始草稿 4 页改写 + 新增 7 页），在 12 页上限内 |
| 模板保持 | 7 布局 / 1 母版 / 16:9 页面尺寸前后一致；母版页脚保留 |
| 证据映射 | 32/32 条证据核验通过（26 exact + 6 reference_only），每条带 `kind/confidence/supports/caveat`；幻灯片数字全部可在论文中找到 |
| 讲解备注 | 6177 字符，由本页内容生成：如 S05 "…quote only the decisive numbers: 0.01 M, 0.140 mg/kg, 0.073 mg/kg, 20 t/ha, 48%, 18.2 g/kg; do not read the table aloud. State the caveat: (mean, n = 4)."；S04 示意图备注注明 "it is not experimental data"；`notes_not_slide_copy` PASS |
| 自检 | 28 项检查 0 失败、1 SKIP（英文演示无 CJK，`ea_font_present` 跳过）；含 7 项渲染后 PDF 几何检查、python-pptx 独立回读、备注非复读、无溢出估算、无残余占位符 |
| 渲染 | PowerPoint 导出 `deck.pdf` + 11 张 `previews/slide-NN.png`；几何审计 94 行文本 0 重叠/0 越界/0 keep-out 碰撞/0 缺字，最小字号 8.5pt；母版页脚文字完整位于页内（字形框 y=529.4–538.4pt / 页高 540pt，距页底 1.6pt，`template_overflows = 0`；默认模板页脚框高 138000 EMU、居中于 10.87pt 页脚条内，`selftest.py` 有回归断言） |
| 回归测试 | `selftest.py` 30/30 通过（1 项 SKIP 为需 `--render` 的渲染测试）；`--render` 31/31 通过 |

**Agent 内容精修实测**（同一合成演示案例，按 `references/authoring_rules.md` 模拟一次内容精修：
改写 S05/S08 标题与要点、重写备注、为 Table 1 / Table 2 补 `table_data`、给证据补
`supports/confidence/caveat`）：

| 指标 | 实测结果 |
|---|---|
| `spec-check` | `ok=true`：34 条证据（28 条原句全部核验），0 个未核验数字，`native_table_slides=[5, 8]` |
| `run --spec` 端到端 | `status = complete`，28 项检查 0 失败、1 SKIP |
| 原生表格 | S05：5×4，16pt；S08：5×5，15pt（`table_placement.mode = native_table, fits = true`）；渲染预览中表头为 accent1 白字加粗、隔行底色、无拆词换行，题注在表下方；表格单元格数字全部通过论文数字核验 |
| 证据映射 | 34/34 条核验通过（28 exact + 6 reference_only） |
| 渲染几何 | 153 行文本 0 重叠/0 越界/0 keep-out 碰撞/0 缺字，最小字号 8.5pt |

其它已实际运行的情形：

| 情形 | 结果 |
|---|---|
| 仅模板（无起始草稿） | `complete`，11 页 |
| 无模板 + `--max-slides 6` | 6 页，使用内置 16:9 默认模板 |
| `exact_slides = 12` | 正好 12 页（含致谢/提问页） |
| 中文论文结构草稿（`language: zh`） | 标题、路线图、备注、过渡语均为中文，校验通过 |
| 中文 markdown 案例 + 真实渲染（`language: zh`，5 页） | `complete`：14/14 个 CJK run 写入 `Microsoft YaHei` + `zh-CN`（`ea_font_present` PASS）；27 项检查 0 失败、0 SKIP；中文备注内容化（如 S02"先用背景铺垫问题：…。再落到知识缺口与研究目标：…"、S05"…重申要点：长期田间效应需要进一步验证。呼应开头的问题，并邀请提问。"）；11/11 条证据核验通过 |
| 仅 markdown 稿件（无 PDF） | 生成 5 页 + 证据 9/9 核验，明确记录 `figure_unavailable` / `render_unavailable` → `partial` |
| 损坏的 PDF / 无论文 | 不伪造内容，写出 `status = blocked` 的 `result.json` 并说明原因 |

与"朴素做法"的差别（对照 `self_check.md` 的检查项，而非未运行的基准分数）：把论文段落
直接贴进页面的做法没有页级证据映射（`evidence_quotes_verified` 会因 0 条证据失败）、
备注缺失或复读页面文字（`speaker_notes_present` / `notes_not_slide_copy` 失败）、
不经测量的固定文本框导致溢出（`no_text_overflow_estimate` 失败）、覆盖模板母版/
布局（`template_preserved` 失败）；起始草稿被丢弃而不是改写也会被 `starting_deck_adapted`
抓到。本 Skill 的演示运行在上述每一项上均通过，并且把"无法核验/无法渲染/缺少图片"
如实写进不确定性与状态字段，而不是静默产出看起来完整的成品。
