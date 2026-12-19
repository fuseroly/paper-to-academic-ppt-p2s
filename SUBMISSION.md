# 提交说明 — paper-to-academic-ppt（论文转学术 PPT）

本作品是一个可被 Agent 调用的 Skill：把一篇科研论文（PDF，或 markdown/txt 稿件）
连同给定的模板 / 起始草稿，转换成**可编辑的学术汇报 PPT**，并同时给出**页级证据映射、
讲解备注、渲染预览、自检报告和结构化 result.json**。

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
   并剔除页眉页脚、图表区域内文字对正文的污染。
2. **draft**：从论文结构确定性生成 `work/slide_spec.json` —— 标题页、路线图、动机、
   方法、按文档顺序的结果页（一图/表/节一主张，题注仅在无未用引用句时兜底）、讨论、
   局限、结论；每页带 `evidence`（出处类型/编号/页码/原句）与结构化 `notes`
   （`say / transition / qa / evidence`，中英文两套生成文本）。
3. **build**：在模板包内就地编辑 OOXML（zipfile + ElementTree，无 lxml/python-pptx 依赖）：
   按占位符类型为每页打分选布局；标题/正文/图片/题注分别填入；估算文本高度并按 5% 步长
   缩字（下限 12pt，记录是否缩放）；标题卫生（去句首连接词、不带省略号/句末标点、≤95 字符、
   不重复；初稿自动规范化）；含 CJK 的 run 写 `lang="zh-CN"` 与显式 `<a:ea>` 字体
   （主题 EA 字体 → 已安装的微软雅黑/宋体/Noto Sans CJK 等 → 告警）；删除未用占位符；
   起始草稿按序改写、保留非占位符设计元素、多余页删除；讲解备注写入真实 notesSlide，
   notesMaster 使用**独立主题副本**（修正 PowerPoint 报文件损坏的问题）。
   母版/布局/主题/页面尺寸不变，重建字节级确定。
4. **render**：PowerPoint COM（Windows）或 LibreOffice 导出 `deck.pdf` 与逐页 PNG，记录
   deck/PDF 的 sha256；两者都没有时如实记为 `partial` 并写明原因。渲染成功后再对 PDF 做
   **几何审计**（`render_manifest.json["geometry"]`）：跨文本块重叠、越出页面四边、
   与母版/布局非占位符装饰形状（页脚条/Logo 等 keep-out 区）碰撞、空白页、替换符/缺字、
   最小字号 <8pt；模板自身绘制的页脚文字（经母版/布局文本识别）进入白名单，不误报。
5. **evidence**：逐条核验证据原句（exact / normalized / fuzzy / missing）与 slide 上
   每个数字能否在论文文本中找到（标题页的讲者/时长元信息除外），未核验项进入
   `uncertainties.json` 并使对应检查失败。
6. **validate**：确定性检查（页数、标题、备注存在且非复读、CJK `<a:ea>` 字体、
   占位符提示/空占位符、图片嵌入、溢出估算、证据、数字、PDF/PNG 预览、
   渲染后 PDF 几何（重叠/越界/keep-out 碰撞/空白页/页数一致/缺字/最小字号 8pt）、
   模板保持、起始草稿适配、字体、python-pptx 独立回读、output_contract、交付文件）→
   `validation_report.json` + `self_check.md`；全部通过才是 `complete`，否则 `partial`，
   无可用论文则 `blocked`（SKIP 不算失败）。
7. **contract / result**：解析任意常见形态的 `output_contract`（dict/list/JSON-schema/
   映射/裸字段名列表 `required_fields`/布尔标记 `{"deck": true}`），把产物镜像为它要求的
   文件名，并把字段写入 `result.json`（映射不到的裸字段镜像为 null 并记 warning，不判失败）；
   `result.json` 另含可核验顶层字段 `rendering`（renderer/pages/previews/deck_sha256/
   pdf_sha256/几何计数）、`notes`、`changes`、`provenance`（契约同名字段优先）。
   两遍校验确保 `validation_report.json` 自身也被镜像。

### 可复用资源与质量保障

- `scripts/selftest.py`：24 项纯标准库回归测试（加 `--render` 共 25 项），覆盖 OOXML 引擎、
  备注主题隔离、字节确定性、中英文约束与标题卫生、contract 形态（含裸字段列表/布尔标记）、
  CJK `<a:ea>` 注入、母版 keep-out 区、渲染后 PDF 几何审计、证据核验、合成 PDF 端到端、
  markdown 回退、缺 PDF/损坏 PDF 的 blocked 路径、中文草稿与精确页数。
- `references/`：case 接口与 contract 形态、slide_spec schema、evidence schema、模板与
  排版规则；`examples/minimal/`：可直接运行的纯文本示例（输出标明为示例）。
- 适用条件：文本型 PDF 或文本稿件；标准 PowerPoint 母版/布局模板。限制：draft 是规则
  化初稿，标题/要点措辞建议在 `slide_spec.json` 中人工或由 Agent 复核；图片为页面区域
  光栅裁剪而非矢量重绘；数字检查是词元级（保证"论文里出现过"），不判断语义是否一致；
  SmartArt/图表等仅在设计元素未被改动时保留。这些限制在 `README.md` 中同样写明。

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
| 证据映射 | 31/31 条证据核验通过（25 exact + 6 reference_only），幻灯片数字全部可在论文中找到 |
| 自检 | 28 项检查 0 失败、1 SKIP（英文演示无 CJK，`ea_font_present` 跳过）；含 7 项渲染后 PDF 几何检查、python-pptx 独立回读、备注非复读、无溢出估算、无残余占位符 |
| 渲染 | PowerPoint 导出 `deck.pdf` + 11 张 `previews/slide-NN.png`；几何审计 94 行文本 0 重叠/0 越界/0 keep-out 碰撞/0 缺字，最小字号 8.5pt（模板自身页脚越界 11 行按白名单豁免） |
| 回归测试 | `selftest.py` 24/24 通过；`--render` 25/25 通过 |

其它已实际运行的情形：

| 情形 | 结果 |
|---|---|
| 仅模板（无起始草稿） | `complete`，11 页 |
| 无模板 + `--max-slides 6` | 6 页，使用内置 16:9 默认模板 |
| `exact_slides = 12` | 正好 12 页（含致谢/提问页） |
| 中文论文结构草稿（`language: zh`） | 标题、路线图、备注、过渡语均为中文，校验通过 |
| 中文 markdown 案例 + 真实渲染（`language: zh`，5 页） | `complete`：14/14 个 CJK run 写入 `Microsoft YaHei` + `zh-CN`（`ea_font_present` PASS）；27 项检查 0 失败（含 7 项 PDF 几何检查） |
| 仅 markdown 稿件（无 PDF） | 生成 5 页 + 证据 9/9 核验，明确记录 `figure_unavailable` / `render_unavailable` → `partial` |
| 损坏的 PDF / 无论文 | 不伪造内容，写出 `status = blocked` 的 `result.json` 并说明原因 |

与"朴素做法"的差别（对照 `self_check.md` 的检查项，而非未运行的基准分数）：把论文段落
直接贴进页面的做法没有页级证据映射（`evidence_quotes_verified` 会因 0 条证据失败）、
备注缺失或复读页面文字（`speaker_notes_present` / `notes_not_slide_copy` 失败）、
不经测量的固定文本框导致溢出（`no_text_overflow_estimate` 失败）、覆盖模板母版/
布局（`template_preserved` 失败）；起始草稿被丢弃而不是改写也会被 `starting_deck_adapted`
抓到。本 Skill 的演示运行在上述每一项上均通过，并且把"无法核验/无法渲染/缺少图片"
如实写进不确定性与状态字段，而不是静默产出看起来完整的成品。
