---
name: academic-ppt-ops
description: >
  学术 PPT 制作 skill——组会汇报、学位答辩、学术会议报告三大场景的原生可编辑
  PPTX 生成与修改。31 种学术页型（骨架/内容/强调/分析/学术五组）、四主题
  （academic_blue/gray_white/blue_gray/violet_academic 低饱和紫）、三层 QA 闸门
  （内容占位/布局守卫 R01-R16/COM 渲染目检）、公式三级（Unicode/OMML/MathML）、
  模拟动画嵌入、模板槽位填充（套用户自备模板）、讲稿 DOCX 导出、数据直读出图。
  组会/答辩/汇报/做 PPT/改 PPT/出图表页/写公式页/套模板时先读。
metadata:
  version: 1.0.2
  author: ZZR-rui-997
  tags: [ppt, pptx, slides, academic, defense, groupmeeting, presentation, qa]
---

# Academic PPT Skill — 原生可编辑学术汇报

为组会汇报、学位答辩、学术会议报告生成**原生可编辑**的 PPTX：python-pptx 结构化生成
（不是图片贴片），31 种学术页型，三层 QA 闸门，公式/动画/讲稿/数据直读都在 scripts 里。

## 何时用我

- 组会汇报（12+3 页六格结构）、答辩（25-40 页五段式）、会议报告（15-20 页无目录页）
- 修改/增补已有 deck（增量修改，QA 只重跑改动页）
- 把数据（CSV/XLSX/表格/数字）变成原生图表页
- 嵌入模拟动画 mp4/GIF、写公式（受限 LaTeX → Unicode / OMML / 截图）
- 套用用户自己的模板（槽位索引 + 填充）

## 环境与硬约束（先读）

- 解释器：任意 **Python 3.10+**。必需依赖 `python-pptx`、`Pillow`、`lxml`；讲稿导出另需
  `python-docx`；数据直读（xlsx/csv）另需 `pandas`。**不依赖 matplotlib / jinja2**，不要为
  图表引入它们——图表走 pptx 原生 chart API，复杂图走 Pillow 降级贴图。
- 全部脚本在 `<skill dir>/scripts/`，直接 `python scripts/<name>.py --help` 查看参数；
  输出与中间产物写 `out/`，不写工作区根目录。
- 渲染目检（可选但推荐）：Windows + 本机安装 Microsoft PowerPoint 时用
  `scripts/export_slides.ps1` 走 COM 导出每页 PNG；非 Windows 或没有 PowerPoint 时跳过
  渲染，用 `scripts/contact_sheet.py` + QA 报告的几何数据做目检替代，并在交付时说明。
- 中文字体：微软雅黑（Windows 常见）；对外分发改用思源黑体（OFL，可自由分发）；西文 Arial。

## 工作流（六步）

1. **读 profile 探测偏好**：`profiles/profile.template.md`（语速/字号/配色/场景排序）。用户没有
   档案就按默认值，需要确认的点口头问一次。
2. **路由**：新建 / 修改已有 deck / 套模板。场景判定：用户明说 > profile > 询问。
3. **写 outline.md**（停点 1：先把 outline 给用户确认，再生成）。
   格式：YAML front matter（scenario/title/theme/page_budget）+ `## <page_type>` 分页 + 每页字段
   + `notes:`。字段契约见 `references/page_types.md`；三场景骨架见
   `references/skeletons/groupmeeting.md`、`references/skeletons/defense.md`、
   `references/skeletons/conference.md`。本包**不附带**示例 outline——内容（题目/数据/结论）
   必须来自用户自己的材料，不要编造。
4. **生成 + QA（强制，不可跳）**：
   ```bash
   cd <skill dir>
   python scripts/build_deck.py <outline>.md -o out/deck.pptx
   python scripts/qa_content.py out/deck.pptx --build-log out/deck.build_log.json --outline <outline>.md
   python scripts/qa_layout.py  out/deck.pptx --build-log out/deck.build_log.json --outline <outline>.md
   python scripts/qa_visual.py  out/deck.pptx --out-dir out/render
   ```
   通过标准：**0 error**（warn 逐条确认）。COM 渲染成功 ≠ 通过——必须逐页看 PNG 或
   `contact_sheet.py` 拼出的总览图。
5. **交付**（停点 2）：deck + qa_report.json + 渲染预览一起给用户。
6. **增量修改**：只改 outline 对应页 → 重跑 build + QA → 渲染**只看改动页**。

## 硬规则（违反=返工）

- R01 正文 ≥18pt（12/14 仅限 caption/轴标签档）；R03 页标题 26pt；R04 溢出估算（全角 1.0
  半角 0.55 系数）；R05 包围盒重叠 error。
- 一页一图；单页元素 ≤6；主色 ≤3；页码右下；备份页必须有「备份」标记。
- 反 AI 味：标题写结论句，不写「实验结果一」；正文不居中；标题不加句号；禁装饰色条。
- 组会末页是 plan（下一步计划），**不是**「谢谢」；答辩必须有 limitation 与 thanks。
- 备注缺失会自动填骨架提示（【备注待补·建议要点】），交付前要么补全要么明确告诉用户。
- 字段缺失标「待补」，**不强造数据/引用**。

## 页型速查（31 种，详表 references/page_types.md）

- 结构 5：cover / toc / section / thanks / backup
- 内容 7：overview / bullets / two_col / table_page / image_page / result_media / html_page
  （html_page 走 Edge headless 截图，仅装饰/示意图用）
- 强调 2：statement / quote
- 分析 5（SmartArt 视觉等价）：cycle / hierarchy / relationship / matrix / pyramid
- 学术 12：background / literature / framework / method / setup / result_chart /
  result_image / discussion / conclusion / limitation / blockers / plan

## 主题（4 个，`themes/*.json`）

`academic_blue`（默认）/ `gray_white`（近黑主色）/ `blue_gray`（低饱和）/ `violet_academic`
（紫金）。主题只是配色 + 字号 + 装饰开关的 JSON，可复制一份改色自建；不含任何模板文件。

## QA 规则全文

R01-R16 见 `references/qa_rules.md`；qa_report.json 字段说明同文件。三层闸门分工：
`scripts/qa_content.py`（占位/字段完整性/场景硬规则）、`scripts/qa_layout.py`（静态几何与字号
守卫）、`scripts/qa_visual.py`（COM 渲染调度 + 目检清单）。

## 模板槽位（套用用户自备模板）

本包**不附带任何模板文件**。当用户给出自己的 `template.pptx` 时：

1. **索引**：`python scripts/index_template.py template.pptx -o slots.json`
   → 列出每页的可编辑形状、shape_id、文本框角色、是否 `editable`。
2. **写 edits.json**：每处修改显式写 `slide` + `shape_id` + 动作（`replace_text` /
   `set_text` / `replace_image`）。不要用「第几个文本框」这类模糊定位。
3. **填充**：`python scripts/fill_template.py template.pptx edits.json -o out/deck.pptx`

铁律：`editable=false` 的形状一律不动；`replace_text` 保留原 run 的字体/字号/颜色；模板缺某个
角色时不强造（跳过并写进报告）。**有指定模板 = 优先套模板；没有指定 = 走生成管线**（生成管线
对版式更自由）。

## 已知边界

- 公式三级：L1 Unicode（缺省，受限 LaTeX 子集 `\frac \sqrt ^ _`、希腊字母、运算符，见
  `examples/formula_example.md`）/ L2 OMML 原生公式（`formulas.attach_omml_to_paragraph`，
  PowerPoint 内双击可编辑）/ L3 MathML → Edge 截图兜底（精确排版时用）。
- 动画：`animations.apply_fade_all`（统一切换淡入，build 缺省启用）+
  `animations.reveal_sequence`（分步呈现）；**COM 渲染不含动画**，动画效果是目检盲区，交付时
  要提醒用户自己看。
- 多智能体并行：>6 页可用 `scripts/parallel_pages.py split/merge`（一页一 agent 各写各段 +
  独立盲审，生成者 ≠ 审阅者）；≤6 页不拆发。
- 数据直读：outline 的 chart 写 `data: 文件.xlsx`（或 .csv）→ build 时 `scripts/data_feed.py`
  自动展开为 categories/series。
- 讲稿导出：`scripts/export_speech.py <outline>.md -o out/speech.docx`（notes → DOCX 讲稿）。
- 图片式整页（仅装饰页）：`scripts/style_poster.py` 把主题色板 + 场景翻成生图 prompt（配
  agent 的生图工具调用），并把 AI 生成标记写进备注供审计。角色白名单
  `cover_bg/section_bg/promo_bg/decor`；**答辩/正文数据页拒绝 AI 生图**，结果图必须引用真实
  数据文件。样张先行：先出 1 张确认风格再批量。
- COM 相关（`scripts/export_slides.ps1`、`scripts/_f23_export.ps1`）只在 Windows + 本机
  PowerPoint 可用；其它平台用 `scripts/qa_layout.py` 的几何结果 + 手工目检替代。

## 吸收资产（`absorbed/`）

`absorbed/anthropic-pptx/`（来源 anthropics/skills 的 pptx skill，目录级 Apache-2.0；登记表
`absorbed-registry.yaml`）——OOXML 结构校验层整组，与本 skill 的生成 / QA 管线互补：

- **结构级第二校验**（schema 驱动）：生成或改稿后可跑 `absorbed/anthropic-pptx/` 里的结构
  校验入口 `validate.py`（位于其 `scripts/office/` 子包内），其 `validators/pptx.py` 按
  `schemas/` 的 38 张 ISO/IEC 29500 XSD 校验 OOXML 结构是否合法——布局守卫（R01-R16）查
  「排得好不好看」，这层查「XML 结构是否规范、PowerPoint 会不会打开报修复」。
- **`--original` 基线对照**：改稿场景保留原始 deck 作对照基线，只允许差异归因于用户要求的修改。
- **`thumbnail.py` 降级路径**：PowerPoint COM 不可用时，用其缩略图渲染替代目检。
- **方法论吸收**（license 存疑只重写不搬文件，见 `absorbed-registry.yaml`）：Breadcrumb Bar /
  ghost deck test / 时间预算表（10min 报告 ≈ 8-10 页）；DOCX/PDF → pptx 的解析-映射顺序；
  页级 claim+evidence plan.json 中间表示（L1 闸门机读形态，待落地）。
- 许可：Apache-2.0，原件 `absorbed/anthropic-pptx/LICENSE.txt` 随包保留、内容未修改；详见包根
  `THIRD_PARTY.md`。

## 第三方素材

本包不附带任何第三方模板、主题母版或图片素材；`themes/*.json` 是纯参数文件。
`references/design_rules.md` 里引用的版式思路来自公开发布的学术模板
（CC BY-NC-SA 4.0），仅作设计参考、**未**打包进本包。详见包根 `THIRD_PARTY.md`。