---
name: academic-ppt-ops
description: >
  学术 PPT 制作 skill——组会汇报、学位答辩、学术会议报告三大场景的原生可编辑
  PPTX 生成与修改。31 种学术页型（骨架/内容/强调/分析/学术五组）、五主题
  （academic_blue/gray_white/blue_gray/modern_navy 现代深蓝/violet_academic 紫色学术：左带封面、卡片要点、标题锚条）、三层 QA 闸门
  （内容占位/布局守卫 R01-R16/COM 渲染目检）、公式三级（Unicode/OMML/MathML）、
  模拟动画嵌入、模板槽位填充（套现成模板）、讲稿 DOCX 导出、数据直读出图。
  组会/答辩/汇报/做 PPT/改 PPT/出图表页/写公式页/套模板时先读。
  触发词：做 PPT / 做 PPTX / 组会汇报 / 组会PPT / 学位答辩 / 答辩幻灯 / 学术会议报告 / 汇报幻灯 / 改 PPT / 加
  一页 / 出图表页 / 写公式页 / 套模板 / 主题换色 / 讲稿 / 动画 / 学术PPT / defense slides。所有学术演示文稿场景。
metadata:
  author: ZZR-rui-997
  version: 1.0.7
  tags: [ppt, pptx, slides, academic, defense, groupmeeting, presentation, qa]
---

# DSH PPT Skill（学术汇报版）— M1

为组会汇报、学位答辩、学术会议报告生成**原生可编辑**的 PPTX。
python-pptx 结构化生成（非图片贴片），31 种学术页型，三层 QA 闸门。

## 何时用我

- 组会汇报（12+3 页六格结构）、答辩（25-40 页五段式）、会议报告（15-20 页无目录页）
- 修改/增补已有 deck（增量修改，QA 只重跑改动页）
- 把数据（CSV/表格/数字）变成原生图表页
- 嵌入模拟动画 mp4/GIF、写公式（受限 LaTeX → Unicode）

## 环境与硬约束（先读）

- 解释器：DSH 主运行时自带的 python（DSH 设置→运行时可查；PYTHONUTF8=1）
- 只依赖 python-pptx 1.0.2 / Pillow / lxml / stdlib。**无 matplotlib、无 jinja2、pip 被阻断**——不要尝试安装任何包。
- 渲染目检走 COM 导出（`export_slides.ps1`），双引擎：`-Engine auto`（默认）WPS(KWPP.Application) 优先、PowerPoint 回退（Office 未激活机器 WPS 全链可用）；LibreOffice 不可用。
- 中文字体：微软雅黑（本机显示），思源黑体（OFL，可分发）；英文 Arial。
- 脚本均在 `scripts/` 内，输出与中间产物写 `out/`，不写工作区根目录。

## 工作流（六步）

1. **读 profile 探测环境**：`profiles/profile.template.md`（用户偏好：语速/字号/配色）。
2. **路由**：新建 / 修改 / 填模板。场景判定：用户明说 > profile > 询问。
3. **写 outline.md**（停点1：把 outline 给用户确认后再生成）。
   格式：YAML front matter（scenario/title/theme/page_budget）+ `## <page_type>` 分页 + 每页字段 + `notes:`。
   字段契约见 `references/page_types.md`；三场景骨架见 `references/skeletons/groupmeeting.md`、`references/skeletons/defense.md`、`references/skeletons/conference.md`。
4. **生成 + QA（强制，不可跳）**：
   ```powershell
   $PY = <DSH 主运行时 python 路径>
   cd <workspace>/ppt-skill
   & $PY scripts/build_deck.py examples\outline_xxx.md -o out\deck.pptx
   & $PY scripts/qa_content.py out\deck.pptx --build-log out\deck.build_log.json --outline examples\outline_xxx.md
   & $PY scripts/qa_layout.py  out\deck.pptx --build-log out\deck.build_log.json --outline examples\outline_xxx.md
   & $PY scripts/qa_visual.py  out\deck.pptx --out-dir out\render
   & $PY scripts/qa_bg_contrast.py out\deck.pptx --render-dir out\render
   ```
   通过标准：**0 error**（warn 逐条确认）；COM 渲染成功 ≠ 通过，必须逐页看 PNG/contact_sheet。
   `qa_bg_contrast.py` 是 R16b 真实衬底色/图片像素对比度补充检查（warn 级，补 R16 透明文本框一律按白底看的盲区；需先跑 `qa_visual` 才有渲染图喂给它）。
5. **交付**（停点2）：deck + qa_report.json + 渲染预览，一起给用户。
   **实时预览约定**：QA 渲染完成后立即 `present` 两件——`out/render/contact_sheet.png`（全页拼图）+ 用户当前关注页的单页 PNG；用户点击交付卡片即在右栏放大查看（DSH 内置图片预览）。逐轮修改时每轮渲染后都 present 改动页，实现"边做边看"。
   **审阅面板约定**：qa_visual.py 现在会把 manifest.json（页号+PNG+QA 摘要）同步写一份到 `~/.dsh/sidebar-quote/ppt-review/latest/manifest.json`——DSH 设置→插件→「PPT 审阅」tab 每 1.5 秒轮询它，渲染页逐张出现；用户在面板里给页面打四档批注（保留/要改/删/存疑）+ 文字批注后点「保存批注给 skill」，批注落在 `~/.dsh/sidebar-quote/ppt-review/latest/deck-notes\notes.json`。
6. **增量修改**：只改 outline 对应页 → 重跑 build+QA → 渲染**只看改动页**。
   **读批注**：动手前先看 `~/.dsh/sidebar-quote/ppt-review/latest/deck-notes/notes.json` 是否存在——存在则逐页按 verdict（keep=不动/fix=按 comment 改/delete=从 outline 删页/question=先向用户确认）处理后重渲染改动页；处理完把该文件改名 notes.json.consumed 防重复消费。

## 硬规则（违反=返工）

- R01 正文 ≥18pt（12/14 仅限 caption/轴标签档）；R03 页标题 26pt；R04 溢出估算（全角 1.0 半角 0.55 系数）；R05 包围盒重叠 error。
- 一页一图；单页元素 ≤6；主色 ≤3；页码右下；备份页必须有「备份」标记。
- 反 AI 味：标题写结论句不写「实验结果一」；正文不居中；标题不加句号；禁装饰色条。
- 组会末页是 plan（下一步计划），**不是**「谢谢」；答辩必须有 limitation 与 thanks。
- 备注缺失会自动填骨架提示（【备注待补·建议要点】），交付前要么补全要么明确告诉用户。
- 字段缺失标「待补」，**不强造数据/引用**。

## 页型速查（31 种，详表 references/page_types.md）

- 结构 5：cover / toc / section / thanks / backup
- 内容 7：overview / bullets / two_col / table_page / image_page / result_media / html_page（F14 Edge 截图特殊视觉页）
- 强调 2：statement / quote
- 分析 5（SmartArt 视觉等价）：cycle / hierarchy / relationship / matrix / pyramid
- 学术 12：background / literature / framework / method / setup / result_chart / result_image / discussion / conclusion / limitation / blockers / plan

## QA 规则全文

R01-R16 见 `references/qa_rules.md`；qa_report.json 字段说明同文件。

## JSON deck 原语（deck_spec，F27）

除 outline.md 外，build_deck 直接吃 JSON spec（数据驱动建 deck，源自 harness-anything/dsh-ppt 调研）：

- spec 结构：`{"meta":{...}, "slides":[{"type":"页型","fields":{...},"notes":"..."}]}`。meta 同 outline 头块（scenario/title/theme/presenter/...）；slides 页型白名单 = outline 31 页型全集（unknown 直接拒）。
- 入口：`build_deck.py deck.deck.json -o out.pptx`（按扩展名 .json/.deck.json 或内容嗅探自动识别，source_kind 记进 build_log.json）；assets_dir = 输入文件所在目录，chart.data 等相对路径同 outline 语义。
- 校验：`deck_spec.py validate <spec.json>`（exit 2 = 有 problems）；`deck_spec.py from-outline <md> -o <spec.json>` 把现有 outline 转 spec（round-trip 已验证 15 页全通）。
- fields 最小字段校验见 deck_spec.MIN_FIELDS；逐页告警进 parse warnings，不阻塞构建。

## 审阅面板批注消费（notes_box，F28）

面板「PPT 审阅」保存的批注（含框选引用）由 skill 侧消费：

- 批注文件：`~/.dsh/sidebar-quote/ppt-review/latest/deck-notes/notes.json`，pages 数组 [{page,verdict,comment,box}]；verdict 四档 keep/fix/delete/question。
- 消费：`notes_box.py <deck.pptx> [--notes X] [--json] [--out 报告]`——box 归一化坐标(0-1)×13.3333/7.5in 换算后逐 shape 算 overlap，给出 matched（overlap 最大）+ top_candidates[:3]（shape_id/name/text_preview/overlap），供第 6 步修稿直接定位到元素。group 递归；越界页照记不崩。
- 框选来自面板 zoom 弹层「▭ 框选」：拖拽画框→引用写进 box={x,y,w,h}，随保存落盘。

## 构建即预览（F29，面板看制作过程）

build_deck.py 构建期把进度增写审阅面板（WorkBuddy 式「看到制作过程」）：

- 每页 render_page 后 emit_live_progress → `<deck>_render/manifest.json` 原子写并镜像 `~/.dsh/sidebar-quote/ppt-review/latest/`；page 条目 {page,label,building:true,png:null}。
- qa_visual.py 导出 PNG（-LiveManifest 每页增量写盘）→ 收口 building:false + png 绝对路径；审阅面板 1.5s 轮询即见逐页出现（先占位卡「第 N 页·标题」，导出后换真图）。
- 全链失败均降级不阻塞构建（预览是增强路径）；`--no-live` 关闭 qa 侧增量。
## 已知边界（v1.1 更新）

- 公式三级全通：L1 Unicode（缺省）/ L2 OMML 原生公式（`scripts/formulas.py` 的 `attach_omml_to_paragraph`，COM 验证真上标）/ L3 MathML→Edge 截图兜底。LaTeX 只支持受限子集（\frac \sqrt ^ _ 希腊 运算符，见 examples/formula_example.md）。
- 动画：`scripts/animations.py` 的 `apply_fade_all`（统一切换淡入，build 缺省启用）+ `reveal_sequence`（分步呈现）；COM 渲染不含动画=目检盲区。
- 多智能体并行：>6 页可用 `scripts/parallel_pages.py` split/merge（一页一 agent 各写各段 + 独立盲审，生成者≠审阅者）；≤6 页不拆发。
- 数据直读：outline 的 chart 写 `data: 文件.xlsx`（或 .csv）→ build 时自动展开（`scripts/data_feed.py`）。
- HTML 特殊视觉页：页型 `html_page`（`scripts/html_page.py`，Edge headless 截图，静态图仅装饰/示意图用）。
- MCP server：v1.2 可选；DSH 内用 COM + agent-desktop/windows-mcp 控制本地 PowerPoint。
- 模板槽位（F9）：`scripts/index_template.py` / `fill_template.py`，用户自带模板时先 index 再 fill。
- 套模板底版（F19 起步）：支持用户指定模板/底版（角色缺失不强造）；无指定=生成管线更灵活。fill 铁律：显式地址、editable=false 不动、保留原 run 格式。
- 讲稿导出（F17）：`scripts/export_speech.py outline.md -o out/speech.docx`。
- 图片式生成（F15）：`scripts/style_poster.py`——生图 prompt 翻译（主题色板→workbuddy_draw_image 调用）+ AI 生成图 provenance 备注审计；角色白名单 cover_bg/section_bg/promo_bg/decor，答辩/正文数据页 guard 拒绝（结果图必须真实文件）。样张先行：先出 1 张确认风格再批量。

## 调研来源（为什么长这样）

全量调研与决策依据见 `../research/research_report_main.md`（31 项借鉴功能×DSH 可实现性判定）与
`../research/design_dev_plan.md`（P1-P14 设计原则、F1-F26 功能清单、R01-R16 布局守卫）。
