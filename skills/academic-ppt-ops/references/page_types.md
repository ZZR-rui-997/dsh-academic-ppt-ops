# 页型字典（31 页型 × 字段契约）

每页 = `## <page_type>` + 字段。字段名即契约；缺失字段多为 warn（build_log 里可见），少数 error。
所有文本字段支持受限 LaTeX 行内公式：`$...$` → Unicode（L1）。

## 结构组（5）

### cover（needs_title=False，不加页码）
| 字段 | 必填 | 说明 |
|---|---|---|
| title | ✅ | 主标题，40pt primary 居中 |
| subtitle | | 副标题 22pt |
| presenter / advisor / date | | 18pt 行（组会可只写 presenter/date） |

### toc（needs_title=True）
- `items`: 4-6 条（越界告警）。OVAL 序号 accent 圆 + 条目 20pt。

### section（needs_title=False）
- `title`（章节名）、`subtitle`、`no`（序号）。30pt primary 居中。

### thanks（needs_title=False）
- `title`（默认"谢谢，请各位老师批评指正"）、`subtitle`。组会场景**不建议**用此页。

### backup（needs_title=True）
- `body_ref`: 对应正文页码（缺失 warn）；`items` 或 `table`；右上角自动加橙色「备份」徽章。
- 备份页不进页数预算（page_budget.backup 单列）。

## 内容组（7）

### overview
- `headline`（兼作页标题）、`bullets`: 恰好三条（做了什么 / 果 / 卡）。
- 组会第 2 页专用；第一句话直接说结论。

### bullets
- `bullets`: 列表或 `{lead, rest}` 字典（lead 加粗）。>6 条 R09 告警；>5 条自动降 16→18 底线内调整。

### two_col
- `left`: {title, items}、`right`: {title, items}。中缝竖分隔线。

### table_page
- `table`: {headers[], rows[][], col_widths[](可选比例)}、`note`(12pt 底注)。cols>5 自动 14pt。

### image_page
- `image`: 本地路径（相对 workspace 或绝对）；`caption`(12pt)。图缺失→占位框+警告，**不阻塞**。

### result_media（F21）
- `video`: mp4 路径（优先）；`poster`: 封面帧；`gif`: Pillow 帧序列合成品；`caption`。
- mp4 → python-pptx add_movie（含 poster_frame）；GIF 放映时自动播放。

### html_page（F14）
- `html`: HTML 片段或完整文档（必填）；`source`: 溯源行；`notes`。
- Edge headless 截图（2560×1440）→ 贴图正文区。主题色经 CSS 变量注入。
- **静态图**：PPT 内不可编辑文字，仅用于复杂示意图/装饰页；数据图表一律走 result_chart。无浏览器/截图失败→占位框+warn 不阻塞。

## 强调组（2）

### statement（needs_title=False）
- `assertion`: ≤20 字断言句 32pt primary 居中（超长告警）；`support`: 16→18pt muted 支撑句。

### quote（needs_title=False）
- `text` 22pt、`author` / `source` 右对齐署名 14pt。

## 分析组（5，SmartArt 视觉等价 F24，节点 ≤8 且 ≥18pt）

### cycle — `steps`: [{name, desc?}] 3-8 项环形（CIRCULAR_ARROW 弧）
### hierarchy — `root`、`children`: 3-6 项（root 上、children 一行）
### relationship — `nodes`: [{name, x, y?}]（x/y 可省略走手工坐标）、`links`: [{a, b, label?}]（1-based 索引）
### matrix — `quads`: [{name, desc}] ×4 + `axis_x` / `axis_y` 轴标签（2×2 象限）
### pyramid — `layers`: [{name, desc?}] 3-5 层（顶→底）+ `side_notes`

## 学术组（12）

### background
- `title`（**断言句**：研究现状+缺口）、`points`: 3-4 条、`gap`: 一句研究缺口（底部 bg_soft 框）、`image`(可选)。
- 答辩 2-3 页；评委聚精会神听前三页。

### literature
- `compare`: {headers[], rows[][]} 三栏对比（已有方法→缺陷→切入点）或 `cards`: ≤4 张文献卡。

### framework
- `steps`: [{name, desc?}] ≤6 步横向流程框图；`current`: 1-based 高亮当前步；`note`。
- 圆角矩形 bg_soft + primary 边框 1.5pt，当前步 accent 高亮白字。

### method
- `points`: 要点（一页只放关键一个公式）；`formula`: 受限 LaTeX（淡蓝框 20pt primary 居中）；`formula_note`(12pt)。

### setup
- `items`: 左栏要点；`table`: 右栏参数表。

### result_chart（全 deck 重心）
- `title`/`assertion`: **结论句**（不写"实验结果一"）；
- `chart`: {type: column|bar|line|line_markers|pie|doughnut, categories[], series[{name, values[]}], y_axis?, y_max?}（原生可编辑图表）；
- `takeaways`: 左栏 2-3 条读图要点 18pt；`source`: 数据来源（缺→QA warn，F11 溯源）。
- 左 1/3 要点 + 右 2/3 图；一页一图。

### result_image
- 同 result_chart，`image` 替代 `chart`（实验截图/云图等）。`source` 同样必填。

### discussion
- 三栏：`theory`（理论解释）、`compare`（与已有结论对话）、`condition`（推广条件）。各 {title, items}。

### conclusion
- `items`: 3-5 条（R13），自动加「结论N」粗体前缀；条目与开头的 research question 对应。

### limitation
- `limits`: 左栏不足；`future`: 右栏未来工作。竖分隔线。主动交出弱点。

### blockers（组会专用）
- `issue`/`blockers`: 卡点；`options`: 备选方案；`questions` / `ask` / `questions_for_advisor`（同 plan 页的键名）: 需老师判断的事（橙色框）。

### plan（组会末页，不是致谢）
- `headline`（兼作页标题）、`items`: 下一步计划、`ask`/`questions_for_advisor`: 请示事项（底部框）。

## 降级规则

未知页型 → bullets 降级（告警可见）。字段名写错不影响生成（宽松解析，warnings 列出），
但 QA 会把缺关键字段标为 warn——交付前清干净。
