# QA 规则（R01-R16）与三层闸门

## 三层闸门（强制顺序，全过才交付）

1. **qa_content.py**（内容层）：占位词（xxx/TODO/lorem/[insert/待填/占位 → error；待补/待完善/待核 → warn）、一页多图 R08、source 缺失、备注审计（字数/时长）、build_warnings 透传。
2. **qa_layout.py**（布局层）：R01-R16 静态检查（读回 PPTX 实测形状坐标）。
3. **qa_visual.py**（渲染层）：PowerPoint COM 导出逐页 PNG → contact_sheet 拼图 → **agent/人逐页目检**。COM 渲染成功 ≠ 通过。

## 布局守卫 R01-R16

| 规则 | 内容 | 级别 |
|---|---|---|
| R01 | 正文字号 ∈ {15,16,17} 或 <12 → 违规；12/14 仅 caption/轴标签档 | error |
| R02 | 轴标签 ≥14pt、轴标题 ≥18pt | error |
| R03 | 标题带（y≤1.3）须有 26pt run；EXEMPT_R03={cover,section,statement,quote,thanks} | error |
| R04 | 文本溢出：est_lines（全角 1.0 / 半角 0.55）× LINE_FACTOR 1.35 × 容差 1.10 > 框高 | error |
| R05 | 实心元素包围盒重叠 >0.05 in² | error |
| R06 | 页码存在且 x>11.5 y>6.7（cover 豁免） | error |
| R07 | 占位词 | error |
| R08 | 一页一图 | error |
| R09 | 单页元素 >6 | warn |
| R10 | 左缘对齐差 0.06-0.15in | warn |
| R11 | 主色 >3（EXEMPT_COLORS 近白 F8+/近黑 0-3 开头不计） | warn |
| R12 | 页数超 page_budget | warn |
| R13 | conclusion 条目 ∉ [3,5] | warn |
| R14 | backup 页缺「备份」标记 | warn |
| R15 | result_* 标题非断言句（启发式） | info |
| R16 | 文字-背景 WCAG 对比度 <4.5:1 且非 bold（背景取形状 fill，无 fill 按白底） | warn |

**通过标准：0 error 且 warn 逐条确认。**

## qa_report.json 字段

```json
{
  "qa_content": {"errors": [], "warnings": [], "notes_audit": {...}, "counts": {"slides": N}},
  "qa_layout":  {"errors": [], "warnings": [], "infos": []}
}
```
文件名随 deck：`out/<deck>.qa_report.json`。errors 逐条含 rule/page/msg，修复后**只重跑对应层**，
渲染目检只看改动页。

## 修复闭环（经验值）

- QA 抓到 error → 先判断「QA 规则 bug」还是「版式真违规」：对照本表；规则 bug 修 qa_layout.py，真违规修 layouts*.py 或 outline。
- 重叠类（R05）先做数学核对：bbox 交叠宽×高 vs 报错 in²，对上了再改坐标。
- 字号类（R01）优先改 layouts 常量，不改 outline 文本。
- 控制台 GBK 乱码不影响判断：以 qa_report.json / 落盘 txt（UTF-8）为准。

## 已知盲区

- COM 渲染不含动画效果（F22 v1.1 注入的切换/分步在 PNG 里不可见）——动画页人工放映验证。
- 溢出估算对英文长单词误差约 10%（全角/半角混合段落），目检兜底。
