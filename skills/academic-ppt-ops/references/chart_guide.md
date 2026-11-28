# 图表指南（原生 vs Pillow 降级）

## 决策树

1. 数据能表达为 categories + series（数值序列）？→ **原生图表**（可编辑，优先）。
2. 需要 scatter / 双轴 / 误差棒 / 复杂标注？→ **Pillow 降级**（贴图，2200×1400 @2x）。
3. 一页超过一个图？→ 违反 R08，拆页。

## 原生图表（charts_native.py）

支持 6 种 `XL_CHART_TYPE`：

| outline type | 图型 | 备注 |
|---|---|---|
| column | 柱状 | 默认 OUTSIDE_END 数据标签（0.##） |
| bar | 条形 | 同上 |
| line | 折线 | 线宽 2.5pt，无 marker |
| line_markers | 折线+点 | marker 同系列色 |
| pie | 饼 | show_percentage、各点按 chart_cycle 上色、禁 3D |
| doughnut | 环 | 同饼 |

约定：
- 系列色按 theme.chart_cycle（Okabe-Ito）循环。
- 轴标题 18pt、chart.font 14pt、legend ≥2 系列自动底部（pie 右侧）。
- value_axis 网格 bg_soft 0.75pt；category_axis 无网格；白底。
- `y_max` 可选；数值容错：'—'/空 → None 断点。
- `patch_chart_fonts` 在 add_chart 末尾统一补三字槽（轴/图例/标签中文不回退等线）。

## Pillow 降级（charts_pillow.py）

仅 line / bar / scatter 三种（column/pie 必须走原生）。

- 画布 2200×1400（@2x，贴入 6.06×3.86in 框后打印清晰）；PAD 200/80/120/180。
- 线宽 6px、marker 10px、轴标签 44px、刻度 36px、图例 40px。
- 字体链：msyh.ttc → simhei.ttf → **抛错不静默**（中文乱码比失败更糟）。
- nice ticks 步长 1/2/2.5/5；网格 bg_soft；轴框线深灰。
- 输出 PNG → `deckkit.add_image` 适配框等比居中。

## 字号底线（R02）

- 轴标题 ≥18pt、轴标签 ≥14pt、图例 ≥14pt；原生图表由 patch 统一保证，Pillow 由像素字号保证。

## 来源行（F11 溯源）

- result_chart / result_image 必填 `source`（数据来源/算例编号/文献）。
- 缺失 → qa_content warn（不算 error 但交付前必须补或向用户确认）。
- 页面底部 12pt：「数据来源：…」。
