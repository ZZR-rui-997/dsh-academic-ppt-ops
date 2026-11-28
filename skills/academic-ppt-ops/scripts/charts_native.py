# -*- coding: utf-8 -*-
"""charts_native — python-pptx 原生图表（F3，MVP 主路径）。

XL_CHART_TYPE 六种：column / bar / line / line_markers / pie / doughnut。
规范（design_dev_plan §5 F3）：
- chart.font 14pt、轴标题 18pt、轴刻度 ≥14pt
- series 颜色按主题 chart_cycle（Okabe-Ito）循环
- 柱/条默认带数据标签；饼/环显示百分比、禁 3D
- ≥2 系列自动底部图例；白底无边框
所有图表落盘后由 patch_chart_fonts 补三字槽（中文轴/图例不回退等线）。
"""
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.oxml.ns import qn
from lxml import etree

import deckkit

CHART_TYPES = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "line": XL_CHART_TYPE.LINE,
    "line_markers": XL_CHART_TYPE.LINE_MARKERS,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
    # 散点（判据阈值图常用）：以折线无标记近似，点序即数据序
    "scatter": XL_CHART_TYPE.LINE,
}


def _set_axis_title(axis, text, theme):
    if not text:
        return
    axis.has_title = True
    tf = axis.axis_title.text_frame
    tf.text = str(text)
    for p in tf.paragraphs:
        for r in p.runs:
            deckkit.style_run(r, theme, size=18, color="text")


def _style_axes(chart, theme, x_title=None, y_title=None, y_max=None):
    try:
        ca = chart.category_axis
        ca.has_major_gridlines = False
        ca.tick_labels.font.size = Pt(14)
        _set_axis_title(ca, x_title, theme)
    except Exception:
        pass
    try:
        va = chart.value_axis
        va.has_major_gridlines = True
        va.tick_labels.font.size = Pt(14)
        if y_max is not None:
            va.maximum_scale = y_max
        _set_axis_title(va, y_title, theme)
        gl = va.major_gridlines.format.line
        gl.color.rgb = deckkit.rgb(theme, "bg_soft")
        gl.width = Pt(0.75)
    except Exception:
        pass


def _series_colors(chart, theme):
    cycle = theme["colors"].get("chart_cycle", ["0072B2"])
    for i, ser in enumerate(chart.series):
        fore = ser.format.fill
        fore.solid()
        fore.fore_color.rgb = deckkit.rgb(theme, cycle[i % len(cycle)])
        ser.format.line.fill.background()


def add_chart(slide, theme, spec, x, y, w, h, name="chart"):
    """spec: {type, categories, series:[{name, values}], x_axis, y_axis,
              y_max?, data_labels?, percent_labels?}
    返回 GraphicFrame。"""
    ctype = CHART_TYPES.get(str(spec.get("type", "column")).lower())
    if ctype is None:
        raise ValueError(f"不支持的图表类型: {spec.get('type')}（可用: {sorted(CHART_TYPES)}）")
    data = CategoryChartData()
    cats = [str(c) for c in spec.get("categories", [])]
    data.categories = cats
    for s in spec.get("series", []):
        vals = list(s.get("values", []))
        # 数值容错：'—'/''/缺失 → None（断点），数字字符串转 float
        vals = [float(v) if str(v).replace('.', '', 1).replace('-', '', 1).strip().isdigit()
                else (float(v) if isinstance(v, (int, float)) else None) for v in vals]
        data.add_series(str(s.get("name", "系列")), vals)
    gf = slide.shapes.add_chart(ctype, Inches(x), Inches(y), Inches(w), Inches(h), data)
    if name:
        gf.name = name
    chart = gf.chart
    chart.has_title = False
    chart.has_legend = False
    is_pie = spec.get("type") in ("pie", "doughnut")
    if len(spec.get("series", [])) >= 2 and not is_pie:
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(14)
    elif is_pie:
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.RIGHT
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(14)

    plot = chart.plots[0]
    plot.gap_width = 60
    if is_pie:
        # 饼/环：百分比标签，散点色按 chart_cycle
        plot.has_data_labels = True
        dls = plot.data_labels
        dls.show_percentage = True
        dls.show_value = False
        dls.number_format = "0%"
        dls.number_format_is_linked = False
        dls.font.size = Pt(14)
        for i, pt_ in enumerate(chart.series[0].points):
            cycle = theme["colors"].get("chart_cycle", ["0072B2"])
            pt_.format.fill.solid()
            pt_.format.fill.fore_color.rgb = deckkit.rgb(theme, cycle[i % len(cycle)])
    elif str(spec.get("type")) in ("column", "bar"):
        plot.has_data_labels = True
        dls = plot.data_labels
        dls.font.size = Pt(14)
        dls.number_format = "0.##"
        dls.number_format_is_linked = False
        try:
            dls.position = XL_LABEL_POSITION.OUTSIDE_END
        except Exception:
            pass
        _series_colors(chart, theme)
    else:  # line / line_markers
        cycle = theme["colors"].get("chart_cycle", ["0072B2"])
        for i, ser in enumerate(chart.series):
            ln = ser.format.line
            ln.color.rgb = deckkit.rgb(theme, cycle[i % len(cycle)])
            ln.width = Pt(2.5)
            mk = ser.marker
            if mk is not None:
                mk.format.fill.solid()
                mk.format.fill.fore_color.rgb = deckkit.rgb(theme, cycle[i % len(cycle)])
    _style_axes(chart, theme,
                x_title=spec.get("x_axis"), y_title=spec.get("y_axis"),
                y_max=spec.get("y_max"))
    deckkit.patch_chart_fonts(chart, theme)
    # 图表底色白、无边框
    try:
        chart.chart_style = None
    except Exception:
        pass
    return gf


def set_white_bg(chart, theme):
    """chartSpace 层白底（默认继承即可，此处显式化以覆盖深色主题）。"""
    cs = chart._chartSpace
    spPr = cs.find(qn("c:spPr"))
    if spPr is None:
        spPr = etree.SubElement(cs, qn("c:spPr"))
    for child in list(spPr):
        spPr.remove(child)
    fill = etree.SubElement(spPr, qn("a:solidFill"))
    clr = etree.SubElement(fill, qn("a:srgbClr"))
    clr.set("val", str(theme["colors"].get("bg", "FFFFFF")).lstrip("#").upper())
    ln = etree.SubElement(spPr, qn("a:ln"))
    ln.set("w", "0")
    nofill = etree.SubElement(ln, qn("a:noFill"))
    return chart
