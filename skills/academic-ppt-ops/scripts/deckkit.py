# -*- coding: utf-8 -*-
"""deckkit — PPT skill 共享工具层。

layouts.py 与各图表模块共用。职责：
- 主题加载与颜色/字体/字号解析
- 16:9 空白 deck 创建（13.333 x 7.5 in）
- 文本框/项目符号/形状/连接线/表格/图片/页码/备注 的统一样式入口
- CJK 三字槽补槽：python-pptx 的 font.name 只写 <a:latin> 槽，中文会被 PowerPoint
  回退到主题默认东亚字体（等线），必须补 <a:ea>/<a:cs> 两槽
- 图表 XML 全量字体补槽（轴/图例/数据标签）

硬约束：只依赖 python-pptx / lxml / stdlib（DSH 固定包集合，无网络安装能力）。
"""
import json
import math
import os

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.ns import qn
from lxml import etree

# ---------------------------------------------------------------- 常量
SLIDE_W_EMU = 12192000          # 13.3333 in，标准 16:9
SLIDE_H_EMU = 6858000           # 7.5 in
W_IN = 12192000 / 914400.0
H_IN = 7.5
MARGIN_IN = 0.5
# 页标题：26pt 粗体 primary，y=0.45 x=0.6；正文区 y ∈ [1.5, 6.9]
TITLE_X, TITLE_Y, TITLE_W, TITLE_H = 0.6, 0.45, 12.13, 0.75
BODY_TOP, BODY_BOTTOM = 1.5, 6.9
# 页码：右下角 12pt muted
PAGENUM_X, PAGENUM_Y, PAGENUM_W, PAGENUM_H = 12.55, 7.08, 0.7, 0.3

_THEME_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "themes")

_ALIGN = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}
_ANCHOR = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}


# ---------------------------------------------------------------- 主题
def load_theme(ref):
    """ref=主题名（academic_blue）或 json 路径。返回 theme dict。"""
    path = ref if os.path.isfile(ref) else os.path.join(
        _THEME_DIR, ref if ref.endswith(".json") else ref + ".json")
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def rgb(theme, key):
    """key=主题色名（primary/accent/...）或裸十六进制（如 FFFFFF）。"""
    c = theme["colors"].get(key, key)
    return RGBColor.from_string(str(c).lstrip("#").upper())


def scale(theme, role, default=18):
    return theme.get("type_scale", {}).get(role, default)


# ---------------------------------------------------------------- 字体三字槽
def _patch_font_slots(rPr, latin=None, ea=None):
    """确保 rPr 的 a:latin / a:ea / a:cs 三槽齐全。

    schema 顺序要求 latin → ea → cs 且位于 rPr 子元素尾部区段；本生成器不会
    产生 sym/hlinkClick/rtl/extLst 等后继元素，故按序追加合法。
    """
    def _ensure(tag, typeface):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", typeface)

    if latin:
        _ensure("a:latin", latin)
    if ea:
        _ensure("a:ea", ea)
        _ensure("a:cs", ea)


def style_run(run, theme, size=None, bold=None, color=None, font_key="body", italic=None):
    """统一样式入口：拉丁字符走 Arial，中文走主题 ea 字体（微软雅黑）。"""
    f = run.font
    if size is not None:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if italic is not None:
        f.italic = italic
    if color is not None:
        f.color.rgb = rgb(theme, color)
    fonts = theme["fonts"]
    f.name = fonts.get("latin", "Arial")            # a:latin
    _patch_font_slots(run._r.get_or_add_rPr(), ea=fonts.get(font_key, "微软雅黑"))


def patch_chart_fonts(chart, theme):
    """图表 XML 内所有 defRPr/rPr 补三字槽（轴标题/刻度/图例/数据标签）。"""
    ea = theme["fonts"].get("body", "微软雅黑")
    latin = theme["fonts"].get("latin", "Arial")
    n = 0
    for tag in ("a:defRPr", "a:rPr"):
        for rpr in chart._chartSpace.iter(qn(tag)):
            _patch_font_slots(rpr, latin=latin, ea=ea)
            n += 1
    return n


# ---------------------------------------------------------------- deck / slide
def new_deck(theme):
    prs = Presentation()
    prs.slide_width = Emu(SLIDE_W_EMU)
    prs.slide_height = Emu(SLIDE_H_EMU)
    return prs


def add_blank_slide(prs, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])   # 6 = 空白版式
    bg = str(theme["colors"].get("bg", "FFFFFF")).lstrip("#").upper()
    if bg != "FFFFFF":
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = rgb(theme, "bg")
    return slide


# ---------------------------------------------------------------- 文本
def add_text(slide, theme, x, y, w, h, text, size=18, bold=False, color="text",
             font_key="body", align="l", line_spacing=1.12, space_after=4,
             name=None, anchor="t", wrap=True):
    """多行文本框：\\n 分段。返回 shape。"""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = _ANCHOR[anchor]
    lines = str(text).split("\n")
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = _ALIGN[align]
        if line_spacing:
            p.line_spacing = line_spacing
        if space_after and i < len(lines) - 1:
            p.space_after = Pt(space_after)
        run = p.add_run()
        run.text = ln
        style_run(run, theme, size=size, bold=bold, color=color, font_key=font_key)
    return tb


def add_bullets(slide, theme, x, y, w, h, items, size=18, color="text", font_key="body",
                gap_pt=8, line_spacing=1.15, name=None, bullet=True, vbalance=False):
    """真项目符号（buChar • + 0.25in 悬挂缩进）。

    items: list[str] 或 list[(bold_lead, rest)]——lead 加粗（如「结论1：」）。
    vbalance: 短内容页垂直均衡——先估行数，把整块下移到 (y..y+h) 内垂直居中，
    条目间距按剩余高度放大（上限 2.2× gap_pt），消除「上半页满、下半页空」。
    """
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    if vbalance and items:
        # 估算总高度（est_lines 与 QA R04 同口径）：行高 = size(pt)/72 * 1.35 in
        # 均衡手段=放大条目间距（≤2.5×）+行距（≤1.3），**不移动文本框**——
        # 移动 bbox 会撞下方元素（R05 实测教训 v1.1.1）。
        line_h = size / 72.0 * 1.35
        total_lines = 0
        for it in items:
            txt = (it[0] + " " + it[1]) if isinstance(it, tuple) else str(it)
            total_lines += max(1, est_lines(txt, w - 0.25, size))
        gap_in = gap_pt / 72.0
        content_h = total_lines * line_h + max(0, len(items) - 1) * gap_in
        free = h - content_h
        if free > 0.6 and len(items) > 1:  # 只有明显富余时才均衡
            gap_in = min(gap_in + free / max(1, (len(items) - 1) * 2.0),
                         gap_pt * 2.5 / 72.0)
            gap_pt = max(6, round(gap_in * 72))
            line_spacing = max(line_spacing, min(1.3, line_spacing + free / 20.0))
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = line_spacing
        p.space_after = Pt(gap_pt)
        pPr = p._p.get_or_add_pPr()
        if bullet:
            pPr.set("marL", "228600")            # 0.25in
            pPr.set("indent", "-228600")         # 悬挂缩进
            buFont = etree.SubElement(pPr, qn("a:buFont"))
            buFont.set("typeface", "Arial")
            buChar = etree.SubElement(pPr, qn("a:buChar"))
            buChar.set("char", "•")
        lead, rest = item if isinstance(item, tuple) else (None, item)
        if lead:
            r1 = p.add_run()
            r1.text = lead
            style_run(r1, theme, size=size, bold=True, color=color, font_key=font_key)
        r2 = p.add_run()
        r2.text = (" " if lead else "") + rest
        style_run(r2, theme, size=size, bold=False, color=color, font_key=font_key)
    return tb


def add_title(slide, theme, text, name="title"):
    # 主题装饰开关：decoration.title_anchor == "left_bar" 时标题左侧加短竖条锚点
    # （版式手法：竖条给标题定位，非横贯装饰线，不触发反 AI 味的装饰线检查）
    deco = theme.get("decoration") or {}
    if deco.get("title_anchor") == "left_bar":
        add_shape(slide, theme, MSO_SHAPE.RECTANGLE,
                  TITLE_X - 0.14, TITLE_Y + 0.06,
                  deco.get("title_bar_width_in", 0.045),
                  deco.get("title_bar_height_in", 0.62),
                  fill="primary", line=None, name="title_anchor")
    return add_text(slide, theme, TITLE_X, TITLE_Y, TITLE_W, TITLE_H, text,
                    size=scale(theme, "page_title", 26), bold=True, color="primary",
                    font_key="heading", name=name)


def add_pagenum(slide, theme, no, name="pagenum"):
    return add_text(slide, theme, PAGENUM_X, PAGENUM_Y, PAGENUM_W, PAGENUM_H, str(no),
                    size=12, color="muted", align="r", name=name)


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = str(text or "")


# ---------------------------------------------------------------- 形状
def add_shape(slide, theme, preset, x, y, w, h, fill="bg_soft", line="primary",
              line_pt=1.5, text=None, size=18, color="text", bold=False,
              align="c", anchor="m", name=None, radius=None, font_key="body",
              line_spacing=1.1, text_h=None):
    """text_h：形状内文本的估算行高容器（in）。缺省=0.8×形状高（QA R04 用它判溢出，
    传更贴近真实可用高度的值可避免误报）。"""
    shp = slide.shapes.add_shape(preset, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        shp.name = name
    try:
        shp.shadow.inherit = False
    except Exception:
        pass
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(theme, fill)
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = rgb(theme, line)
        shp.line.width = Pt(line_pt)
    if radius is not None and preset == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    if text is not None:
        tf = shp.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = Inches(0.08)
        tf.margin_top = tf.margin_bottom = Inches(0.04)
        tf.vertical_anchor = _ANCHOR[anchor]
        for i, ln in enumerate(str(text).split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = _ALIGN[align]
            p.line_spacing = line_spacing
            run = p.add_run()
            run.text = ln
            style_run(run, theme, size=size, bold=bold, color=color, font_key=font_key)
    return shp


def add_arrow(slide, theme, x, y, w, h, color="muted", name=None):
    return add_shape(slide, theme, MSO_SHAPE.RIGHT_ARROW, x, y, w, h,
                     fill=color, line=None, name=name or "arrow")


def add_connector(slide, theme, x1, y1, x2, y2, color="muted", pt=1.5, name=None):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                   Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    if name:
        c.name = name
    c.line.color.rgb = rgb(theme, color)
    c.line.width = Pt(pt)
    try:
        c.shadow.inherit = False
    except Exception:
        pass
    return c


def add_image(slide, path, x, y, w=None, h=None, name=None):
    pic = slide.shapes.add_picture(path, Inches(x), Inches(y),
                                   Inches(w) if w else None, Inches(h) if h else None)
    if name:
        pic.name = name
    return pic


# ---------------------------------------------------------------- 表格
def _cell_border_bottom(cell, color_hex, pt):
    """底部边框（booktabs 风）。lnB 需位于 tcPr fill 属性之前，insert(0)。"""
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("a:lnB"))
    if old is not None:
        tcPr.remove(old)
    ln = etree.Element(qn("a:lnB"))
    ln.set("w", str(int(Pt(pt))))
    ln.set("cap", "flat")
    fill = etree.SubElement(ln, qn("a:solidFill"))
    clr = etree.SubElement(fill, qn("a:srgbClr"))
    clr.set("val", color_hex.lstrip("#").upper())
    tcPr.insert(0, ln)


def add_table(slide, theme, x, y, w, h, data, col_widths=None, header=True,
              font_size=16, name=None, align_body="auto", row_h=None):
    """学术表：表头 primary 白字粗体，正文隔行 bg_soft，横向 booktabs 线。

    data: list[list[str]]；align_body: auto|l|c（auto=首列左对齐其余居中）。
    """
    rows, cols = len(data), len(data[0])
    gf = slide.shapes.add_table(rows, cols, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        gf.name = name
    tbl = gf.table
    tbl.first_row = False
    tbl.horz_banding = False
    if col_widths:
        total = float(sum(col_widths))
        for i, cw in enumerate(col_widths):
            tbl.columns[i].width = Emu(int(Inches(w) * cw / total))
    head_h = Inches(0.42) if header else 0
    body_h = Emu(int((Inches(h) - head_h) / max(1, rows - (1 if header else 0))))
    for ri, row in enumerate(data):
        tbl.rows[ri].height = Emu(int(head_h)) if (header and ri == 0) else body_h
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.08)
            cell.margin_top = cell.margin_bottom = Inches(0.03)
            is_head = header and ri == 0
            if is_head:
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(theme, "primary")
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(
                    theme, "bg_soft" if ri % 2 == 0 else "FFFFFF")
            _cell_border_bottom(cell, str(theme["colors"].get(
                "primary" if is_head else "muted")).lstrip("#"),
                1.2 if is_head else 0.75)
            align = "c" if is_head else (
                "l" if (align_body == "auto" and ci == 0) else
                ("c" if align_body == "auto" else align_body))
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = _ALIGN[align]
            run = p.add_run()
            run.text = str(val)
            style_run(run, theme, size=font_size, bold=is_head,
                      color="FFFFFF" if is_head else "text")
    return gf


# ---------------------------------------------------------------- 估算（QA/布局共用口径）
def est_lines(text, width_in, size_pt):
    """估算换行行数：全角 1.0、半角 0.55 字宽（qa_layout R04 同口径）。"""
    per_line = max(1, int(width_in * 72 / size_pt))
    units = 0.0
    for ch in str(text):
        units += 1.0 if ord(ch) > 0x2E80 else 0.55
    return max(1, math.ceil(units / per_line))
