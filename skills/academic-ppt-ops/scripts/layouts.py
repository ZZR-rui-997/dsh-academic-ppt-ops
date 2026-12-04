# -*- coding: utf-8 -*-
"""layouts — 30 页型渲染引擎（F2/F24，MVP）。

页型分四组：结构 5（cover/toc/section/thanks/backup）、内容 6（overview/bullets/
two_col/table_page/image_page/result_media）、强调 2（statement/quote）在本书；
分析 5（cycle/hierarchy/relationship/matrix/pyramid）与学术 12（background/
literature/framework/method/setup/result_chart/result_image/discussion/conclusion/
limitation/blockers/plan）在 layouts_academic.py。

每个渲染器 fn(slide, theme, fields, ctx) -> warnings[list[str]]。
ctx: {'meta', 'page_no', 'total', 'assets_dir'}。所有文本经 formulas.translate_inline
（$...$ 受限 LaTeX → Unicode L1）。
"""
import os

from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR

import deckkit
import formulas
from outline_parser import KNOWN_PAGE_TYPES

BODY_L, BODY_R = 0.6, 12.73          # 正文左右边界
BODY_W = BODY_R - BODY_L


def T(text):
    return formulas.translate_inline(text)


# ---------------------------------------------------------------- 通用小件
def fit_image_box(path, x, y, max_w, max_h):
    """按原图比例求最大适配框（居中）。"""
    from PIL import Image
    with Image.open(path) as im:
        iw, ih = im.size
    scale = min(max_w / iw, max_h / ih, 1.0)
    w, h = iw * scale, ih * scale
    return x + (max_w - w) / 2, y + (max_h - h) / 2, w, h


def _bullets_or_text(slide, theme, x, y, w, h, val, size=18, gap=8):
    if isinstance(val, list):
        deckkit.add_bullets(slide, theme, x, y, w, h, [T(str(i)) for i in val],
                            size=size, gap_pt=gap)
    else:
        deckkit.add_text(slide, theme, x, y, w, h, T(str(val)), size=size)


def _warn_missing(f, keys):
    return [f"缺少字段 {k}" for k in keys if k not in f]


# ---------------------------------------------------------------- 结构组
def cover(slide, theme, f, ctx):
    warns = []
    meta = ctx.get("meta", {})
    deco = theme.get("decoration") or {}
    if deco.get("cover") == "left_band":
        return _cover_left_band(slide, theme, f, ctx, warns)
    title = f.get("title") or meta.get("title") or "（标题待补）"
    if "title" not in f and not meta.get("title"):
        warns.append("cover 缺 title（页面与 front matter 均未提供）")
    deckkit.add_text(slide, theme, 1.0, 2.5, 11.33, 1.6, T(title),
                     size=deckkit.scale(theme, "cover_title", 40), bold=True,
                     color="primary", font_key="heading", align="c", anchor="m")
    sub = f.get("subtitle") or meta.get("scenario_label") or ""
    if sub:
        deckkit.add_text(slide, theme, 1.0, 4.2, 11.33, 0.7, T(sub),
                         size=22, color="muted", align="c")
    who = []
    for key in ("presenter", "advisor"):
        v = f.get(key) or meta.get(key)
        if v:
            who.append(str(v))
    date = f.get("date") or meta.get("date")
    if date:
        who.append(str(date))
    if who:
        deckkit.add_text(slide, theme, 1.0, 5.6, 11.33, 0.6, "   ".join(who),
                         size=18, color="text", align="c")
    return warns


def _cover_left_band(slide, theme, f, ctx, warns):
    """modern_navy 封面变体：左侧主色竖带 + 左对齐标题，底部浅色信息带。"""
    meta = ctx.get("meta", {})
    title = f.get("title") or meta.get("title") or "（标题待补）"
    if "title" not in f and not meta.get("title"):
        warns.append("cover 缺 title（页面与 front matter 均未提供）")
    # 左侧竖带
    deckkit.add_shape(slide, theme, MSO_SHAPE.RECTANGLE, 0.0, 0.0, 0.28, 7.5,
                      fill="primary", line=None, name="cover_band")
    # 主标题：左对齐，大字号
    deckkit.add_text(slide, theme, 0.9, 2.35, 11.6, 1.5, T(title),
                     size=deckkit.scale(theme, "cover_title", 40), bold=True,
                     color="primary", font_key="heading", align="l", anchor="m")
    # 标题下短横条
    deckkit.add_shape(slide, theme, MSO_SHAPE.RECTANGLE, 0.95, 3.95, 1.6, 0.07,
                      fill="accent", line=None, name="cover_underline")
    sub = f.get("subtitle") or meta.get("scenario_label") or ""
    if sub:
        deckkit.add_text(slide, theme, 0.9, 4.25, 11.6, 0.7, T(sub),
                         size=22, color="muted", align="l")
    who = []
    for key in ("presenter", "advisor"):
        v = f.get(key) or meta.get(key)
        if v:
            who.append(str(v))
    date = f.get("date") or meta.get("date")
    if date:
        who.append(str(date))
    if who:
        deckkit.add_shape(slide, theme, MSO_SHAPE.RECTANGLE, 0.0, 6.55, 13.3333, 0.95,
                          fill="bg_soft", line=None, name="cover_infoband")
        deckkit.add_text(slide, theme, 0.95, 6.72, 11.6, 0.6, "   ".join(who),
                         size=18, color="text", align="l")


def toc(slide, theme, f, ctx):
    warns = []
    items = f.get("items") or []
    if not items:
        warns.append("toc 缺 items")
        items = ["（目录待补）"]
    if not (4 <= len(items) <= 6):
        warns.append(f"toc 条目数 {len(items)} 不在 4-6（页面范式 B1）")
    n = len(items)
    y0, dy = 1.8, min(0.95, 4.8 / n)
    for i, it in enumerate(items):
        y = y0 + i * dy
        deckkit.add_shape(slide, theme, MSO_SHAPE.OVAL, BODY_L + 0.15, y + 0.08,
                          0.52, 0.52, fill="accent", line=None,
                          text=str(i + 1), size=18, bold=True, color="FFFFFF")
        deckkit.add_text(slide, theme, BODY_L + 0.95, y + 0.12, BODY_W - 1.2, 0.55,
                         T(str(it)), size=20, color="text", anchor="m")
    return warns


def section(slide, theme, f, ctx):
    warns = []
    title = f.get("title") or "（章节名待补）"
    deckkit.add_text(slide, theme, 1.0, 3.0, 11.33, 1.1, T(title),
                     size=deckkit.scale(theme, "section", 30), bold=True,
                     color="primary", font_key="heading", align="c", anchor="m")
    sub = f.get("subtitle")
    if sub:
        deckkit.add_text(slide, theme, 1.0, 4.15, 11.33, 0.6, T(sub),
                         size=18, color="muted", align="c")
    num = f.get("no") or ctx.get("section_no")
    if num:
        deckkit.add_text(slide, theme, 1.0, 2.35, 11.33, 0.5, f"{num}",
                         size=18, bold=True, color="accent", align="c")
    return warns


def thanks(slide, theme, f, ctx):
    text = f.get("title") or "谢谢，请各位老师批评指正"
    deckkit.add_text(slide, theme, 1.0, 3.1, 11.33, 1.0, T(text),
                     size=32, bold=True, color="primary", font_key="heading",
                     align="c", anchor="m")
    sub = f.get("subtitle")
    if sub:
        deckkit.add_text(slide, theme, 1.0, 4.3, 11.33, 0.6, T(sub),
                         size=18, color="muted", align="c")
    return []


def backup(slide, theme, f, ctx):
    warns = []
    # 「备份」徽章放标题带下方（y=1.35），避开 26pt 页标题（R05）；
    # 文字加粗以通过 R16 对比度豁免
    deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE, 12.0, 1.35,
                      0.72, 0.38, fill=None, line="warn", line_pt=1.2, radius=0.3,
                      text="备份", size=12, color="warn", bold=True)
    ref = f.get("body_ref")
    if ref:
        deckkit.add_text(slide, theme, BODY_L, 6.55, 8.0, 0.35,
                         f"对应正文第 {ref} 页问答", size=12, color="muted")
    else:
        warns.append("backup 缺 body_ref（对应正文页码）")
    items = f.get("items") or f.get("bullets") or []
    table = f.get("table")
    if isinstance(table, dict):   # {headers, rows} 形态归一化
        table = ([table.get("headers", [])] + [list(r) for r in table.get("rows", [])]
                 ) if table.get("rows") else None
    if table:
        add_body_table(slide, theme, table, f.get("col_widths"), y=1.85, h=4.4,
                       note=f.get("note"))
    elif items:
        deckkit.add_bullets(slide, theme, BODY_L, 1.85, BODY_W, 4.55,
                            [T(str(i)) for i in items], size=18, gap_pt=10)
    else:
        warns.append("backup 缺 items/table")
    return warns


# ---------------------------------------------------------------- 内容组
def overview(slide, theme, f, ctx):
    # headline 已由 render_page 画成 26pt 页标题，这里不再重复画 22pt 行
    warns = []
    bullets = f.get("bullets") or []
    if not bullets:
        warns.append("overview 缺 bullets（做/果/卡 三句话）")
    deckkit.add_bullets(slide, theme, BODY_L, 1.75, BODY_W, 4.6,
                        [T(str(b)) for b in bullets], size=18, gap_pt=14,
                        vbalance=True)
    return warns


def bullets(slide, theme, f, ctx):
    items = f.get("items") or f.get("bullets") or []
    warns = []
    if not items:
        warns.append("bullets 页无内容")
    n = len(items)
    if n > 6:
        warns.append(f"条目数 {n} > 6，违反单页元素 ≤6（R09），建议拆页")
    size = 18 if n <= 5 else 16
    gap = 12 if n <= 5 else 6
    norm = []
    for i in items:
        if isinstance(i, dict):   # {lead, rest} 字典形态（同 two_col）
            norm.append((str(i.get("lead", "")), T(str(i.get("rest", "")))))
        else:
            norm.append(T(str(i)))
    deco = theme.get("decoration") or {}
    if deco.get("bullet_style") == "card":
        _bullets_cards(slide, theme, norm, size)
        return warns
    deckkit.add_bullets(slide, theme, BODY_L, 1.7, BODY_W, 5.0,
                        norm, size=size, gap_pt=gap, vbalance=True)
    return warns


def _bullets_cards(slide, theme, items, size=18):
    """modern_navy 要点卡片：每条一张圆角浅底卡，lead 加粗主色 + rest 常规。"""
    n = len(items)
    y0, hgt, gapin = 1.75, min(0.92, 4.9 / max(n, 1) - 0.12), 0.14
    for i, it in enumerate(items):
        y = y0 + i * (hgt + gapin)
        deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE,
                          BODY_L, y, BODY_W, hgt, fill="bg_soft", line=None,
                          radius=0.18, name=f"card{i + 1}")
        if isinstance(it, tuple):
            lead, rest = it
            deckkit.add_text(slide, theme, BODY_L + 0.28, y + 0.10, 2.6, hgt - 0.2,
                             T(str(lead)), size=size, bold=True, color="primary",
                             align="l", anchor="m")
            deckkit.add_text(slide, theme, BODY_L + 3.0, y + 0.10, BODY_W - 3.28, hgt - 0.2,
                             T(str(rest)), size=size, color="text", align="l", anchor="m")
        else:
            deckkit.add_text(slide, theme, BODY_L + 0.28, y + 0.10, BODY_W - 0.56, hgt - 0.2,
                             T(str(it)), size=size, color="text", align="l", anchor="m")


def two_col(slide, theme, f, ctx):
    warns = []
    # 嵌套形态归一化：{left:{title,items}, right:{...}} → 顶层 left_title/left_items
    f = dict(f)
    for side in ("left", "right"):
        nest = f.get(side)
        if isinstance(nest, dict):
            f.setdefault(f"{side}_title", nest.get("title"))
            f.setdefault(f"{side}_items", nest.get("items") or nest.get("text"))
    mid = (BODY_L + BODY_R) / 2
    deckkit.add_connector(slide, theme, mid, 1.75, mid, 6.6, color="bg_soft", pt=2)
    for side, x, w in (("left", BODY_L, mid - BODY_L - 0.25),
                       ("right", mid + 0.25, BODY_R - mid - 0.25)):
        t = f.get(f"{side}_title")
        if t:
            deckkit.add_text(slide, theme, x, 1.7, w, 0.55, T(str(t)),
                             size=18, bold=True, color="accent")
        val = f.get(f"{side}_items") or f.get(f"{side}_text")
        if val is None:
            warns.append(f"two_col 缺 {side}_items/{side}_text")
            continue
        if isinstance(val, list) and val and isinstance(val[0], dict):
            # (lead, rest) 字典形态 {lead, rest}
            deckkit.add_bullets(slide, theme, x, 2.45, w, 4.1,
                                [(str(i.get("lead", "")), T(str(i.get("rest", ""))))
                                 for i in val], size=18, gap_pt=8)
        else:
            _bullets_or_text(slide, theme, x, 2.45, w, 4.1, val, size=18)
    return warns


def add_body_table(slide, theme, table, col_widths=None, y=1.6, h=4.8,
                   note=None, x=None, w=None, font_size=None):
    """table_page/setup/backup 共用表格渲染。table: [[...], ...]。"""
    data = [[T(str(c)) for c in row] for row in table]
    cols = len(data[0]) if data else 0
    if font_size is None:
        font_size = 18 if cols <= 5 else 14
    x = BODY_L if x is None else x
    w = (BODY_W if w is None else w)
    deckkit.add_table(slide, theme, x, y, w, h, data,
                      col_widths=col_widths, header=True, font_size=font_size)
    if note:
        deckkit.add_text(slide, theme, x, y + h + 0.12, w, 0.4, T(str(note)),
                         size=12, color="muted")


def table_page(slide, theme, f, ctx):
    warns = _warn_missing(f, ("table",))
    table = f.get("table") or [["（表待补）"]]
    if isinstance(table, dict):   # {headers, rows} 形态归一化
        table = ([table.get("headers", [])] + [list(r) for r in table.get("rows", [])]
                 ) if table.get("rows") else [["（表待补）"]]
    add_body_table(slide, theme, table, f.get("col_widths"), y=1.6,
                   h=f.get("h", 4.8), note=f.get("note"))
    if len(table) > 8:
        warns.append(f"表格 {len(table)} 行偏多，建议拆分或给 col_widths 收窄")
    return warns


def image_page(slide, theme, f, ctx):
    warns = []
    path = f.get("image") or f.get("path")
    if not path or not os.path.isfile(path):
        warns.append(f"image_page 图片不存在: {path}")
        deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE,
                          2.5, 2.2, 8.3, 3.6, fill="bg_soft", line=None,
                          text=f"图片待补：{path or '未指定'}", size=18, color="muted")
    else:
        x, y, w, h = fit_image_box(path, 1.6, 1.6, 10.1, 4.6)
        deckkit.add_image(slide, path, x, y, w, h, name="image")
    cap = f.get("caption")
    if cap:
        deckkit.add_text(slide, theme, 1.6, 6.45, 10.1, 0.4, T(str(cap)),
                         size=12, color="muted", align="c")
    else:
        warns.append("image_page 缺 caption")
    return warns


def result_media(slide, theme, f, ctx):
    """F21：视频（mp4+poster）或 GIF 嵌入。"""
    warns = []
    video = f.get("video")
    gif = f.get("gif")
    cap = f.get("caption")
    x, y, max_w, max_h = 1.6, 1.6, 10.1, 4.6
    if video:
        import media
        poster = f.get("poster")
        if not os.path.isfile(video):
            warns.append(f"视频不存在: {video}")
        else:
            if poster and os.path.isfile(poster):
                px, py, pw, ph = fit_image_box(poster, x, y, max_w, max_h)
            else:
                px, py, pw, ph = x + 1.0, y + 0.3, max_w - 2.0, max_h - 0.6
            media.add_movie(slide, video, px, py, pw, ph, poster=poster, name="movie")
            if not poster:
                warns.append("建议给 video 配 poster 封面帧（COM 渲染目检可见）")
    elif gif:
        if not os.path.isfile(gif):
            warns.append(f"GIF 不存在: {gif}")
        else:
            gx, gy, gw, gh = fit_image_box(gif, x, y, max_w, max_h)
            deckkit.add_image(slide, gif, gx, gy, gw, gh, name="gif")
    else:
        warns.append("result_media 缺 video/gif")
    if cap:
        deckkit.add_text(slide, theme, 1.6, 6.45, 10.1, 0.4, T(str(cap)),
                         size=12, color="muted", align="c")
    return warns


# ---------------------------------------------------------------- 强调组
def statement(slide, theme, f, ctx):
    warns = _warn_missing(f, ("assertion",))
    a = str(f.get("assertion", ""))
    if len(a) > 20:
        warns.append(f"statement 断言 {len(a)} 字 > 20（页面范式）")
    deckkit.add_text(slide, theme, 1.2, 2.9, 10.93, 1.3, T(a),
                     size=32, bold=True, color="primary", font_key="heading",
                     align="c", anchor="m")
    sup = f.get("support")
    if sup:
        deckkit.add_text(slide, theme, 2.2, 4.4, 8.93, 0.8, T(str(sup)),
                         size=18, color="muted", align="c")
    return warns


def quote(slide, theme, f, ctx):
    warns = _warn_missing(f, ("text",))
    deckkit.add_text(slide, theme, 1.6, 2.6, 10.13, 2.2, T(str(f.get("text", ""))),
                     size=22, color="text", align="c", anchor="m", line_spacing=1.3)
    who = "—— " + "，".join(str(x) for x in
                            (f.get("author"), f.get("source")) if x)
    if len(who) > 4:
        deckkit.add_text(slide, theme, 4.0, 5.2, 7.7, 0.5, T(who),
                         size=14, color="muted", align="r")
    return warns


# ---------------------------------------------------------------- 注册表（核心 13）
REGISTRY = {
    "cover": (cover, False),
    "toc": (toc, True),
    "section": (section, False),
    "thanks": (thanks, False),
    "backup": (backup, True),
    "overview": (overview, True),
    "bullets": (bullets, True),
    "two_col": (two_col, True),
    "table_page": (table_page, True),
    "image_page": (image_page, True),
    "result_media": (result_media, True),
    "html_page": (None, True),   # F14：特殊视觉页，render_page 特判走 html_page.html_page
    "statement": (statement, False),
    "quote": (quote, False),
}


def render_page(prs, theme, page, ctx):
    """渲染单页。返回 {'page_no','type','warnings','title'}。"""
    ptype = page["type"]
    f = page.get("fields", {})
    slide = deckkit.add_blank_slide(prs, theme)
    warns = []

    fn, needs_title = REGISTRY.get(ptype, (None, True))
    if fn is None:
        from layouts_academic import REGISTRY as REG_EXT
        fn, needs_title = REG_EXT.get(ptype, (None, True))
    if fn is None and ptype == "html_page":
        # F14 特殊视觉页：Edge headless 截图管线
        from html_page import html_page as _html_page
        fn = _html_page
    if fn is None:
        warns.append(f"页型 {ptype} 无渲染器，按 bullets 降级")
        fn, needs_title = bullets, True

    title_text = None
    if needs_title:
        title_text = f.get("title") or f.get("assertion") or f.get("headline")
        if title_text:
            deckkit.add_title(slide, theme, T(str(title_text)))
        else:
            warns.append("缺标题字段（title/assertion/headline）")

    warns.extend(fn(slide, theme, f, ctx) or [])

    no = ctx.get("page_no")
    if ptype != "cover":
        deckkit.add_pagenum(slide, theme, no)
    if page.get("notes"):
        deckkit.add_notes(slide, page["notes"])
    return {"page_no": no, "type": ptype, "warnings": warns,
            "title": str(title_text) if title_text else None}
