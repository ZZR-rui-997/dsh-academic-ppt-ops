# -*- coding: utf-8 -*-
"""layouts_academic — 学术组 12 页型 + 分析组 5 页型（F2/F24）。

学术组：background/literature/framework/method/setup/result_chart/result_image/
discussion/conclusion/limitation/blockers/plan。
分析组（F24，SmartArt 七类的原生图形视觉等价；SmartArt 对象本体明确不做）：
cycle/hierarchy/relationship/matrix/pyramid。

规范要点（design_dev_plan §5/§6）：
- result_chart 左栏 1/3 读图要点（takeaways 18pt+来源行 12pt），右 2/3 图；
  标题写结论句（assertion），一页一图（R08）
- framework 横向流程：圆角矩形 bg_soft 填充 primary 边框 1.5pt、步骤名 18pt、
  说明 14pt、右向箭头、当前步骤 accent 高亮
- conclusion 3-5 条「结论N」粗体前缀（R13）；limitation 左右两栏竖分隔线
- 分析组节点色 primary/accent/bg_soft、节点文字 ≥18pt、节点上限 8
"""
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR

import deckkit
import formulas
import layouts
from layouts import T, fit_image_box, add_body_table, _warn_missing

BODY_L, BODY_R, BODY_W = layouts.BODY_L, layouts.BODY_R, layouts.BODY_W


# ================================================================ 学术组 12
def background(slide, theme, f, ctx):
    """研究背景：assertion 标题句 + 要点/图。答辩 2-3 页，前三页定成败。"""
    warns = []
    points = f.get("points") or f.get("bullets") or []
    if not points:
        warns.append("background 缺 points")
    img = f.get("image")
    if img and f.get("image") and __import__("os").path.isfile(img):
        x, y, w, h = fit_image_box(img, 7.0, 1.7, 5.6, 3.8)
        deckkit.add_image(slide, img, x, y, w, h, name="bg_image")
        deckkit.add_bullets(slide, theme, BODY_L, 1.8, 6.0, 3.8,
                            [T(str(p)) for p in points], size=18, gap_pt=12)
    else:
        deckkit.add_bullets(slide, theme, BODY_L, 1.8, BODY_W, 3.8,
                            [T(str(p)) for p in points], size=18, gap_pt=12,
                            vbalance=True)
    gap = f.get("gap")   # 研究缺口（文献综述的落点）
    if gap:
        deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE,
                          BODY_L, 5.9, BODY_W, 0.85, fill="bg_soft", line="primary",
                          line_pt=1.2, radius=0.18,
                          text=T(f"研究缺口：{gap}"), size=18, color="text",
                          align="l", name="gap_box")
    return warns


def _formula_latex(s):
    """formula 字段：带 $ 的走 translate_inline，裸 LaTeX 走全文翻译。"""
    s = str(s)
    if "$" in s:
        return formulas.translate_inline(s)
    return formulas._translate_latex_body(s)


def question(slide, theme, f, ctx):
    """研究问题页（答辩）：主断言大字居中 + 子问题清单。"""
    warns = []
    assertion = f.get("assertion") or f.get("title") or "（研究问题待补）"
    deckkit.add_text(slide, theme, 1.2, 2.3, 10.93, 1.5, T(str(assertion)),
                     size=32, bold=True, color="primary", font_key="heading",
                     align="c", anchor="m")
    subs = f.get("sub_questions") or f.get("questions") or []
    if subs:
        rendered = []
        for i, q in enumerate(subs, 1):
            txt = T(str(q))
            # 已经带 QN 前缀的不重复加（防 "Q1：Q1 ..." 双前缀）
            if not txt.lstrip().upper().startswith(f"Q{i}"):
                txt = f"Q{i}：{txt}"
            rendered.append(txt)
        deckkit.add_bullets(slide, theme, 2.0, 4.3, 9.33, 2.2, rendered,
                            size=18, gap_pt=10)
    else:
        warns.append("question 缺 sub_questions（子问题清单）")
    return warns


def literature(slide, theme, f, ctx):
    """文献综述：卡片式一页多篇 或 三/四栏对比（已有方法→缺陷→切入点）。"""
    warns = []
    cols = f.get("compare")
    cards = f.get("cards")
    if cols:
        # compare: {headers: [...], rows: [[...], ...]} 或 [[r1,r2,r3],...]
        try:
            if isinstance(cols, dict):
                headers = [T(str(h)) for h in cols.get("headers", [])]
                body = [[T(str(c)) for c in r] for r in cols.get("rows", [])]
            else:
                body = [[T(str(c)) for c in r] for r in cols]
                headers = ["已有方法", "缺陷", "本文切入点"][:len(body[0])] if body else []
            ncol = len(headers)
            # 按列数比例分宽（总宽 12.13）
            if ncol == 4:
                col_widths = [2.6, 2.8, 3.2, 3.53]
            elif ncol == 3:
                col_widths = [4.0, 4.3, 3.83]
            else:
                equal = BODY_W / max(1, ncol)
                col_widths = [equal] * ncol
            add_body_table(slide, theme, [headers] + body,
                           col_widths=col_widths, y=1.7, h=4.3,
                           note=f.get("note"))
        except Exception as e:
            warns.append(f"compare 表格渲染失败: {e}")
    elif cards:
        n = len(cards)
        if n > 4:
            warns.append(f"文献卡片 {n} 张 > 4，违反元素 ≤6（R09）")
        cw = (BODY_W - 0.3 * (n - 1)) / max(1, n)
        for i, card in enumerate(cards):
            x = BODY_L + i * (cw + 0.3)
            deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE,
                              x, 1.8, cw, 4.4, fill="bg_soft", line=None,
                              radius=0.08, align="l", anchor="t")
            deckkit.add_text(slide, theme, x + 0.15, 2.0, cw - 0.3, 3.9,
                             T(str(card)), size=18, align="l", line_spacing=1.2)
    else:
        warns.append("literature 缺 compare/cards")
    return warns


def framework(slide, theme, f, ctx):
    """逻辑框架页：横向流程图，分步呈现；当前步骤 accent 高亮。"""
    warns = []
    steps = f.get("steps") or []
    if not steps:
        warns.append("framework 缺 steps")
        return warns
    if len(steps) > 6:
        warns.append(f"framework 步骤 {len(steps)} > 6，建议合并")
    current = f.get("current")     # 1-based，分步呈现时高亮当前
    n = len(steps)
    gap_w, arrow_w = 0.25, 0.42
    box_w = (BODY_W - (n - 1) * (arrow_w + 2 * gap_w)) / n
    y, h = 2.5, 2.1
    for i, st in enumerate(steps):
        x = BODY_L + i * (box_w + arrow_w + 2 * gap_w)
        name = st.get("name") if isinstance(st, dict) else str(st)
        desc = st.get("desc", "") if isinstance(st, dict) else ""
        is_cur = current is not None and (i + 1) == int(current)
        fill = "accent" if is_cur else "bg_soft"
        line_c = None if is_cur else "primary"
        name_c = "FFFFFF" if is_cur else "text"
        deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE,
                          x, y, box_w, h, fill=fill, line=line_c, line_pt=1.5,
                          radius=0.12, align="c", anchor="m")
        deckkit.add_text(slide, theme, x + 0.08, y + 0.12, box_w - 0.16, 1.15,
                         T(str(name)), size=18, bold=True, color=name_c, align="c")
        if desc:
            deckkit.add_text(slide, theme, x + 0.08, y + 1.32, box_w - 0.16, 0.72,
                             T(str(desc)), size=14, color=name_c, align="c")
        if i < n - 1:
            ax = x + box_w + gap_w
            deckkit.add_arrow(slide, theme, ax, y + h / 2 - 0.17, arrow_w, 0.34,
                              color="muted")
    note = f.get("note")
    if note:
        deckkit.add_text(slide, theme, BODY_L, 5.1, BODY_W, 1.4, T(str(note)),
                         size=18, color="text")
    return warns


def method(slide, theme, f, ctx):
    """方法页：一页只放关键一个公式；流程要点 + 可选公式 + 可选图。"""
    warns = []
    points = f.get("points") or []
    formula = f.get("formula")
    img = f.get("image")
    if img and __import__("os").path.isfile(img):
        x, y, w, h = fit_image_box(img, 7.3, 1.7, 5.3, 4.4)
        deckkit.add_image(slide, img, x, y, w, h, name="method_image")
        tx, tw = BODY_L, 6.3
    else:
        tx, tw = BODY_L, BODY_W
    deckkit.add_bullets(slide, theme, tx, 1.8, tw, 3.2,
                        [T(str(p)) for p in points], size=18, gap_pt=10,
                        vbalance=True)
    if formula:
        deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE,
                          tx, 5.1, tw, 1.5, fill="bg_soft", line=None, radius=0.12,
                          text=T(_formula_latex(formula)), size=20, color="primary",
                          font_key="heading", name="formula_box")
        cap = f.get("formula_note")
        if cap:
            deckkit.add_text(slide, theme, tx, 6.7, tw, 0.35, T(str(cap)),
                             size=12, color="muted")
    return warns


def setup(slide, theme, f, ctx):
    """实验设置：左文字右参数表。"""
    warns = []
    points = f.get("points") or []
    table = f.get("table")
    if isinstance(table, dict):   # {headers, rows} 形态归一化为 [[...]]
        table = ([table.get("headers", [])] + [list(r) for r in table.get("rows", [])]
                 ) if table.get("rows") else None
    if table:
        add_body_table(slide, theme, table, f.get("col_widths"), x=6.6, w=6.1,
                       y=1.7, h=4.5, note=f.get("note"), font_size=14)
        tx, tw = BODY_L, 5.6
    else:
        warns.append("setup 缺 table（参数表）")
        tx, tw = BODY_L, BODY_W
    deckkit.add_bullets(slide, theme, tx, 1.8, tw, 4.4,
                        [T(str(p)) for p in points], size=18, gap_pt=10,
                        vbalance=True)
    return warns


def result_chart(slide, theme, f, ctx):
    """结果图表页 = 全 deck 重心。左 1/3 读图要点，右 2/3 图；一页一图（R08）。"""
    import charts_native
    warns = []
    spec = f.get("chart")
    if not spec:
        warns.append("result_chart 缺 chart")
        return warns
    takeaways = f.get("takeaways") or []
    if not takeaways:
        warns.append("result_chart 缺 takeaways（读图要点）")
    deckkit.add_bullets(slide, theme, BODY_L, 1.9, 3.8, 4.2,
                        [T(str(t)) for t in takeaways], size=18, gap_pt=12,
                        vbalance=True)
    src = f.get("source")
    if src:
        deckkit.add_text(slide, theme, BODY_L, 6.35, 3.8, 0.5,
                         T(f"数据来源：{src}"), size=12, color="muted")
    else:
        warns.append("result_chart 缺 source（数据来源行）")
    try:
        charts_native.add_chart(slide, theme, spec, 4.9, 1.55, 7.83, 5.15, name="chart")
    except Exception as e:
        warns.append(f"原生图表渲染失败: {e} → 建议改用 charts_pillow")
    return warns


def result_image(slide, theme, f, ctx):
    """结果图片页（CFD 云图/实验照片）：左 1/3 要点右 2/3 图，同 result_chart。"""
    warns = []
    img = f.get("image") or f.get("path")
    takeaways = f.get("takeaways") or []
    if not takeaways:
        warns.append("result_image 缺 takeaways")
    deckkit.add_bullets(slide, theme, BODY_L, 1.9, 3.8, 4.2,
                        [T(str(t)) for t in takeaways], size=18, gap_pt=12,
                        vbalance=True)
    src = f.get("source")
    if src:
        deckkit.add_text(slide, theme, BODY_L, 6.35, 3.8, 0.5,
                         T(f"数据来源：{src}"), size=12, color="muted")
    if img and __import__("os").path.isfile(img):
        x, y, w, h = fit_image_box(img, 4.9, 1.55, 7.83, 5.15)
        deckkit.add_image(slide, img, x, y, w, h, name="result_image")
    else:
        warns.append(f"result_image 图片不存在: {img}")
        deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE,
                          5.5, 2.4, 6.7, 3.4, fill="bg_soft", line=None,
                          text=f"图待补：{img or '未指定'}", size=18, color="muted")
    return warns


def discussion(slide, theme, f, ctx):
    """讨论：三栏（理论解释 / 与已有结论对话 / 推广条件）。"""
    warns = []
    cols = [("理论解释", f.get("why") or f.get("explain") or f.get("theory")),
            ("与已有结论对话", f.get("dialogue") or f.get("compare_with")
             or f.get("contrast")),
            ("推广条件", f.get("scope") or f.get("conditions"))]
    n = sum(1 for _, v in cols if v)
    if n < 2:
        warns.append("discussion 建议至少给两栏（why/dialogue/scope）")
    col_w = (BODY_W - 0.6) / 3
    for i, (head, val) in enumerate(cols):
        x = BODY_L + i * (col_w + 0.3)
        deckkit.add_text(slide, theme, x, 1.7, col_w, 0.5, head,
                         size=18, bold=True, color="accent")
        if isinstance(val, list):
            deckkit.add_bullets(slide, theme, x, 2.4, col_w, 4.0,
                                [T(str(v)) for v in val], size=18, gap_pt=8)
        elif val:
            deckkit.add_text(slide, theme, x, 2.4, col_w, 4.0, T(str(val)),
                             size=18)
    return warns


def conclusion(slide, theme, f, ctx):
    """结论：3-5 条编号对应研究问题（R13）。"""
    warns = []
    items = f.get("items") or []
    if not (3 <= len(items) <= 5):
        warns.append(f"结论条数 {len(items)} 不在 3-5（R13）")
    rendered = []
    for i, it in enumerate(items, 1):
        rendered.append((f"结论{i}：", T(str(it))))
    deckkit.add_bullets(slide, theme, BODY_L, 1.9, BODY_W, 4.6, rendered,
                        size=18, gap_pt=16, vbalance=True)
    return warns


def limitation(slide, theme, f, ctx):
    """局限与展望：左不足右未来，主动交出弱点。"""
    warns = []
    mid = (BODY_L + BODY_R) / 2
    deckkit.add_connector(slide, theme, mid, 1.8, mid, 6.5, color="bg_soft", pt=2)
    deckkit.add_text(slide, theme, BODY_L, 1.7, mid - BODY_L - 0.3, 0.5, "不足",
                     size=18, bold=True, color="accent")
    deckkit.add_text(slide, theme, mid + 0.3, 1.7, mid - BODY_L - 0.3, 0.5, "展望",
                     size=18, bold=True, color="accent")
    lim = f.get("limitations") or f.get("limits") or f.get("left") or []
    fut = f.get("future") or f.get("right") or []
    if not lim:
        warns.append("limitation 缺 limitations")
    if not fut:
        warns.append("limitation 缺 future")
    deckkit.add_bullets(slide, theme, BODY_L, 2.4, mid - BODY_L - 0.3, 3.9,
                        [T(str(x)) for x in lim], size=18, gap_pt=10)
    deckkit.add_bullets(slide, theme, mid + 0.3, 2.4, mid - BODY_L - 0.3, 3.9,
                        [T(str(x)) for x in fut], size=18, gap_pt=10)
    return warns


def blockers(slide, theme, f, ctx):
    """组会卡点页：卡点 + 备选方案 + 需老师判断。"""
    warns = []
    # 布局：head 在内容框上方，卡距 1.35in；内容框 h0.75 与下一张 head（y-0.5）留 0.1in 间隙
    cards = [("卡点", f.get("issue") or f.get("blockers"),
              "accent", 3.25), ("备选方案", f.get("options"), "primary", 4.6),
             ("需老师判断", f.get("questions") or f.get("ask"), "warn", 5.95)]
    for head, val, color, y in cards:
        deckkit.add_text(slide, theme, BODY_L, y - 0.5, BODY_W, 0.45, head,
                         size=18, bold=True, color=color)
        if isinstance(val, list):
            deckkit.add_bullets(slide, theme, BODY_L, y, BODY_W, 0.75,
                                [T(str(v)) for v in val], size=18, gap_pt=4)
        elif val:
            deckkit.add_text(slide, theme, BODY_L, y, BODY_W, 0.75, T(str(val)),
                             size=18)
        else:
            warns.append(f"blockers 缺 {head} 对应字段")
    return warns


def plan(slide, theme, f, ctx):
    """组会末页 = 下一步计划（不是致谢）。标题由 render_page 统一画（26pt）。"""
    warns = []
    items = f.get("items") or []
    if not items:
        warns.append("plan 缺 items")
    deckkit.add_bullets(slide, theme, BODY_L, 1.8, BODY_W, 2.8,
                        [T(str(i)) for i in items], size=18, gap_pt=10)
    qa = f.get("questions_for_advisor") or f.get("ask") or f.get("questions")
    if qa:
        deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE,
                          BODY_L, 4.9, BODY_W, 1.7, fill="bg_soft", line="accent",
                          line_pt=1.2, radius=0.1, align="l", anchor="m",
                          name="ask_box")
        if isinstance(qa, list):
            deckkit.add_bullets(slide, theme, BODY_L + 0.2, 5.05, BODY_W - 0.4, 1.4,
                                [T(str(q)) for q in qa], size=18, gap_pt=4)
        else:
            deckkit.add_text(slide, theme, BODY_L + 0.2, 5.05, BODY_W - 0.4, 1.4,
                             T(str(qa)), size=18)
    else:
        warns.append("plan 建议附 questions_for_advisor（需导师拍板的问题）")
    return warns


# ================================================================ 分析组 5（F24）
def _nodes_of(f, key="nodes"):
    nodes = f.get(key) or []
    out = []
    for nd in nodes:
        if isinstance(nd, dict):
            out.append((str(nd.get("label", "")), str(nd.get("desc", ""))))
        else:
            out.append((str(nd), ""))
    return out


def cycle(slide, theme, f, ctx):
    """循环（SmartArt 循环类）：N 节点环形分布 + 弧形箭头（用弯箭头近似）。"""
    warns = []
    nodes = _nodes_of(f)
    if len(nodes) < 3:
        warns.append("cycle 至少 3 节点")
    if len(nodes) > 8:
        warns.append(f"cycle 节点 {len(nodes)} > 8（F24 上限）")
    cx, cy = 6.67, 4.15
    rx, ry = 3.4, 2.0
    import math
    n = max(1, len(nodes))
    bw, bh = 2.1, 1.0
    positions = []
    for i in range(n):
        ang = math.pi / 2 - 2 * math.pi * i / n
        x = cx + rx * math.cos(ang) - bw / 2
        y = cy - ry * math.sin(ang) - bh / 2
        positions.append((x, y))
    # 弧形箭头（BLOCK_ARC 难精确对位，用 CIRCULAR_ARROW 中心提示 + 顺时针序号）
    deckkit.add_shape(slide, theme, MSO_SHAPE.CIRCULAR_ARROW, cx - 0.55, cy - 0.55,
                      1.1, 1.1, fill=None, line="muted", line_pt=1.5, name="cycle_dir")
    for i, (label, desc) in enumerate(nodes):
        x, y = positions[i]
        deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, bw, bh,
                          fill="bg_soft", line="primary", line_pt=1.5, radius=0.14,
                          name=f"cycle_node_{i+1}")
        txt = f"{i+1}. {label}" if n > 2 else label
        deckkit.add_text(slide, theme, x + 0.06, y + (0.1 if desc else 0.18),
                         bw - 0.12, 0.5 if desc else bh - 0.2, T(txt),
                         size=18, bold=True, align="c")
        if desc:
            deckkit.add_text(slide, theme, x + 0.06, y + 0.58, bw - 0.12, 0.36,
                             T(desc), size=13, color="muted", align="c")
    return warns


def hierarchy(slide, theme, f, ctx):
    """层次结构（SmartArt 层次类/组织架构/分类树）：root→children 两级为主。"""
    warns = []
    root = f.get("root") or "（根节点待补）"
    children = _nodes_of(f, key="children")
    if not children:
        warns.append("hierarchy 缺 children")
    if len(children) > 6:
        warns.append(f"hierarchy 子节点 {len(children)} > 6，建议分组")
    root_w = 3.2
    deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE,
                      (BODY_L + BODY_R) / 2 - root_w / 2, 1.8, root_w, 0.85,
                      fill="primary", line=None, radius=0.15, name="hier_root")
    deckkit.add_text(slide, theme, (BODY_L + BODY_R) / 2 - root_w / 2 + 0.08, 2.0,
                     root_w - 0.16, 0.5, T(str(root)), size=18, bold=True,
                     color="FFFFFF", align="c")
    n = len(children)
    if n:
        slot = BODY_W / n
        bw = min(2.2, slot - 0.25)
        y, bh = 4.3, 1.5
        for i, (label, desc) in enumerate(children):
            cx = BODY_L + slot * i + slot / 2
            x = cx - bw / 2
            deckkit.add_connector(slide, theme,
                                  (BODY_L + BODY_R) / 2, 2.65, cx, y, color="muted",
                                  pt=1.25)
            deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE,
                              x, y, bw, bh, fill="bg_soft", line="primary",
                              line_pt=1.5, radius=0.12, name=f"hier_{i+1}")
            deckkit.add_text(slide, theme, x + 0.06, y + (0.12 if desc else 0.4),
                             bw - 0.12, 0.55, T(label), size=18, bold=True, align="c")
            if desc:
                deckkit.add_text(slide, theme, x + 0.06, y + 0.72, bw - 0.12, 0.6,
                                 T(desc), size=13, color="muted", align="c")
    return warns


def relationship(slide, theme, f, ctx):
    """关系图（SmartArt 关系类）：节点 + 连接线标签（如 A→B 促进）。"""
    warns = []
    nodes = f.get("nodes") or []
    links = f.get("links") or []
    if len(nodes) < 2:
        warns.append("relationship 至少 2 节点")
    # 节点手工坐标：fields.nodes=[{label,x,y}]（x,y 单位 inch，省缺自动布点）
    default_pos = [(2.2, 2.2), (9.9, 2.2), (2.2, 5.3), (9.9, 5.3), (6.0, 3.9)]
    pos = []
    for i, nd in enumerate(nodes):
        if isinstance(nd, dict):
            label = str(nd.get("label", ""))
            x = float(nd.get("x", default_pos[i % 5][0]))
            y = float(nd.get("y", default_pos[i % 5][1]))
        else:
            label, x, y = str(nd), *default_pos[i % 5]
        pos.append((label, x, y))
    if len(pos) > 8:
        warns.append(f"relationship 节点 {len(pos)} > 8")
    # 先画线再画节点（线在节点下层）
    for lk in links:
        a, rel, b = (list(lk) + ["", ""])[:3] if isinstance(lk, list) else \
            (lk.get("from"), lk.get("label", ""), lk.get("to"))
        ia, ib = int(a) - 1, int(b) - 1     # 节点 1-based 序号
        if not (0 <= ia < len(pos) and 0 <= ib < len(pos)):
            warns.append(f"link 引用越界: {lk}")
            continue
        _, ax_, ay = pos[ia]
        _, bx_, by = pos[ib]
        deckkit.add_connector(slide, theme, ax_ + 1.1, ay + 0.45, bx_ + 1.1, by + 0.45,
                              color="muted", pt=1.5)
        if rel:
            deckkit.add_text(slide, theme, (ax_ + bx_) / 2 + 0.1,
                             (ay + by) / 2 + 0.15, 1.6, 0.4, T(str(rel)),
                             size=13, color="accent", align="c")
    for i, (label, x, y) in enumerate(pos):
        deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, 2.2, 0.9,
                          fill="bg_soft", line="primary", line_pt=1.5, radius=0.14,
                          name=f"rel_{i+1}")
        deckkit.add_text(slide, theme, x + 0.06, y + 0.2, 2.08, 0.5, T(label),
                         size=18, bold=True, align="c")
    return warns


def matrix(slide, theme, f, ctx):
    """矩阵（SmartArt 矩阵类）：2x2 四象限。axis_x/axis_y 可选轴标签。"""
    warns = []
    quads = f.get("quadrants") or []
    if len(quads) != 4:
        warns.append(f"matrix 需 4 个 quadrant（收到 {len(quads)}）")
    x0, y0, w, h, gap = BODY_L, 1.8, 5.9, 2.25, 0.25
    positions = [(x0, y0), (x0 + w + gap, y0), (x0, y0 + h + gap),
                 (x0 + w + gap, y0 + h + gap)]
    labels = ["左上", "右上", "左下", "右下"]
    for i in range(4):
        val = str(quads[i]) if i < len(quads) else "（待补）"
        x, y = positions[i]
        deckkit.add_shape(slide, theme, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h,
                          fill="bg_soft" if i % 3 else "primary", line=None,
                          radius=0.08, name=f"quad_{i+1}")
        name_c = "FFFFFF" if i % 3 == 0 else "text"
        deckkit.add_text(slide, theme, x + 0.2, y + 0.15, w - 0.4, h - 0.3,
                         T(val), size=18, color=name_c, align="l", anchor="m")
    ax = f.get("axis_x") or ["", ""]
    ay = f.get("axis_y") or ["", ""]
    if any(ax) or any(ay):
        deckkit.add_text(slide, theme, x0, y0 + 2 * h + gap + 0.12, w, 0.35,
                         T(str(ax[0] or "")), size=13, color="muted")
        deckkit.add_text(slide, theme, x0 + w + gap, y0 + 2 * h + gap + 0.12, w, 0.35,
                         T(str(ax[1] or "")), size=13, color="muted", align="r")
        deckkit.add_text(slide, theme, x0 - 0.4, y0, 0.3, h, T(str(ay[0] or "")),
                         size=13, color="muted", anchor="m")
        deckkit.add_text(slide, theme, x0 - 0.4, y0 + h + gap, 0.3, h,
                         T(str(ay[1] or "")), size=13, color="muted", anchor="m")
    return warns


def pyramid(slide, theme, f, ctx):
    """棱锥图（SmartArt 棱锥类）：3-5 层，上层窄下层宽。"""
    warns = []
    layers = f.get("layers") or []
    if not (3 <= len(layers) <= 5):
        warns.append(f"pyramid 层数 {len(layers)} 建议 3-5")
    n = max(1, len(layers))
    total_h = 4.6
    lh = total_h / n
    y0 = 1.8
    base_w = 8.6
    cx = 6.67
    for i, val in enumerate(layers):        # i=0 顶层
        w_top = base_w * (i + 1) / n
        w_bot = base_w * (i + 2) / n
        y = y0 + i * lh
        trapezoid = MSO_SHAPE.TRAPEZOID
        shp = slide.shapes.add_shape(trapezoid, Inches(cx - w_bot / 2), Inches(y),
                                     Inches(w_bot), Inches(lh))
        try:
            shp.rotation = 180 if False else shp.rotation
        except Exception:
            pass
        # TRAPEZOID 默认上窄下宽、窄边在上——逐层叠加即可
        try:
            shp.shadow.inherit = False
        except Exception:
            pass
        shp.fill.solid()
        shp.fill.fore_color.rgb = deckkit.rgb(theme, "accent" if i == 0 else "bg_soft")
        shp.line.color.rgb = deckkit.rgb(theme, "primary")
        shp.line.width = Pt(1.5)
        label = str(val)
        deckkit.add_text(slide, theme, cx - w_top / 2 + 0.1, y + lh / 2 - 0.28,
                         max(w_top - 0.2, 1.6), 0.56, T(label), size=18, bold=True,
                         color="FFFFFF" if i == 0 else "text", align="c", anchor="m")
    side = f.get("side_notes")
    if side:
        deckkit.add_bullets(slide, theme, 10.8, 2.0, 1.93, 4.0,
                            [T(str(s)) for s in side], size=18, gap_pt=8)
    return warns


# ================================================================ 注册表（17）
REGISTRY = {
    # 学术组 13
    "background": (background, True),
    "question": (question, False),
    "literature": (literature, True),
    "framework": (framework, True),
    "method": (method, True),
    "setup": (setup, True),
    "result_chart": (result_chart, True),
    "result_image": (result_image, True),
    "discussion": (discussion, True),
    "conclusion": (conclusion, True),
    "limitation": (limitation, True),
    "blockers": (blockers, True),
    "plan": (plan, True),
    # 分析组 5（F24）
    "cycle": (cycle, True),
    "hierarchy": (hierarchy, True),
    "relationship": (relationship, True),
    "matrix": (matrix, True),
    "pyramid": (pyramid, True),
}
