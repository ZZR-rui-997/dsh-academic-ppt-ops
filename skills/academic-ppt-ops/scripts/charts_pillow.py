# -*- coding: utf-8 -*-
"""charts_pillow — Pillow 手绘图表（F4 降级路径）。

适用：matplotlib 级效果需求且原生图表不满足时（误差棒、双 y 轴、散点拟合等
python-pptx 原生图表做不到的形态），以 2x 分辨率 PNG 贴回页面。
规范（design_dev_plan §5 F4）：2200x1400 px @2x、线宽 6px、marker 10px、
轴标签 44px（≈22pt@2x）、中文字体 msyh.ttc 必配（找不到 fallback simhei，
再失败则抛错不静默）。
"""
import math
import os

from PIL import Image, ImageDraw, ImageFont

W, H = 2200, 1400          # @2x 画布
PAD_L, PAD_R, PAD_T, PAD_B = 200, 80, 120, 180
LINE_PX, MARKER_PX, AXIS_PX = 6, 10, 44
TICK_PX, LEGEND_PX = 36, 40

_FONT_CACHE = {}


def _font(px):
    if px in _FONT_CACHE:
        return _FONT_CACHE[px]
    for cand in (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simhei.ttf"):
        if os.path.isfile(cand):
            try:
                f = ImageFont.truetype(cand, px)
                _FONT_CACHE[px] = f
                return f
            except OSError:
                continue
    raise RuntimeError(
        "charts_pillow: 找不到中文字体（msyh.ttc/simhei.ttf 均缺失）——"
        "按 F4 规范不静默降级，请检查系统字体目录")


def _hex(theme, key_or_hex):
    c = str(theme["colors"].get(key_or_hex, key_or_hex))
    c = c.lstrip("#")
    return tuple(int(c[i:i + 2], 16) for i in (0, 2, 4))


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _nice_ticks(lo, hi, n=5):
    """1/2/5 步长刻度。"""
    if hi == lo:
        hi = lo + 1.0
    span = hi - lo
    step0 = span / max(1, n)
    mag = 10 ** math.floor(math.log10(step0))
    for m in (1, 2, 2.5, 5, 10):
        step = mag * m
        if step >= step0:
            break
    start = math.floor(lo / step) * step
    ticks = []
    t = start
    while t <= hi + 1e-9:
        ticks.append(t)
        t += step
    return ticks


def _fmt(v):
    if v == int(v):
        return str(int(v))
    return f"{v:g}"


class _Axes:
    def __init__(self, theme, x_label, y_label, y_max, x_max):
        self.img = Image.new("RGB", (W, H), _hex(theme, "bg"))
        self.d = ImageDraw.Draw(self.img)
        self.theme = theme
        self.x0, self.y0 = PAD_L, H - PAD_B          # 原点（左下）
        self.x1, self.y1 = W - PAD_R, PAD_T          # 右上
        self.x_label, self.y_label = x_label, y_label
        self.legends = []

    def _sx(self, x):
        return self.x0 + (x - self._xmin) / max(1e-9, self._xmax - self._xmin) * (self.x1 - self.x0)

    def _sy(self, y):
        return self.y1 + (y - self._ymin) / max(1e-9, self._ymax - self._ymin) * (self.y0 - self.y1)

    def set_limits(self, xmin, xmax, ymin, ymax):
        self._xmin, self._xmax, self._ymin, self._ymax = xmin, xmax, ymin, ymax

    def frame(self):
        c = _hex(self.theme, "text")
        d = self.d
        d.line([(self.x0, self.y0), (self.x1, self.y0)], fill=c, width=4)
        d.line([(self.x0, self.y0), (self.x0, self.y1)], fill=c, width=4)
        f_axis = _font(AXIS_PX)
        f_tick = _font(TICK_PX)
        if self.y_label:
            d.text((PAD_L - 60, (self.y0 + self.y1) / 2), self.y_label,
                   font=f_axis, fill=c, anchor="rm")
        if self.x_label:
            d.text(((self.x0 + self.x1) / 2, self.y0 + 90), self.x_label,
                   font=f_axis, fill=c, anchor="mm")
        for t in _nice_ticks(self._ymin, self._ymax):
            py = self._sy(t)
            if self.y0 >= py >= self.y1:
                d.line([(self.x0 - 12, py), (self.x0, py)], fill=c, width=4)
                d.text((self.x0 - 24, py), _fmt(t), font=f_tick, fill=c, anchor="rm")
                d.line([(self.x0, py), (self.x1, py)],
                       fill=_hex(self.theme, "bg_soft"), width=2)
        for t in _nice_ticks(self._xmin, self._xmax):
            px = self._sx(t)
            if self.x0 <= px <= self.x1:
                d.line([(px, self.y0), (px, self.y0 + 12)], fill=c, width=4)
                d.text((px, self.y0 + 30), _fmt(t), font=f_tick, fill=c, anchor="mm")

    def legend(self):
        if not self.legends:
            return
        f = _font(LEGEND_PX)
        d = self.d
        x = self.x0 + 20
        for name, color in self.legends:
            d.line([(x, PAD_T - 60), (x + 60, PAD_T - 60)], fill=color, width=LINE_PX)
            d.text((x + 80, PAD_T - 60), name, font=f, fill=_hex(self.theme, "text"),
                   anchor="lm")
            x += 80 + int(d.textlength(name, font=f)) + 60

    def save(self, path):
        self.img.save(path, "PNG")
        return path


def _line_chart(theme, spec):
    ax = _Axes(theme, spec.get("x_axis", ""), spec.get("y_axis", ""),
               spec.get("y_max"), spec.get("x_max"))
    series = spec.get("series", [])
    all_x, all_y = [], []
    for s in series:
        all_x += [v for v in (_num(v) for v in s.get("x", spec.get("categories", []))) if v is not None]
        all_y += [v for v in (_num(v) for v in s.get("values", [])) if v is not None]
    if not all_x or not all_y:
        raise ValueError("charts_pillow: 无有效数值（全为空/非数字），拒绝静默出图")
    ax.set_limits(min(all_x), max(all_x) or min(all_x) + 1,
                  min(all_y), spec.get("y_max") or max(all_y))
    cycle = theme["colors"].get("chart_cycle", ["0072B2"])
    ax.frame()
    d = ax.d
    for i, s in enumerate(series):
        color = _hex(theme, cycle[i % len(cycle)])
        pts = [(ax._sx(x), ax._sy(y)) for x, y in
               zip((_num(v) for v in s.get("x", spec.get("categories", []))),
                   (_num(v) for v in s.get("values", [])))
               if x is not None and y is not None]
        if len(pts) > 1:
            d.line(pts, fill=color, width=LINE_PX)
        for (px, py) in pts:
            d.ellipse([px - MARKER_PX, py - MARKER_PX, px + MARKER_PX, py + MARKER_PX],
                      fill=color)
        ax.legends.append((str(s.get("name", "系列")), color))
    ax.legend()
    return ax


def _bar_chart(theme, spec):
    ax = _Axes(theme, spec.get("x_axis", ""), spec.get("y_axis", ""),
               spec.get("y_max"), None)
    series = spec.get("series", [])
    cats = [str(c) for c in spec.get("categories", [])]
    ys = [v for s in series for v in (_num(v) for v in s.get("values", [])) if v is not None]
    if not ys:
        raise ValueError("charts_pillow: 无有效数值，拒绝静默出图")
    ymin = min(0.0, min(ys))
    ax.set_limits(0, len(cats), ymin, spec.get("y_max") or max(ys) * 1.1)
    ax.frame()
    d = ax.d
    cycle = theme["colors"].get("chart_cycle", ["0072B2"])
    slot = (ax.x1 - ax.x0) / max(1, len(cats))
    ns = len(series)
    bar_w = slot * 0.62 / max(1, ns)
    f_lab = _font(TICK_PX)
    for ci in range(len(cats)):
        cx = ax.x0 + slot * (ci + 0.5)
        d.text((cx, ax.y0 + 30), cats[ci], font=f_lab,
               fill=_hex(ax.theme, "text"), anchor="mm")
        for si, s in enumerate(series):
            v = _num(s.get("values", [])[ci]) if ci < len(s.get("values", [])) else None
            if v is None:
                continue
            color = _hex(ax.theme, cycle[si % len(cycle)])
            px = cx - slot * 0.31 + bar_w * si
            py = ax._sy(v)
            d.rectangle([px, py, px + bar_w * 0.86, ax.y0], fill=color)
            d.text((px + bar_w * 0.43, py - 24), _fmt(v), font=f_lab,
                   fill=_hex(ax.theme, "text"), anchor="ms")
    for si, s in enumerate(series):
        ax.legends.append((str(s.get("name", "系列")), _hex(ax.theme, cycle[si % len(cycle)])))
    ax.legend()
    return ax


def _scatter_chart(theme, spec):
    ax = _Axes(theme, spec.get("x_axis", ""), spec.get("y_axis", ""),
               spec.get("y_max"), spec.get("x_max"))
    series = spec.get("series", [])
    all_x, all_y = [], []
    for s in series:
        all_x += [v for v in (_num(v) for v in s.get("x", spec.get("categories", []))) if v is not None]
        all_y += [v for v in (_num(v) for v in s.get("values", [])) if v is not None]
    if not all_x or not all_y:
        raise ValueError("charts_pillow: 无有效数值，拒绝静默出图")
    ax.set_limits(min(all_x), max(all_x), min(all_y), spec.get("y_max") or max(all_y))
    ax.frame()
    d = ax.d
    cycle = theme["colors"].get("chart_cycle", ["0072B2"])
    r = MARKER_PX + 4
    for i, s in enumerate(series):
        color = _hex(theme, cycle[i % len(cycle)])
        for x, y in zip((_num(v) for v in s.get("x", spec.get("categories", []))),
                        (_num(v) for v in s.get("values", []))):
            if x is None or y is None:
                continue
            px, py = ax._sx(x), ax._sy(y)
            d.ellipse([px - r, py - r, px + r, py + r], fill=color)
        ax.legends.append((str(s.get("name", "系列")), color))
    ax.legend()
    return ax


_RENDERERS = {"line": _line_chart, "bar": _bar_chart, "scatter": _scatter_chart}


def render_chart_png(theme, spec, out_png):
    """Pillow 手绘图表落盘。spec 类型：line/bar/scatter。返回路径。"""
    kind = str(spec.get("type", "line")).lower().replace("_markers", "")
    fn = _RENDERERS.get(kind)
    if fn is None:
        raise ValueError(f"charts_pillow 不支持类型 {spec.get('type')}（可用 {sorted(_RENDERERS)}；"
                         f"column/pie 等请走 charts_native）")
    ax = fn(theme, spec)
    ax.save(out_png)
    return out_png
