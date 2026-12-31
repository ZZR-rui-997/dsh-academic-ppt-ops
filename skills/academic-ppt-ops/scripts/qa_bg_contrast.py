#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""qa_bg_contrast — R16b 真实背景对比度补充检查（补 R16「无 fill 一律按白底」盲区）。

R16 只看文本框自身 fill；透明文本框压在深色矩形或图片上时会被 R16 误判为白底通过。
本脚本按 PPTX 形状 z-order 找文本框下方真实衬底色（纯色形状 / 母版背景），
有 --render-dir（qa_visual.py 导出的逐页 PNG）时还能取被压图片上的真实像素色。

用法：
    python qa_bg_contrast.py <deck.pptx> [--render-dir out/render] [-o qa_bg_contrast.json]
    python qa_bg_contrast.py --self-test

退出码：0 完成检查（warn 不阻塞，与 qa_layout 口径一致）| 2 参数/文件不可读。
依赖：python-pptx（本 skill 原有）；Pillow 仅 --render-dir 模式与 --self-test 需要。
"""
import argparse
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from pptx import Presentation  # noqa: E402
from pptx.opc.constants import RELATIONSHIP_TYPE as RT  # noqa: E402

from qa_layout import _iter_runs, _iter_table_runs  # noqa: E402

R16B_THRESHOLD = 4.5


def wcag_ratio(fg_hex, bg_hex):
    def lum(h):
        r, g, b = (int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
        f = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
        return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)
    l1, l2 = sorted((lum(fg_hex), lum(bg_hex)), reverse=True)
    return (l1 + 0.05) / (l2 + 0.05)


def _norm_hex6(val):
    if val is None:
        return None
    s = str(val).strip().lstrip("#").upper()
    return s if re.fullmatch(r"[0-9A-F]{6}", s) else None


def _theme_palette(slide):
    """Resolve clrMap + theme clrScheme to {'bg1': 'FFFFFF', ...} hex map."""
    pal = {}
    try:
        master = slide.slide_layout.slide_master
        clr_map_el = master._element.find(
            "{http://schemas.openxmlformats.org/presentationml/2006/main}clrMap")
        theme_part = master.part.part_related_by(RT.THEME)
        ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
        scheme = theme_part._element.find(".//%sclrScheme" % ns)
        raw = {}
        if scheme is not None:
            for child in scheme:
                tag = child.tag.split("}")[-1]
                srgb = child.find("%ssrgbClr" % ns)
                sysclr = child.find("%ssysClr" % ns)
                h = srgb.get("val") if srgb is not None else (sysclr.get("lastClr") if sysclr is not None else None)
                h = _norm_hex6(h)
                if h:
                    raw[tag] = h
        cmap = dict(clr_map_el.attrib) if clr_map_el is not None else {}
        for role in ("bg1", "tx1", "bg2", "tx2"):
            target = cmap.get(role, role)
            if target in raw:
                pal[role] = raw[target]
        for key, val in raw.items():
            pal.setdefault(key, val)
    except Exception:
        pass
    return pal


def _resolved_run_color(r, pal):
    try:
        if r.font.color and r.font.color.type is not None and r.font.color.rgb is not None:
            c = _norm_hex6(r.font.color.rgb)
            if c:
                return c
    except Exception:
        pass
    try:
        rPr = r._r.rPr
        if rPr is None:
            return None
        ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
        srgb = rPr.find(".//%ssrgbClr" % ns)
        if srgb is not None:
            return _norm_hex6(srgb.get("val"))
        sc = rPr.find(".//%sschemeClr" % ns)
        if sc is not None:
            return pal.get(sc.get("val"))
    except Exception:
        pass
    return None


def _shape_resolved_runs(sh_obj, pal):
    out = []
    try:
        for _p, r in list(_iter_runs(sh_obj)) + list(_iter_table_runs(sh_obj)):
            out.append({"text": r.text or "", "color": _resolved_run_color(r, pal),
                        "bold": bool(r.font.bold)})
    except Exception:
        pass
    return out


def _shape_fill_hex(sh):
    try:
        if sh.fill is not None and sh.fill.type is not None and int(sh.fill.type) == 1 and sh.fill.fore_color.rgb is not None:
            return _norm_hex6(sh.fill.fore_color.rgb)
    except Exception:
        pass
    return None


def _local_collect(slide, pal):
    shapes = []
    for sh in slide.shapes:
        shapes.append({
            "shape": sh,
            "left": (sh.left / 914400.0) if sh.left is not None else None,
            "top": (sh.top / 914400.0) if sh.top is not None else None,
            "w": (sh.width / 914400.0) if sh.width is not None else None,
            "h": (sh.height / 914400.0) if sh.height is not None else None,
            "is_pic": sh.shape_type == 13,
            "fill": _shape_fill_hex(sh),
            "runs": _shape_resolved_runs(sh, pal),
        })
    return shapes


def _slide_bg_hex(slide):
    try:
        fill = slide.background.fill
        if fill.type is not None and int(fill.type) == 1 and fill.fore_color.rgb is not None:
            return _norm_hex6(fill.fore_color.rgb)
    except Exception:
        pass
    return "FFFFFF"


def _covers(rec, px, py):
    l, t, w, h = rec["left"], rec["top"], rec["w"], rec["h"]
    if None in (l, t, w, h) or w <= 0 or h <= 0:
        return False
    return (l - 1e-6 <= px <= l + w + 1e-6) and (t - 1e-6 <= py <= t + h + 1e-6)


def audit_deck(pptx_path, render_dir=None):
    prs = Presentation(pptx_path)
    if render_dir is not None and not os.path.isdir(render_dir):
        raise ValueError("render_dir 不存在或不是目录：%s" % render_dir)
    sw, sh_in = prs.slide_width / 914400.0, prs.slide_height / 914400.0
    warns = []
    pages = []
    for page_no, slide in enumerate(prs.slides, 1):
        pal = _theme_palette(slide)
        bg_default = _slide_bg_hex(slide)
        shapes = _local_collect(slide, pal)
        img = None
        if render_dir:
            for cand in ("slide_%02d.png" % page_no, "slide_%d.png" % page_no, "%d.png" % page_no):
                cp = os.path.join(render_dir, cand)
                if os.path.isfile(cp):
                    from PIL import Image
                    img = Image.open(cp).convert("RGB")
                    break
            if img is None:
                # 回退：匹配目录里文件名含页码的 png（按 manifest 或排序索引）
                pngs = sorted(f for f in os.listdir(render_dir) if f.lower().endswith(".png")
                              and "contact" not in f.lower())
                if 1 <= page_no <= len(pngs):
                    from PIL import Image
                    img = Image.open(os.path.join(render_dir, pngs[page_no - 1])).convert("RGB")

        page_items = []
        for idx, rec in enumerate(shapes):
            if not rec["runs"] or rec["left"] is None or rec["w"] is None:
                continue
            bg_set = {}
            unknown_pts = 0
            for fx in (0.25, 0.5, 0.75):
                for fy in (0.25, 0.5, 0.75):
                    px = rec["left"] + fx * rec["w"]
                    py = rec["top"] + fy * rec["h"]
                    found = None
                    for j in range(idx - 1, -1, -1):
                        under = shapes[j]
                        if not _covers(under, px, py):
                            continue
                        if under["fill"]:
                            found = ("shape-fill", under["fill"])
                            break
                        if under["is_pic"]:
                            if img is not None:
                                ix = max(0, min(img.width - 1, int(px / sw * img.width)))
                                iy = max(0, min(img.height - 1, int(py / sh_in * img.height)))
                                r8, g8, b8 = img.getpixel((ix, iy))[:3]
                                found = ("render-pixel", "%02X%02X%02X" % (r8, g8, b8))
                            else:
                                unknown_pts += 1
                                found = "UNKNOWN_PIC"
                            break
                    if found is None:
                        found = ("slide-bg", bg_default)
                    if found != "UNKNOWN_PIC":
                        bg_set[found[1]] = found[0]

            min_ratio, worst = None, None
            for r in rec["runs"]:
                c = r.get("color") or (pal.get("tx1") if r.get("text") else None)
                if not c or len(c) != 6 or r["bold"]:
                    continue
                for bg_hex, src in bg_set.items():
                    ratio = wcag_ratio(c, bg_hex)
                    if min_ratio is None or ratio < min_ratio:
                        min_ratio, worst = ratio, (r["text"][:24], c, bg_hex, src)
            if worst and min_ratio < R16B_THRESHOLD:
                page_items.append({
                    "rule": "R16b", "level": "warn", "page": page_no,
                    "ratio": round(min_ratio, 2), "text": worst[0], "fg": worst[1], "bg": worst[2],
                    "bg_source": worst[3],
                    "msg": "文字在真实衬底色上对比度不足(%.2f:1 <4.5): #%s on #%s（%s）" % (min_ratio, worst[1], worst[2], worst[3]),
                })
            if unknown_pts and not bg_set:
                page_items.append({
                    "rule": "R16b-bg", "level": "info", "page": page_no,
                    "msg": "文本框压在图片背景上，未提供 --render-dir 渲染图，未核其像素对比度（可先跑 qa_visual.py 再带 --render-dir 复查）",
                })
        pages.append({"page": page_no, "warnings": page_items})
        warns.extend(page_items)
    return {"deck": os.path.abspath(pptx_path), "warn_count": sum(1 for w in warns if w["level"] == "warn"),
            "pages": pages, "warnings": warns}


def run_self_test():
    import tempfile
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from PIL import Image

    with tempfile.TemporaryDirectory(prefix="qa_r16b_") as tmp:
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(10), Inches(7.5)
        blank = prs.slide_layouts[6]

        # S1: dark rectangle underneath + transparent textbox with dark text (R16 misses, R16b catches)
        s1 = prs.slides.add_slide(blank)
        rect = s1.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(7.5))
        rect.fill.solid()
        rect.fill.fore_color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
        rect.line.fill.background()
        tb = s1.shapes.add_textbox(Inches(1), Inches(2), Inches(6), Inches(1))
        run = tb.text_frame.paragraphs[0].add_run()
        run.text = "深色文字压在深底色上"
        run.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
        run.font.bold = False

        # S2: same dark background + white text (should pass)
        s2 = prs.slides.add_slide(blank)
        r2 = s2.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(7.5))
        r2.fill.solid()
        r2.fill.fore_color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
        r2.line.fill.background()
        tb2 = s2.shapes.add_textbox(Inches(1), Inches(2), Inches(6), Inches(1))
        run2 = tb2.text_frame.paragraphs[0].add_run()
        run2.text = "白色文字压深底色正常"
        run2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        run2.font.bold = False

        # S3: dark full-bleed image + transparent textbox with mid-gray text (needs render-dir pixel check)
        s3 = prs.slides.add_slide(blank)
        img_path = os.path.join(tmp, "bg_dark.png")
        Image.new("RGB", (200, 150), (32, 32, 32)).save(img_path)
        s3.shapes.add_picture(img_path, Inches(0), Inches(0), Inches(10), Inches(7.5))
        tb3 = s3.shapes.add_textbox(Inches(1), Inches(2), Inches(6), Inches(1))
        run3 = tb3.text_frame.paragraphs[0].add_run()
        run3.text = "灰字压深图"
        run3.font.color.rgb = RGBColor(0x77, 0x77, 0x77)

        deck = os.path.join(tmp, "deck.pptx")
        prs.save(deck)

        prs_re = Presentation(deck)
        s1_slide = prs_re.slides[0]
        old_shapes = [{
            "runs": [{"text": r["text"], "color": r["color"], "bold": r["bold"]}
                     for r in _shape_resolved_runs(sh, _theme_palette(s1_slide))] or [],
            "fill": _shape_fill_hex(sh),
        } for sh in s1_slide.shapes]
        # 旧 R16 逻辑原样内联验证：取形状自身 fill（透明框视为白底 FFFFFF）
        old_warns = []
        for r in old_shapes:
            bg_hex = r["fill"] if r["fill"] and len(r["fill"]) == 6 else "FFFFFF"
            for run in r["runs"]:
                if run["color"] and wcag_ratio(run["color"], bg_hex) < 4.5 and not run["bold"]:
                    old_warns.append(run)
                    break
        assert not old_warns, "前提校验失败：R16 本应在透明框+深底场景漏报"

        res = audit_deck(deck)
        by_page = {p["page"]: [w for w in p["warnings"] if w["rule"] == "R16b"] for p in res["pages"]}
        assert len(by_page[1]) >= 1, "R16b 漏报第1页深色压深底"
        assert not by_page[2], "R16b 误报第2页白字压深底: %s" % by_page[2]
        # 回归锚：原 qa_layout._r16_contrast 白字压深底公式（修复前算成 0.07:1 误报）也必须通过
        from qa_layout import _r16_contrast
        s2_shapes = [{"runs": [{"text": "白字", "color": "FFFFFF", "bold": False}], "fill": "1B2A4A"}]
        old_s2_warns = []
        _r16_contrast(s2_shapes, 2, old_s2_warns)
        assert not old_s2_warns, "_r16_contrast 修复后仍误报白字压深底（亮暗比分子分母必须取 max/min）: %s" % old_s2_warns
        assert not by_page[3], "未给 render-dir 时不应对图片背景硬猜色"

        render_dir = os.path.join(tmp, "render")
        os.makedirs(render_dir)
        # Rendered PNGs for S1/S2/S3 (simulate exported slides)
        Image.new("RGB", (200, 150), (27, 42, 74)).save(os.path.join(render_dir, "slide_01.png"))
        Image.new("RGB", (200, 150), (27, 42, 74)).save(os.path.join(render_dir, "slide_02.png"))
        Image.new("RGB", (200, 150), (32, 32, 32)).save(os.path.join(render_dir, "slide_03.png"))
        res2 = audit_deck(deck, render_dir=render_dir)
        s3_w = [w for w in res2["warnings"] if w["page"] == 3 and w["rule"] == "R16b"]
        assert len(s3_w) == 1 and s3_w[0]["bg_source"] == "render-pixel", res2["warnings"]

        print("qa_bg_contrast SELF-TEST PASS (旧R16漏报已证 + R16b 形状底/像素底/白字不误报 4 场景)")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description="R16b 真实衬底色/像素背景对比度检查（warn 不阻塞）")
    ap.add_argument("pptx", nargs="?", help="deck.pptx 路径")
    ap.add_argument("--render-dir", default=None, help="qa_visual.py 导出的逐页 PNG 目录（可选，用于图片底像素采样）")
    ap.add_argument("-o", "--output", default=None, help="结果 JSON 输出路径（可选）")
    ap.add_argument("--self-test", action="store_true")
    args = ap.parse_args(argv)
    if args.self_test:
        try:
            return run_self_test()
        except AssertionError as exc:
            print("SELF-TEST FAIL: %s" % exc)
            return 1
    if not args.pptx or not os.path.isfile(args.pptx):
        print("[x] 找不到 PPTX 文件：%s" % args.pptx, file=sys.stderr)
        return 2
    try:
        res = audit_deck(args.pptx, render_dir=args.render_dir)
    except ValueError as exc:
        print("[x] %s" % exc, file=sys.stderr)
        return 2
    if args.output:
        with open(args.output, "w", encoding="utf-8", newline="\n") as fh:
            json.dump(res, fh, ensure_ascii=False, indent=2)
    print("qa_bg_contrast: R16b 警告 %d 条（详情见下方或 JSON）" % res["warn_count"])
    for w in res["warnings"]:
        if w["level"] == "warn":
            print("  [WARN] p%d %s" % (w["page"], w["msg"]))
    infos = [w for w in res["warnings"] if w.get("level") != "warn"]
    if infos:
        print("qa_bg_contrast: 未检/提示 %d 条（含未给 --render-dir 时的图片底对比度未核项，不等于已通过）" % len(infos))
        for w in infos:
            print("  [INFO] p%s %s" % (w.get("page", "?"), w.get("msg", "")))
    return 0


if __name__ == "__main__":
    sys.exit(main())
