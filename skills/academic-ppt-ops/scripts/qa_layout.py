# -*- coding: utf-8 -*-
"""qa_layout — QA②布局守卫（design_dev_plan §6 R01–R16，静态几何/字号检查）。

读取 build_deck 产物 PPTX 的形状几何与字号，逐条执行布局守卫：
  R01 正文≥18pt（error；12pt caption/14pt 图表标签为设计内豁免档）
  R02 图表轴字号（由 charts_native.patch_chart_fonts 构建期保证，此处仅透传提醒）
  R03 页标题=26pt（error；cover/section/statement/quote 豁免）
  R04 文本溢出估算（error；全角1.0/半角0.55，容差 1.10 对应 §9 的 10% 误差预算）
  R05 包围盒重叠>0.05in²（error）
  R06 页码右下（error；cover 豁免）
  R09 单页元素≤6（warn）
  R10 对齐偏差 0.05–0.15in（warn）
  R11 主色≤3（warn）
  R12 页数预算（warn，需 --outline）
  R13 结论 3–5 条（warn）
  R14 备份页标记（warn）
  R15 断言句启发式（info）
  R16 浅色文字对比度（warn）
通过标准：0 error 且 warn 逐条确认。结果并入 qa_report.json 的 qa_layout 键。

用法：python qa_layout.py <deck.pptx> [--build-log xx.build_log.json] [--outline xx.md] [-o qa_report.json]
退出码：0=无 error；1=有 error。
"""
import argparse
import json
import math
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation
from pptx.util import Emu

from deckkit import est_lines

EXEMPT_R03 = {"cover", "section", "statement", "quote", "thanks", "question"}
CAPTION_PT = {12.0, 14.0}          # 设计内小字号档：来源行/页码/密集表格/图表标签
OVERLAP_MIN_IN2 = 0.05
OVERFLOW_TOL = 1.10
LINE_FACTOR = 1.35                  # 行高系数（含段距）
EXEMPT_COLORS = re.compile(         # 近白/近黑/bg_soft 不计入主色
    r"^(F[89A-F]|E[EF]|D[DF]|FF|[0-3][0-9A-F])", re.IGNORECASE)


def _in(v):
    return Emu(v).inches if v is not None else None


def _iter_runs(shape):
    if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
        return
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            yield p, r


def _iter_table_runs(shape):
    if not getattr(shape, "has_table", False) or not shape.has_table:
        return
    for row in shape.table.rows:
        for cell in row.cells:
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    yield p, r


def _run_size(r):
    return float(r.font.size.pt) if r.font.size is not None else None


def _run_color(r):
    try:
        if r.font.color and r.font.color.type is not None:
            c = r.font.color.rgb
            return str(c) if c is not None else None
    except Exception:
        pass
    return None


def _shape_fill_hex(shape):
    try:
        fill = shape.fill
        if fill.type is not None and fill.type == 1:  # MSO_FILL.SOLID
            c = fill.fore_color.rgb
            return str(c) if c is not None else None
    except Exception:
        pass
    return None


def _collect(page_no, slide, log):
    """收集一页的形状记录。log 为本页 warnings 累积列表（dict 规则项）。"""
    shapes = []
    for sh in slide.shapes:
        rec = {
            "shape": sh,
            "left": _in(sh.left), "top": _in(sh.top),
            "w": _in(sh.width), "h": _in(sh.height),
            "runs": [], "has_chart": getattr(sh, "has_chart", False) and sh.has_chart,
            "is_table": getattr(sh, "has_table", False) and sh.has_table,
            "is_pic": sh.shape_type == 13,  # PICTURE
            "name": (getattr(sh, "name", "") or ""),
        }
        for p, r in list(_iter_runs(sh)) + list(_iter_table_runs(sh)):
            rec["runs"].append({
                "text": r.text or "",
                "size": _run_size(r),
                "color": _run_color(r),
                "bold": bool(r.font.bold),
            })
        rec["fill"] = _shape_fill_hex(sh)
        rec["texts"] = " ".join(x["text"] for x in rec["runs"]).strip()
        shapes.append(rec)
    log.append(("shapes", shapes))


def _r01_body_size(shapes, page_no, errors):
    for rec in shapes:
        for run in rec["runs"]:
            s = run["size"]
            if s is None:
                continue
            if 15.0 <= s <= 17.0 or s < 12.0:
                errors.append({"rule": "R01", "page": page_no,
                               "msg": f"字号 {s:g}pt 落在禁用带（正文≥18；豁免档仅 12/14）: {run['text'][:24]}"})
            elif s in (13.0,) :
                errors.append({"rule": "R01", "page": page_no,
                               "msg": f"字号 13pt 非设计档: {run['text'][:24]}"})


def _r03_title(shapes, page_no, ptype, errors):
    if ptype in EXEMPT_R03 or ptype is None:
        return
    for rec in shapes:
        if rec["top"] is None or rec["top"] > 1.3:
            continue
        for run in rec["runs"]:
            if run["size"] == 26.0:
                return
    # 标题带内没有任何 26pt 文本
    errors.append({"rule": "R03", "page": page_no,
                   "msg": f"页标题应为 26pt（页型 {ptype}）"})


def _r04_overflow(shapes, page_no, errors):
    for rec in shapes:
        if rec["w"] is None or rec["h"] is None or rec["w"] <= 0.2:
            continue
        if not rec["runs"] or rec["has_chart"] or rec["is_pic"]:
            continue
        total_h = 0.0
        max_size = 0.0
        for run in rec["runs"]:
            s = run["size"] or 18.0
            max_size = max(max_size, s)
        # 逐段估行（把所有 run 文本串起来按整框宽度估）
        text = rec["texts"]
        if not text:
            continue
        lines = est_lines(text, rec["w"] - 0.2, max_size)
        total_h = lines * (max_size / 72.0) * LINE_FACTOR + 0.12
        if total_h > rec["h"] * OVERFLOW_TOL + 0.02:
            errors.append({"rule": "R04", "page": page_no,
                           "msg": f"文本可能溢出：估 {total_h:.2f}in > 框 {rec['h']:.2f}in ({text[:20]}…)"})


def _bbox(rec):
    return (rec["left"], rec["top"], rec["left"] + rec["w"], rec["top"] + rec["h"])


def _r05_overlap(shapes, page_no, errors):
    solid = [r for r in shapes
             if r["left"] is not None and r["w"] and r["h"]
             and (r["texts"] or r["has_chart"] or r["is_pic"] or r["is_table"])]
    for i in range(len(solid)):
        for j in range(i + 1, len(solid)):
            a, b = _bbox(solid[i]), _bbox(solid[j])
            ox = min(a[2], b[2]) - max(a[0], b[0])
            oy = min(a[3], b[3]) - max(a[1], b[1])
            if ox > 0 and oy > 0 and ox * oy > OVERLAP_MIN_IN2:
                t1, t2 = solid[i]["texts"][:12], solid[j]["texts"][:12]
                errors.append({"rule": "R05", "page": page_no,
                               "msg": f"元素重叠 {ox*oy:.2f}in²: [{t1}] × [{t2}]"})


def _r06_pagenum(shapes, page_no, ptype, errors):
    if ptype == "cover":
        return
    for rec in shapes:
        if rec["texts"] and re.fullmatch(r"\d+(?:\s*/\s*\d+)?", rec["texts"]) \
                and rec["left"] and rec["left"] > 11.5 and rec["top"] and rec["top"] > 6.7:
            return
    errors.append({"rule": "R06", "page": page_no, "msg": "页码缺失或不在右下角"})


CHROME_NAMES = {"title", "pagenum", "title_anchor"}


def _is_chrome(rec):
    return (rec.get("name") or "") in CHROME_NAMES


def _r09_elements(shapes, page_no, warns):
    n = sum(1 for r in shapes
            if (r["texts"] or r["has_chart"] or r["is_pic"] or r["is_table"])
            and not _is_chrome(r))
    if n > 6:
        warns.append({"rule": "R09", "page": page_no, "msg": f"页面元素 {n} 个（>6，信息密度偏高）"})


def _r10_align(shapes, page_no, warns):
    xs = sorted(r["left"] for r in shapes
                if r["left"] is not None and (r["texts"] or r["has_chart"] or r["is_table"])
                and not _is_chrome(r)
                and not (not r.get("fill") and _covering_fill(shapes, r)))
    for i in range(1, len(xs)):
        d = xs[i] - xs[i - 1]
        if 0.06 <= d <= 0.15:
            warns.append({"rule": "R10", "page": page_no,
                          "msg": f"左缘疑似未对齐（差 {d:.2f}in）"})
            break


def _r11_colors(shapes, page_no, warns):
    colors = set()
    for r in shapes:
        for run in r["runs"]:
            if run["color"] and not EXEMPT_COLORS.match(run["color"]):
                colors.add(run["color"].upper())
        if r["fill"] and not EXEMPT_COLORS.match(r["fill"]):
            colors.add(r["fill"].upper())
    if len(colors) > 3:
        warns.append({"rule": "R11", "page": page_no,
                      "msg": f"主色 {len(colors)} 种（>3）: {sorted(colors)[:6]}"})


def _r13_conclusion(shapes, page_no, ptype, warns):
    if ptype != "conclusion":
        return
    n = 0
    for r in shapes:
        for run in r["runs"]:
            if re.match(r"^\s*结论\s*\d", run["text"]):
                n += 1
    if n and not (3 <= n <= 5):
        warns.append({"rule": "R13", "page": page_no, "msg": f"结论 {n} 条（建议 3–5）"})


def _r14_backup(shapes, page_no, ptype, warns):
    if ptype != "backup":
        return
    if not any("备份" in r["texts"] for r in shapes):
        warns.append({"rule": "R14", "page": page_no, "msg": "备份页缺「备份」标记"})


def _r15_assertion(ptype, title, page_no, infos):
    if ptype in ("result_chart", "result_image") and title:
        if len(title) < 8 or re.match(r"^(实验|结果|测试)[之0-9一二三四五六七八九十]*$|^第.章", title):
            infos.append({"rule": "R15", "page": page_no,
                          "msg": f"标题疑非断言句:「{title[:24]}」"})


def _covering_fill(shapes, rec):
    """文本框自身无填充时，取压在其下方的有色形状填充当作背景。

    流程图/卡片页把文字单独摆在一个无填充 textbox 上、底色由下面的圆角矩形
    提供；只看 textbox 自己的 fill 会把白字判成「白底白字」。
    """
    if rec["left"] is None or not rec["w"] or not rec["h"]:
        return None
    cx, cy = rec["left"] + rec["w"] / 2, rec["top"] + rec["h"] / 2
    best = None
    for other in shapes:
        f = other.get("fill")
        if other is rec or not f or len(f) != 6 or f.upper() == "FFFFFF":
            continue
        if other["left"] is None or not other["w"] or not other["h"]:
            continue
        if (other["left"] <= cx <= other["left"] + other["w"]
                and other["top"] <= cy <= other["top"] + other["h"]):
            area = other["w"] * other["h"]
            if best is None or area < best[0]:
                best = (area, f)
    return best[1] if best else None


def _r16_contrast(shapes, page_no, warns):
    def lum(hex6):
        r, g, b = (int(hex6[i:i + 2], 16) / 255 for i in (0, 2, 4))
        f = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
        return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)
    for r in shapes:
        # 以所在形状的填充色为背景；无填充则看正下方有无有色形状；再不行按白底
        bg_hex = r["fill"] if r["fill"] and len(r["fill"]) == 6 else "FFFFFF"
        if bg_hex == "FFFFFF":
            bg_hex = _covering_fill(shapes, r) or "FFFFFF"
        for run in r["runs"]:
            c = run["color"]
            if c and len(c) == 6:
                try:
                    la, lb = sorted((lum(bg_hex), lum(c)), reverse=True)
                    ratio = (la + 0.05) / (lb + 0.05)
                except Exception:
                    continue
                if ratio < 4.5 and not run["bold"]:
                    warns.append({"rule": "R16", "page": page_no,
                                  "msg": f"文字对比度不足({ratio:.1f}:1): #{c} on #{bg_hex} {run['text'][:16]}"})
                    break


# F16：规则 → 修复建议（写进 qa_report.json，闭环提示）
FIX_HINTS = {
    "R01": "字号低于 18pt 硬底线：改 outline 对应字段文案精简，或在 layouts 页型里调大字号（禁用带 15-17pt）",
    "R02": "图表轴标签 ≥14pt、轴标题 ≥18pt：检查 charts_native/charts_pillow 输出",
    "R03": "页标题带（y≤1.3in）缺 26pt 标题：确认 outline 该页有 title/assertion 字段，页型注册需 (fn, True)",
    "R04": "文本溢出：精简文案、缩短行宽，或调大版式框高（est_lines 全角1.0/半角0.55 口径）",
    "R05": "元素重叠：挪动/缩小重叠框（两 bbox 交积 >0.05in²），参照页型坐标表错开",
    "R06": "页码缺失或不在右下角：页型应调 deckkit.add_pagenum（cover 除外）",
    "R07": "占位词残留：补真实内容或删除该文本框（待补须走备注骨架提示语，不进页面）",
    "R08": "一页多图：拆成多页 result_chart（一页一图一结论）",
    "R09": "元素 >6：合并/删减要点，或拆页（单页信息密度守卫）",
    "R10": "左缘不对齐（差 0.06-0.15in）：对齐到 BODY_L=0.6 或栏位起点",
    "R11": "主色 >3：收敛到主题 colors.primary/accent/text 系",
    "R12": "页数超预算：合并或删页，参照场景骨架（组会 12+3 / 答辩 25-40）",
    "R13": "结论条数不在 3-5：补足或精简「结论N」条目",
    "R14": "备份页缺「备份」标记：backup 页型自带徽章，确认走 backup 页型",
    "R15": "结果页标题建议写断言句（结论式，非『实验结果一』）",
    "R16": "对比度 <4.5:1：换深色文字或加粗（bold 豁免），白底用 text/primary 色",
}


def attach_hints(findings):
    """F16：给 findings 原地加 fix_hint 字段。"""
    for f in findings:
        rule = f.get("rule") if isinstance(f, dict) else None
        if rule and rule in FIX_HINTS:
            f["fix_hint"] = FIX_HINTS[rule]
    return findings


def run(deck_path, build_log_path=None, outline_path=None, out_path=None):
    prs = Presentation(deck_path)
    build_log = None
    if build_log_path and os.path.isfile(build_log_path):
        with open(build_log_path, encoding="utf-8") as f:
            build_log = json.load(f)
    reports = {}
    if build_log:
        for rep in build_log.get("page_reports", []):
            reports[rep.get("page_no")] = rep

    budget = None
    if outline_path and os.path.isfile(outline_path):
        from outline_parser import parse_outline
        budget = parse_outline(outline_path)["meta"].get("page_budget") or {}

    errors, warns, infos = [], [], []
    n_backup = 0
    for i, slide in enumerate(prs.slides, 1):
        rep = reports.get(i) or {}
        ptype = rep.get("type")
        staged = []
        _collect(i, slide, staged)
        shapes = staged[-1][1]
        _r01_body_size(shapes, i, errors)
        _r03_title(shapes, i, ptype, errors)
        _r04_overflow(shapes, i, errors)
        _r05_overlap(shapes, i, errors)
        _r06_pagenum(shapes, i, ptype, errors)
        _r09_elements(shapes, i, warns)
        _r10_align(shapes, i, warns)
        _r11_colors(shapes, i, warns)
        _r13_conclusion(shapes, i, ptype, warns)
        _r14_backup(shapes, i, ptype, warns)
        if ptype == "backup":
            n_backup += 1
        _r15_assertion(ptype, rep.get("title"), i, infos)
        _r16_contrast(shapes, i, warns)

    # R12 页数预算（warn）
    if budget:
        total = len(prs.slides._sldIdLst)
        cap = int(budget.get("total") or 999) + int(budget.get("backup") or 0)
        if total > cap:
            warns.append({"rule": "R12", "page": None,
                          "msg": f"总页数 {total} 超预算 {cap}（正文 {budget.get('total')}+备份 {budget.get('backup')}）"})

    attach_hints(errors)
    attach_hints(warns)
    attach_hints(infos)
    out = {
        "deck": os.path.abspath(deck_path),
        "qa_layout": {
            "errors": errors, "warnings": warns, "infos": infos,
            "counts": {"slides": len(prs.slides._sldIdLst), "backup_pages": n_backup,
                       "errors": len(errors), "warnings": len(warns)},
        },
    }
    out_path = out_path or re.sub(r"\.pptx$", "", deck_path) + ".qa_report.json"
    # 并入已有 qa_report.json（qa_content 产出）
    merged = {}
    if os.path.isfile(out_path):
        try:
            with open(out_path, encoding="utf-8") as f:
                merged = json.load(f)
        except Exception:
            merged = {}
    merged.update(out)
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(merged, f, ensure_ascii=False, indent=1)
    return merged


def main():
    # GBK 控制台容错：摘要里有 ²/in² 等字符，直接 print 会 UnicodeEncodeError
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("--build-log")
    ap.add_argument("--outline")
    ap.add_argument("-o", "--out")
    args = ap.parse_args()
    bl = args.build_log or re.sub(r"\.pptx$", "", args.deck) + ".build_log.json"
    ol = args.outline
    rep = run(args.deck, bl, ol, args.out)
    q = rep["qa_layout"]
    print(json.dumps({"errors": q["errors"], "warnings": q["warnings"],
                      "infos": q["infos"], "counts": q["counts"]},
                     ensure_ascii=False, indent=1))
    return 1 if q["errors"] else 0


if __name__ == "__main__":
    sys.exit(main())
