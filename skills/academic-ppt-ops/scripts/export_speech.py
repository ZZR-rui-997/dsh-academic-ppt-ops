# -*- coding: utf-8 -*-
"""export_speech — F17 讲稿导出：outline（含备注）→ 逐页讲稿 DOCX。

输入：outline.md（notes 字段 = 每页讲稿；缺省页自动跳过并告警）
输出：DOCX，每页一节：页码+页标题（Heading 2）+ 讲稿正文 + 预计用时。
依赖：python-docx（DSH runtime 自带）。

用法：python export_speech.py <outline.md> [-o out_speech.docx] [--minutes 15]
"""
import argparse
import io
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from outline_parser import parse_outline          # noqa: E402
import notes as notes_mod                          # noqa: E402

from docx import Document                          # noqa: E402
from docx.shared import Pt as DPt, RGBColor        # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH      # noqa: E402

CHARS_PER_MIN = notes_mod.CHARS_PER_MIN            # 240

SKELETON_MARK = "【备注待补·建议要点】"


def _seconds(text):
    n = notes_mod._count_cn(text)
    return int(round(n / CHARS_PER_MIN * 60))


def export(outline_path, out_path=None, minutes=None):
    parsed = parse_outline(outline_path)
    meta = parsed.get("meta") or {}
    minutes = minutes or meta.get("minutes")
    title = meta.get("title") or os.path.splitext(os.path.basename(outline_path))[0]
    scenario = meta.get("scenario", "")
    speaker = meta.get("presenter", "")

    doc = Document()
    # 封面
    h = doc.add_heading(title, level=0)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = sub.add_run(f"{scenario}  |  汇报人：{speaker or '—'}  |  "
                      f"时长：{minutes or '—'} 分钟")
    run.font.size = DPt(12)
    run.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
    doc.add_page_break()

    total_sec = 0
    missing = []
    for pg in parsed["pages"]:
        ptype = pg["type"]
        f = pg.get("fields") or {}
        pt = f.get("title") or f.get("assertion") or f.get("headline") or ptype
        notes = (pg.get("notes") or "").strip()

        h2 = doc.add_heading(f"第 {pg.get('lineno') and '' or ''}{ptype} — {pt}", level=2)
        # 页码行（用页序而不是 lineno）
        idx = parsed["pages"].index(pg) + 1
        h2.text = f"{idx}. {pt}（{ptype}）"

        if not notes or notes.startswith(SKELETON_MARK):
            missing.append(idx)
            p = doc.add_paragraph()
            r = p.add_run("【此页备注待补——先按页型骨架口头组织】")
            r.font.color.rgb = RGBColor(0xE6, 0x9F, 0x00)
            r.font.bold = True
            sec = 0
        else:
            sec = _seconds(notes)
            total_sec += sec
            p = doc.add_paragraph()
            r = p.add_run(notes)
            r.font.size = DPt(12)
            # 段内换行
            for line in notes.split("\n")[1:]:
                p.add_run("\n" + line)
        meta_p = doc.add_paragraph()
        mr = meta_p.add_run(f"预计 {sec // 60}分{sec % 60:02d}秒" if sec else "—")
        mr.font.size = DPt(10)
        mr.font.color.rgb = RGBColor(0x89, 0x89, 0x89)
        mr.italic = True

    # 尾页：统计
    doc.add_page_break()
    doc.add_heading("讲稿统计", level=2)
    est = total_sec / 60.0
    stat = doc.add_paragraph()
    stat.add_run(f"有讲稿页备注总字数约 {notes_mod._count_cn('x') * 0 + total_sec // 60 * CHARS_PER_MIN} 字"
                 if total_sec else "—")
    stat2 = doc.add_paragraph()
    try:
        budget_ok = minutes is not None and est <= float(minutes) * 0.9 + 0.05
        budget_txt = (f"（预算 {minutes} 分钟，{'达标 ≤' if budget_ok else '超！'} 时长×90%）"
                      if minutes is not None else "")
    except (TypeError, ValueError):
        budget_txt = ""
    stat2.add_run(f"预计净讲时长 {est:.1f} 分钟" + budget_txt)
    if missing:
        stat3 = doc.add_paragraph()
        r = stat3.add_run(f"待补备注页：{', '.join(map(str, missing))}")
        r.font.color.rgb = RGBColor(0xE6, 0x9F, 0x00)

    out_path = out_path or os.path.splitext(outline_path)[0] + "_speech.docx"
    doc.save(out_path)
    return {"out": out_path, "pages": len(parsed["pages"]),
            "missing": missing, "est_minutes": round(est, 1) if total_sec else None}


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("outline")
    ap.add_argument("-o", "--out")
    ap.add_argument("--minutes", type=float)
    args = ap.parse_args()
    r = export(args.outline, args.out, args.minutes)
    print(f"speech docx: {r['out']}  pages={r['pages']}  missing={r['missing']}")


if __name__ == "__main__":
    main()
