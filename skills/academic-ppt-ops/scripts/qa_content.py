# -*- coding: utf-8 -*-
"""qa_content — QA①内容层（design_dev_plan §5 F6 / §6 R07 等）。

对 build_deck 产物做静态内容检查，输出 qa_report.json 的 content 部分：
- 占位词扫描（R07，error）：xxx/TODO/lorem/[insert/待填/占位/待补（备注里的「待补·建议要点」单独归类 warn，因为骨架占位是明确设计）
- 备注体检（F5）：audit_notes 的 per_page verdict + 时长预算
- 引用溯源检查（F11，M1 轻量版）：result_chart/result_image 缺 source 提醒
- 场景骨架告警透传（build_log 的 build_warnings）

用法：python qa_content.py <deck.pptx> [--build-log xx.build_log.json] [-o qa_report.json]
退出码：0=无 error；1=有 error。
"""
import argparse
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation
from pptx.util import Emu

import notes as notes_mod

PLACEHOLDER_HARD = re.compile(
    r"xxx|XXX|TODO|lorem|Lorem|\[insert|待填|占位|【图待补", re.IGNORECASE)
PLACEHOLDER_SOFT = re.compile(r"待补|待完善|待核")


def _slide_texts(slide):
    out = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                t = "".join(r.text for r in p.runs) or p.text
                if t and t.strip():
                    out.append(t.strip())
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    t = cell.text.strip()
                    if t:
                        out.append(t)
    return out


def scan_placeholders(prs):
    """R07：占位词。returns [(page_no, kind, text)]，kind in hard/soft。"""
    hits = []
    for i, slide in enumerate(prs.slides, 1):
        for t in _slide_texts(slide):
            if PLACEHOLDER_HARD.search(t):
                hits.append((i, "hard", t[:60]))
            elif PLACEHOLDER_SOFT.search(t):
                hits.append((i, "soft", t[:60]))
    return hits


def scan_chart_single(prs):
    """R08：一页一图——统计每页 GraphicFrame 图表数量。"""
    bad = []
    for i, slide in enumerate(prs.slides, 1):
        n = sum(1 for sh in slide.shapes
                if getattr(sh, "has_chart", False) and sh.has_chart)
        if n > 1:
            bad.append((i, n))
    return bad


def check_sources(build_log):
    """F11：结果页应有数据来源行（构建期已warn，此处汇总）。"""
    issues = []
    for rep in (build_log or {}).get("page_reports", []):
        if rep.get("type") in ("result_chart", "result_image"):
            for w in rep.get("warnings", []):
                if "source" in w:
                    issues.append((rep["page_no"], w))
    return issues


def run(deck_path, build_log_path=None, out_path=None, outline_path=None):
    prs = Presentation(deck_path)
    build_log = None
    if build_log_path and os.path.isfile(build_log_path):
        with open(build_log_path, encoding="utf-8") as f:
            build_log = json.load(f)

    placeholder_hits = scan_placeholders(prs)
    chart_multi = scan_chart_single(prs)
    source_issues = check_sources(build_log)

    # 备注体检（F5）
    pages_notes = []
    for i, slide in enumerate(prs.slides, 1):
        txt = ""
        if slide.has_notes_slide:
            txt = slide.notes_slide.notes_text_frame.text or ""
        ptype = ""
        if build_log:
            for rep in build_log.get("page_reports", []):
                if rep.get("page_no") == i:
                    ptype = rep.get("type", "")
                    break
        pages_notes.append((i, ptype, txt))
    claimed = None
    if outline_path and os.path.isfile(outline_path):
        from outline_parser import parse_outline
        claimed = parse_outline(outline_path)["meta"].get("minutes")
    note_audit = notes_mod.audit_notes(pages_notes, claimed)

    errors, warns = [], []
    for no, kind, t in placeholder_hits:
        if kind == "hard":
            errors.append({"rule": "R07", "page": no, "msg": f"占位词: {t}"})
        else:
            warns.append({"rule": "R07", "page": no, "msg": f"疑似未完成文案: {t}"})
    # 备注骨架占位（【备注待补·建议要点】）不计 error——它是设计内占位
    skeleton_notes = [n for n in pages_notes
                      if n[2].startswith("【备注待补·建议要点】")]
    for no, ptype, _ in skeleton_notes:
        warns.append({"rule": "F5", "page": no,
                      "msg": f"备注为骨架占位（{ptype}），交付前须补写"})
    for no, n in chart_multi:
        errors.append({"rule": "R08", "page": no, "msg": f"一页含 {n} 幅图表（应 1 幅）"})
    for no, w in source_issues:
        warns.append({"rule": "F11", "page": no, "msg": w})

    build_warns = (build_log or {}).get("build_warnings", [])
    for w in build_warns:
        warns.append({"rule": "F1", "page": None, "msg": w})

    report = {
        "deck": os.path.abspath(deck_path),
        "qa_content": {
            "errors": errors,
            "warnings": warns,
            "notes_audit": note_audit,
            "counts": {"slides": len(prs.slides._sldIdLst),
                       "placeholder_hard": len(errors),
                       "skeleton_notes": len(skeleton_notes)},
        },
    }
    out_path = out_path or re.sub(r"\.pptx$", "", deck_path) + ".qa_content.json"
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("--build-log")
    ap.add_argument("--outline")
    ap.add_argument("-o", "--out")
    args = ap.parse_args()
    bl = args.build_log or re.sub(r"\.pptx$", "", args.deck) + ".build_log.json"
    rep = run(args.deck, bl, args.out, outline_path=args.outline)
    c = rep["qa_content"]
    print(json.dumps({"errors": c["errors"], "warnings": c["warnings"],
                      "notes_total_chars": c["notes_audit"]["total_chars"],
                      "est_minutes": c["notes_audit"]["est_minutes"]},
                     ensure_ascii=False, indent=1))
    return 1 if c["errors"] else 0


if __name__ == "__main__":
    sys.exit(main())
