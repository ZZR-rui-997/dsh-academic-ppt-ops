# -*- coding: utf-8 -*-
"""build_deck — 主生成器（M1）：outline.md → deck.pptx。

用法：
  python build_deck.py <outline.md> [-o out.pptx] [--theme academic_blue]

流程（design_dev_plan §2.1）：
  parse_outline → 校验/补全 notes → 场景骨架检查 → 逐页 render_page → 保存
字体探测在 qa_layout/QA 阶段做，此处只记录主题与字体配置。
"""
import argparse
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import deckkit
import layouts
import layouts_academic          # noqa: F401  注册表副作用导入
import notes as notes_mod
from outline_parser import parse_outline, validate_pages

SCENARIO_LABELS = {"groupmeeting": "组会汇报", "defense": "学位答辩",
                   "conference": "学术会议报告"}
BACKUP_MARK = "backup"


# ---------------------------------------------------------------- F1 场景骨架检查
def skeleton_check(meta, pages, out_warns):
    """按三骨架的硬规则检查页序/末页/预算，只告警不改写。"""
    scenario = str(meta.get("scenario", "groupmeeting")).lower()
    types = [p["type"] for p in pages]
    body = [t for t in types if t != BACKUP_MARK]
    n_backup = len(types) - len(body)

    budget = meta.get("page_budget") or {}
    total_budget = budget.get("total")
    backup_budget = budget.get("backup")

    if scenario == "groupmeeting":
        if body and body[-1] != "plan":
            out_warns.append("组会骨架：末页应为 plan（下一步计划），不是致谢（F1）")
        if "thanks" in types:
            out_warns.append("组会骨架：不建议放致谢页，末页留给 plan")
        if total_budget and len(body) > int(total_budget):
            out_warns.append(f"组会骨架：正文 {len(body)} 页超出预算 {total_budget}（12 封顶）")
        if "toc" in types:
            out_warns.append("组会骨架：12 页规模一般不放目录页（F1）")
    elif scenario == "defense":
        for need in ("toc", "conclusion", "limitation", "thanks"):
            if need not in types:
                out_warns.append(f"答辩骨架：缺 {need} 页（F1 五段式）")
        if total_budget and (len(body) < 20 or len(body) > int(total_budget)):
            out_warns.append(f"答辩骨架：正文 {len(body)} 页，通常 25-40 页范围内（F1）")
        for fn in ("method", "result_chart", "result_image"):
            cnt = types.count(fn)
            if fn == "method" and cnt < 3:
                out_warns.append("答辩骨架：method 页通常 4-6 页（F1）")
            if fn.startswith("result") and cnt < 4:
                out_warns.append("答辩骨架：核心结果（result_*）通常 5-8 页（F1）")
    elif scenario == "conference":
        if "toc" in types:
            out_warns.append("会议报告骨架：不放目录/大纲页（Peyton Jones，F1）")
        if total_budget and len(body) > int(total_budget):
            out_warns.append(f"会议报告骨架：正文 {len(body)} 页超出预算 {total_budget}（15-20）")
    if backup_budget is not None and n_backup != int(backup_budget):
        out_warns.append(f"备份页 {n_backup} 张，front matter 预算 {backup_budget}")
    return scenario


def ensure_notes(parsed, meta):
    """缺备注 → notes.ensure_notes 骨架提示语占位（明确标注待补，不强造内容）。"""
    filled = 0
    for pg in parsed["pages"]:
        before = pg.get("notes")
        pg["notes"] = notes_mod.ensure_notes(pg, pg["type"])
        if not before:
            filled += 1
    return filled


def resolve_data_charts(parsed, base_dir, warns):
    """F18：outline 里 chart.data 引用 → 展开为 categories/series。"""
    import data_feed
    for pg in parsed["pages"]:
        chart = (pg.get("fields") or {}).get("chart")
        if isinstance(chart, dict) and chart.get("data"):
            chart2, w = data_feed.resolve_chart(chart, base_dir)
            pg["fields"]["chart"] = chart2
            warns.extend(f"p{pg.get('lineno') or '?'} F18: {x}" for x in w)


def build(outline_path, out_path=None, theme_name=None):
    parsed = parse_outline(outline_path)
    meta = parsed["meta"]
    warns = list(parsed["warnings"])
    theme_name = theme_name or meta.get("theme") or "academic_blue"
    theme = deckkit.load_theme(theme_name)
    meta.setdefault("scenario_label",
                    SCENARIO_LABELS.get(str(meta.get("scenario", "")).lower(),
                                        meta.get("scenario", "")))

    type_problems = validate_pages(parsed["pages"])
    warns.extend(type_problems)

    scenario = skeleton_check(meta, parsed["pages"], warns)
    filled = ensure_notes(parsed, meta)
    if filled:
        warns.append(f"{filled} 页缺备注 → 已用骨架提示语占位（交付前须补写）")
    resolve_data_charts(parsed, os.path.dirname(os.path.abspath(outline_path)), warns)

    prs = deckkit.new_deck(theme)
    total = len(parsed["pages"])
    page_reports = []
    for i, pg in enumerate(parsed["pages"], 1):
        ctx = {"meta": meta, "page_no": i, "total": total,
               "assets_dir": os.path.dirname(os.path.abspath(outline_path))}
        rep = layouts.render_page(prs, theme, pg, ctx)
        page_reports.append(rep)

    out_path = out_path or re.sub(r"\.md$", "", outline_path) + ".pptx"
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)

    # F22 动画（v1.1）：meta.animation = fade | none（缺省 fade 统一淡入）
    anim_mode = str(meta.get("animation", "fade")).lower()
    if anim_mode == "fade":
        import animations
        animations.apply_fade_all(prs)

    prs.save(out_path)

    summary = {
        "outline": os.path.abspath(outline_path),
        "output": os.path.abspath(out_path),
        "scenario": scenario,
        "theme": theme_name,
        "pages": total,
        "slide_size": f"{deckkit.W_IN:.4f}x{deckkit.H_IN}",
        "font_config": theme.get("fonts", {}),
        "page_reports": page_reports,
        "build_warnings": warns,
    }
    # 构建 log 供 QA 链与停点2交付引用
    log_path = re.sub(r"\.pptx$", "", out_path) + ".build_log.json"
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=1)
    return summary


def main():
    ap = argparse.ArgumentParser(description="outline.md → deck.pptx")
    ap.add_argument("outline")
    ap.add_argument("-o", "--out")
    ap.add_argument("--theme")
    args = ap.parse_args()
    s = build(args.outline, args.out, args.theme)
    print(json.dumps({k: v for k, v in s.items() if k != "page_reports"},
                     ensure_ascii=False, indent=1))
    errs = [w for w in s["build_warnings"] if "失败" in w or "不存在" in w]
    hard = [r for rep in s["page_reports"] for r in rep["warnings"] if "失败" in r]
    return 1 if (errs or hard) else 0


if __name__ == "__main__":
    sys.exit(main())
