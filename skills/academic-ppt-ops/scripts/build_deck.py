# -*- coding: utf-8 -*-
"""build_deck — 主生成器（M1）：outline.md → deck.pptx。

用法：
  python build_deck.py <outline.md> [-o out.pptx] [--theme academic_blue]

流程（design_dev_plan §2.1）：
  parse_outline → 校验/补全 notes → 场景骨架检查 → 逐页 render_page → 保存
  构建即预览（F29）：逐页渲染后把进度事件增写 review-root 的 manifest.json，
  审阅面板轮询即可看到逐页出现（导出 PNG 前先看到「已生成第 N/共 M 页」）。
字体探测在 qa_layout/QA 阶段做，此处只记录主题与字体配置。
"""
import argparse
import io
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import deckkit
import layouts
import layouts_academic          # noqa: F401  注册表副作用导入
import notes as notes_mod
import deck_spec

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


# ---------------------------------------------------------------- F29 构建即预览
def _review_latest_dir():
    """审阅面板轮询位：~/.dsh/sidebar-quote/ppt-review/latest（不可判则 None）。
    沙箱进程可能剥掉全部 env，expanduser 退化为字面 '~'——逐级回落同 notes_box._home_dir。"""
    for var in ("USERPROFILE", "HOME"):
        v = os.environ.get(var)
        if v and os.path.isdir(v):
            return os.path.join(v, ".dsh", "sidebar-quote", "ppt-review", "latest")
    h = os.path.expanduser("~")
    if os.path.isdir(h) and h != "~":
        return os.path.join(h, ".dsh", "sidebar-quote", "ppt-review", "latest")
    for var in ("LOCALAPPDATA", "APPDATA"):
        v = os.environ.get(var)
        if v:
            cand = os.path.dirname(v)  # ...
            if os.path.isdir(cand):
                return os.path.join(cand, ".dsh", "sidebar-quote", "ppt-review", "latest")
    return None  # 预览镜像跳过，不阻塞构建


def _read_live(out_dir):
    """读增量 manifest（qa_visual --live 已建）；缺省给骨架。"""
    p = os.path.join(out_dir, "manifest.json")
    try:
        with io.open(p, encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return {"deck": "", "out_dir": out_dir, "slides": 0,
                "updated": "", "pages": []}


def _write_live(out_dir, m):
    """原子增量写 manifest（tmp+rename），构建期 PNG 未出，page 带 building 标记。"""
    try:
        tmp = os.path.join(out_dir, "manifest.json.tmp")
        with io.open(tmp, "w", encoding="utf-8") as fh:
            json.dump(m, fh, ensure_ascii=False, indent=1)
        os.replace(tmp, os.path.join(out_dir, "manifest.json"))
    except Exception:
        pass  # 预览是增强路径，写失败不阻塞构建


def _emit_log(out_dir, deck_name, msg):
    """F30：过程时间线——向 manifest.log 追加一条 {t,msg} 并镜像面板（≤60 条）。"""
    m = _read_live(out_dir)
    m["deck"] = deck_name
    m.setdefault("log", [])
    m["log"].append({"t": __import__("datetime").datetime.now().strftime("%H:%M:%S"),
                     "msg": str(msg)})
    m["log"] = m["log"][-60:]
    m["updated"] = __import__("datetime").datetime.now().isoformat(timespec="seconds")
    _write_live(out_dir, m)
    mirror = _review_latest_dir()
    if mirror:
        _write_live(mirror, dict(m))


def emit_live_progress(out_dir, deck_name, page_no, total, label):
    """每页渲染后调用：pages 追加该页 building 条目并镜像到审阅面板。"""
    m = _read_live(out_dir)
    m["deck"] = deck_name
    m["building"] = True
    m["slides"] = total
    m["updated"] = __import__("datetime").datetime.now().isoformat(timespec="seconds")
    pages = m.get("pages") or []
    entry = {"page": page_no, "png": None, "label": label,
             "building": True, "errors": [], "warnings": []}
    pages = [p for p in pages if int(p.get("page", 0)) != page_no or not p.get("building")]
    pages.append(entry)
    m["pages"] = pages
    _write_live(out_dir, m)
    mirror = _review_latest_dir()
    if mirror:
        m2 = dict(m)
        m2["pages"] = [dict(p) for p in pages]
        _write_live(mirror, m2)


def build(outline_path, out_path=None, theme_name=None):
    # F27：输入既可以是 outline.md 也可以是 deck spec（.json/.deck.json），
    # deck_spec.parse 统一规整成 {meta,pages,warnings}，渲染管线完全复用。
    parsed = deck_spec.parse(outline_path)
    meta = parsed["meta"]
    warns = list(parsed["warnings"])
    theme_name = theme_name or meta.get("theme") or "academic_blue"
    theme = deckkit.load_theme(theme_name)
    meta.setdefault("scenario_label",
                    SCENARIO_LABELS.get(str(meta.get("scenario", "")).lower(),
                                        meta.get("scenario", "")))

    type_problems = deck_spec.validate(parsed["pages"])
    warns.extend(type_problems)

    scenario = skeleton_check(meta, parsed["pages"], warns)
    filled = ensure_notes(parsed, meta)
    if filled:
        warns.append(f"{filled} 页缺备注 → 已用骨架提示语占位（交付前须补写）")
    resolve_data_charts(parsed, os.path.dirname(os.path.abspath(outline_path)), warns)

    if not out_path:
        out_path = re.sub(r"\.(md|json)$", "", outline_path, flags=re.I) + ".pptx"
    out_dir = re.sub(r"\.pptx$", "", out_path, flags=re.I) + "_render"
    os.makedirs(out_dir, exist_ok=True)
    deck_name = os.path.basename(out_path)

    # F30：新一轮构建——重置时间线（log/pages 清空，避免跨 run 累积顶掉 60 条上限）
    _reset = _read_live(out_dir)
    _reset["log"] = []
    _reset["pages"] = []
    _write_live(out_dir, _reset)
    _rmirror = _review_latest_dir()
    if _rmirror:
        _write_live(_rmirror, dict(_reset))
    _emit_log(out_dir, deck_name, "解析输入完成：{} 页 · theme={}".format(len(parsed["pages"]), theme_name or meta.get("theme") or "academic_blue"))

    prs = deckkit.new_deck(theme)
    total = len(parsed["pages"])
    page_reports = []
    for i, pg in enumerate(parsed["pages"], 1):
        ctx = {"meta": meta, "page_no": i, "total": total,
               "assets_dir": os.path.dirname(os.path.abspath(outline_path))}
        rep = layouts.render_page(prs, theme, pg, ctx)
        page_reports.append(rep)
        emit_live_progress(out_dir, deck_name, i, total,
                           str((pg.get("fields") or {}).get("title") or pg.get("type") or ""))

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)

    # F22 动画（v1.1）：meta.animation = fade | none（缺省 fade 统一淡入）
    anim_mode = str(meta.get("animation", "fade")).lower()
    if anim_mode == "fade":
        import animations
        animations.apply_fade_all(prs)

    prs.save(out_path)
    _emit_log(out_dir, deck_name, "PPTX 已保存（{n} 页）——进入渲染导出".format(n=total))

    # F29：构建收口——building 翻 False（PNG 仍待 qa_visual 导出）
    _live = _read_live(out_dir)
    if _live.get("pages"):
        _live["building"] = False
        _live["updated"] = __import__("datetime").datetime.now().isoformat(timespec="seconds")
        _live.setdefault("log", []).append({"t": __import__("datetime").datetime.now().strftime("%H:%M:%S"), "msg": "构建收口：等待逐页 PNG 导出"})
        _live["log"] = _live["log"][-60:]
        _write_live(out_dir, _live)
        _mirror = _review_latest_dir()
        if _mirror:
            _write_live(_mirror, dict(_live, pages=[dict(p) for p in _live["pages"]]))

    summary = {
        "outline": os.path.abspath(outline_path),
        "source_kind": parsed.get("kind", "outline"),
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
