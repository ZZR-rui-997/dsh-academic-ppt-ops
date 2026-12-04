# -*- coding: utf-8 -*-
"""notes_box.py — 审阅面板批注（含框选引用）消费器 (F28, v1.0)

读 C:\\Users\\<user>\\.dsh\\sidebar-quote\\ppt-review\\latest\\deck-notes\\notes.json
（dsh-sidebar-quote 插件 save-ppt-notes 落盘），把每页 verdict / comment / box
整理成可供改稿使用的定位报告。

box 坐标系：审阅面板 zoom 大图上的归一化框 {page,x,y,w,h}（0-1，相对 PNG 左上角）。
qa_visual 渲染 PNG 为 1600x900（16:9），PPT 画布 13.333x7.5 in →
x_in = box.x * SLIDE_W_IN, y_in = box.y * SLIDE_H_IN（PNG 与画布等比，直接乘）。
"""
from __future__ import annotations

import io
import json
import os
import sys

try:
    from pptx import Presentation
    from pptx.util import Emu
except ImportError:  # pragma: no cover
    Presentation = None
    Emu = None

def _home_dir():
    """USERPROFILE → HOME → expanduser → LOCALAPPDATA 父目录 → cwd 上两级 逐级回落
    （沙箱进程可能剥掉全部 env，expanduser 会退化为字面 '~'）。"""
    for var in ("USERPROFILE", "HOME"):
        v = os.environ.get(var)
        if v and os.path.isdir(v):
            return v
    h = os.path.expanduser("~")
    if os.path.isdir(h) and h != "~":
        return h
    for var in ("LOCALAPPDATA", "APPDATA"):
        v = os.environ.get(var)
        if v:
            cand = os.path.dirname(v)
            if cand and os.path.isdir(cand):
                return cand
    for cand in (os.path.join(os.getcwd(), "..", ".."),):
        if cand and os.path.isdir(cand):
            return cand
    return os.getcwd()


REVIEW_ROOT = os.path.join(_home_dir(), ".dsh", "sidebar-quote", "ppt-review", "latest")
NOTES_PATH = os.path.join(REVIEW_ROOT, "deck-notes", "notes.json")
PNG_W, PNG_H = 1600, 900          # qa_visual 渲染分辨率
SLIDE_W_IN, SLIDE_H_IN = 13.3333, 7.5

VERDICT_LABELS = {
    "keep": "保持",
    "fix": "要改",
    "delete": "删",
    "question": "存疑",
}


def load_notes(path=None):
    """读 notes.json，返回 (pages_list, meta_dict)。缺失/损坏返回空。"""
    path = path or NOTES_PATH
    try:
        with io.open(path, "r", encoding="utf-8") as fh:
            data = json.load(fh)
    except (OSError, ValueError):
        return [], {}
    if not isinstance(data, dict):
        return [], {}
    pages = data.get("pages")
    if not isinstance(pages, list):
        return [], {k: v for k, v in data.items() if k != "pages"}
    return pages, {k: v for k, v in data.items() if k != "pages"}


def box_to_inches(box):
    """归一化 box → 画布英寸 (x, y, w, h)。None/格式错返回 None。"""
    try:
        x = float(box["x"]); y = float(box["y"])
        w = float(box["w"]); h = float(box["h"])
    except (TypeError, KeyError, ValueError):
        return None
    return (x * SLIDE_W_IN, y * SLIDE_H_IN, w * SLIDE_W_IN, h * SLIDE_H_IN)


def shape_overlap_ratio(shape, bx, by, bw, bh):
    """shape 与归一化框（英寸）的相交面积 / shape 面积。"""
    try:
        sx = shape.left / 914400.0
        sy = shape.top / 914400.0
        sw = shape.width / 914400.0
        sh = shape.height / 914400.0
    except (AttributeError, TypeError):
        return 0.0
    if not sw or not sh:
        return 0.0
    ix = max(0.0, min(sx + sw, bx + bw) - max(sx, bx))
    iy = max(0.0, min(sy + sh, by + bh) - max(sy, by))
    inter = ix * iy
    return inter / (sw * sh) if inter > 0 else 0.0


def iter_shapes(slide):
    """递归展平组合形状（group 内 shape 一并算）。"""
    for shp in slide.shapes:
        yield shp
        if shp.shape_type == 6:  # MSO_SHAPE_TYPE.GROUP
            try:
                for sub in shp.shapes:
                    yield sub
            except (AttributeError, ValueError):
                pass


def shape_text_preview(shape, limit=40):
    try:
        t = shape.text_frame.text.replace("\n", " ").strip()
    except (AttributeError, ValueError):
        return ""
    return t[:limit] + ("…" if len(t) > limit else "")


def locate_box(deck_path, page, box):
    """在 deck 第 page 页找与 box 相交最大的 shape。
    返回 {shape_id, name, role, text_preview, overlap, box_in, top_candidates}。"""
    if Presentation is None:
        raise RuntimeError("python-pptx 不可用（请用 runtime python）")
    prs = Presentation(deck_path)
    idx = int(page) - 1
    if idx < 0 or idx >= len(prs.slides):
        return None
    slide = prs.slides[idx]
    inch = box_to_inches(box)
    if not inch:
        return None
    bx, by, bw, bh = inch
    scored = []
    for shp in iter_shapes(slide):
        r = shape_overlap_ratio(shp, bx, by, bw, bh)
        if r > 0:
            scored.append((r, shp))
    scored.sort(key=lambda t: t[0], reverse=True)
    top = []
    for r, shp in scored[:3]:
        top.append({
            "shape_id": shp.shape_id,
            "name": shp.name,
            "text_preview": shape_text_preview(shp),
            "overlap": round(r, 4),
        })
    if not scored:
        return {"page": page, "box_in": [round(v, 3) for v in (bx, by, bw, bh)],
                "matched": None, "top_candidates": [], "note": "框内没有形状"}
    r0, s0 = scored[0]
    return {
        "page": page,
        "box_norm": box,
        "box_in": [round(v, 3) for v in (bx, by, bw, bh)],
        "matched": {
            "shape_id": s0.shape_id,
            "name": s0.name,
            "text_preview": shape_text_preview(s0),
            "overlap": round(r0, 4),
        },
        "top_candidates": top,
    }


def consume_notes(deck_path, notes_path=None):
    """主入口：notes.json → 逐页整理 verdict/comment/box，box 做 shape 定位。
    返回 dict（可 json.dumps 落报告）。"""
    pages, meta = load_notes(notes_path)
    report = {
        "deck": deck_path,
        "notes": notes_path or NOTES_PATH,
        "saved_at": meta.get("savedAt"),
        "total": 0,
        "pages": [],
        "boxes": [],
        "warnings": [],
    }
    for item in pages:
        if not isinstance(item, dict):
            continue
        try:
            pg = int(item.get("page", 0))
        except (TypeError, ValueError):
            continue
        verdict = item.get("verdict")
        comment = item.get("comment") or ""
        box = item.get("box")
        entry = {"page": pg, "verdict": verdict, "verdict_label": VERDICT_LABELS.get(verdict, verdict or "")}
        if comment:
            entry["comment"] = comment
        if verdict or comment:
            report["pages"].append(entry)
        if isinstance(box, dict):
            loc = None
            try:
                loc = locate_box(deck_path, pg, box)
            except Exception as exc:  # deck 缺失/页号越界等
                report["warnings"].append("p%d box 定位失败: %s" % (pg, exc))
            entry["box"] = box
            if loc:
                report["boxes"].append(loc)
        report["total"] += 1
    return report


def format_report(report):
    """人读文本版（控制台/回复用）。"""
    out = []
    out.append("批注 %d 条" % report["total"])
    for pg in report["pages"]:
        line = "p%d [%s]" % (pg["page"], pg.get("verdict_label") or "无判定")
        if pg.get("comment"):
            line += " " + pg["comment"]
        if pg.get("box"):
            b = pg["box"]
            line += "  ▢(%.2f,%.2f %.2fx%.2f)" % (b.get("x", 0), b.get("y", 0), b.get("w", 0), b.get("h", 0))
        out.append(line)
    for bx in report["boxes"]:
        m = bx.get("matched")
        if not m:
            out.append("p%d 框选: %s" % (bx["page"], bx.get("note", "无匹配")))
            continue
        out.append(
            "p%d 框选 → shape_id=%s %s overlap=%.0f%% %s"
            % (bx["page"], m["shape_id"], m["name"], m["overlap"] * 100,
               ("「%s」" % m["text_preview"]) if m["text_preview"] else "")
        )
        for c in bx.get("top_candidates", [])[1:3]:
            out.append("    候选: shape_id=%s %s overlap=%.0f%% %s"
                       % (c["shape_id"], c["name"], c["overlap"] * 100, c["text_preview"]))
    for w in report["warnings"]:
        out.append("警告: " + w)
    return "\n".join(out)


def main(argv):
    import argparse
    ap = argparse.ArgumentParser(description="消费审阅面板批注（verdict/comment/box）")
    ap.add_argument("deck", help="deck pptx 路径")
    ap.add_argument("--notes", default=None, help="notes.json 路径（默认 ~/.dsh/.../latest/deck-notes/notes.json）")
    ap.add_argument("--json", action="store_true", help="输出 JSON 而非人读文本")
    ap.add_argument("--out", default=None, help="报告落盘路径")
    a = ap.parse_args(argv)
    rep = consume_notes(a.deck, a.notes)
    if a.out:
        with io.open(a.out, "w", encoding="utf-8") as fh:
            json.dump(rep, fh, ensure_ascii=False, indent=2)
    if a.json:
        print(json.dumps(rep, ensure_ascii=False, indent=2))
    else:
        sys.stdout.buffer.write(format_report(rep).encode("utf-8", "replace"))
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
