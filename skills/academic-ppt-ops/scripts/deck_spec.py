# -*- coding: utf-8 -*-
"""deck_spec — JSON deck 数据驱动原语（F27，v1.3）。

借鉴 harness-anything/dsh-ppt 的「JSON 数据驱动建 deck」思想，落地到本 skill
已有的 31 页型渲染管线：agent 或外部工具生成一份 deck spec（JSON），不写
outline.md 也能走 build→QA→渲染→审阅面板的同一条链路。

spec 格式（.json / .deck.json）：
  {
    "meta": {"scenario": "groupmeeting", "title": "...", "theme": "academic_blue",
             "minutes": 12, "page_budget": {"total": 12, "backup": 3},
             "animation": "fade", "presenter": "...", "advisor": "...", "date": "..."},
    "slides": [
      {"type": "cover", "fields": {"title": "...", "subtitle": "..."},
       "notes": "讲稿备注（可省，缺省补骨架占位）"},
      ...
    ]
  }

与 outline 的关系：deck_spec.parse 把 outline 解析结果（{meta,pages,warnings}）
规整成 spec 形态；deck_spec.to_outline_meta 反向只搬运 meta 字段。渲染、QA、
审阅面板约定完全复用，不另起第二条管线。

用法：
  python build_deck.py spec.deck.json -o out/deck.pptx     # 扩展名判定
  python deck_spec.py validate <spec.json>                  # 只校验
  python deck_spec.py from-outline <outline.md>             # outline → spec
"""
import io
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from outline_parser import KNOWN_PAGE_TYPES, parse_outline

# spec 里允许的顶层 meta 键（白名单，未知键告警不阻断）
META_KEYS = {
    "scenario", "title", "presenter", "advisor", "date", "theme",
    "minutes", "page_budget", "animation", "scenario_label",
    "institution", "major", "student_id",
}

# 每页允许的结构键
PAGE_KEYS = {"type", "fields", "notes"}

# 页型 → 最小字段要求（缺了必告警；渲染器自己还会再报一次缺字段）
MIN_FIELDS = {
    "cover": ("title",),
    "toc": ("items",),
    "section": ("title",),
    "bullets": ("bullets",),
    "two_col": ("left", "right"),
    "table_page": ("table",),
    "image_page": ("image",),
    "result_media": ("image",),
    "result_chart": ("chart",),
    "statement": ("text",),
    "quote": ("text",),
    "overview": ("bullets",),
    "method": ("points",),
    "setup": ("points",),
    "result_image": ("image",),
}


def parse_spec(data, source="<spec>"):
    """校验并规整一份 spec dict → {'meta','pages','warnings'}（与 outline_parser 同构）。

    只做结构与字段级校验（提示级，不阻断构建）；页型合法性交给 validate。
    """
    warns = []
    if not isinstance(data, dict):
        raise ValueError(f"{source}: spec 顶层必须是对象")
    meta = data.get("meta") or {}
    slides = data.get("slides")
    if not isinstance(slides, list) or not slides:
        raise ValueError(f"{source}: spec.slides 必须是非空数组")
    for k in meta:
        if k not in META_KEYS:
            warns.append(f"meta 未知键 {k!r}（忽略或拼写有误）")

    pages = []
    for n, sl in enumerate(slides, 1):
        if not isinstance(sl, dict):
            warns.append(f"slide {n} 不是对象，已跳过")
            continue
        ptype = str(sl.get("type", "")).strip()
        if not ptype:
            warns.append(f"slide {n} 缺 type，已跳过")
            continue
        unknown = [k for k in sl if k not in PAGE_KEYS]
        if unknown:
            warns.append(f"slide {n}（{ptype}）未知键 {unknown}，仅识别 {sorted(PAGE_KEYS)}")
        fields = sl.get("fields") or {}
        if not isinstance(fields, dict):
            warns.append(f"slide {n}（{ptype}）fields 必须是对象，已按空处理")
            fields = {}
        for need in MIN_FIELDS.get(ptype, ()):
            if need not in fields:
                warns.append(f"slide {n}（{ptype}）缺最小字段 {need!r}")
        pages.append({
            "type": ptype,
            "fields": fields,
            "notes": str(sl.get("notes") or ""),
            "lineno": n,          # spec 没有行号，用 slide 序号
        })
    return {"meta": meta, "pages": pages, "warnings": warns}


def validate(pages):
    """页型合法性（提示级）。与 outline_parser.validate_pages 同判据。"""
    problems = []
    for n, pg in enumerate(pages, 1):
        if pg["type"] not in KNOWN_PAGE_TYPES:
            problems.append(f"第 {n} 页页型未知: {pg['type']} → 将按 bullets 版式降级渲染")
    return problems


def load_spec(path):
    """读 spec 文件（.json/.deck.json）→ parse_spec 结果。"""
    with io.open(path, encoding="utf-8") as f:
        data = json.load(f)
    return parse_spec(data, source=os.path.basename(path))


def parse(path):
    """入口：按扩展名/内容判 spec 还是 outline，返回 {'meta','pages','warnings','kind'}。

    kind: 'spec' | 'outline'——build_deck 据此走同一条渲染管线。
    """
    p = str(path)
    if p.lower().endswith((".json", ".deck.json")):
        r = load_spec(p)
        r["kind"] = "spec"
        return r
    # 扩展名不明时嗅探：JSON 对象带 meta+slides 即 spec
    try:
        with io.open(p, encoding="utf-8") as f:
            head = f.read(4096).lstrip()
        if head.startswith("{"):
            data = json.loads(io.open(p, encoding="utf-8").read())
            if isinstance(data, dict) and isinstance(data.get("slides"), list):
                r = load_spec(p)
                r["kind"] = "spec"
                return r
    except (ValueError, OSError):
        pass
    r = parse_outline(p)
    r["kind"] = "outline"
    return r


def from_outline(outline_path):
    """outline.md → spec dict（往返/diff 友好；不写盘）。"""
    parsed = parse_outline(outline_path)
    return {"meta": parsed["meta"], "slides": [
        {"type": pg["type"], "fields": pg.get("fields", {}),
         "notes": pg.get("notes", "")} for pg in parsed["pages"]],
    }


def dump_spec(spec, out_path):
    """spec dict → JSON 文件（from_outline 的落盘伴手）。"""
    d = os.path.dirname(os.path.abspath(out_path))
    if d:
        os.makedirs(d, exist_ok=True)
    with io.open(out_path, "w", encoding="utf-8") as f:
        json.dump(spec, f, ensure_ascii=False, indent=1)
    return os.path.abspath(out_path)


def main():
    import argparse
    ap = argparse.ArgumentParser(description="deck spec 工具：validate / from-outline")
    ap.add_argument("op", choices=["validate", "from-outline"])
    ap.add_argument("path")
    ap.add_argument("-o", "--out")
    args = ap.parse_args()
    if args.op == "validate":
        if str(args.path).lower().endswith((".json", ".deck.json")):
            r = load_spec(args.path)
        else:
            r = parse_outline(args.path)
            r["pages"] = r["pages"]
        problems = validate(r["pages"])
        out = {"ok": not problems, "slides": len(r["pages"]),
               "warnings": r.get("warnings", []), "problems": problems}
        print(json.dumps(out, ensure_ascii=False, indent=1))
        return 0 if out["ok"] else 2
    spec = from_outline(args.path)
    out = dump_spec(spec, args.out or re.sub(r"\.md$", ".deck.json", args.path))
    print(json.dumps({"ok": True, "path": out, "slides": len(spec["slides"])},
                     ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
