# -*- coding: utf-8 -*-
"""index_template — F9 用户模板槽位扫描。

把任意 .pptx 模板变成「可填」的槽位清单：
  python index_template.py template.pptx -o slots.json [--render-labels]

产出 slots.json（Gorden detail.json 思路）：
  - 每页每 shape：id/名称/类型/位置尺寸/现文本/是否占位符/可编辑性
  - 母版与版式层只登记「版式名清单」（用户选页用），不产槽位——
    装饰在母版层，编辑发生在 slide 层。
  - editable 判定：文本框/表格/图表=可编辑；图片/纯形状装饰=不可编辑
    （fill_template 的铁律：editable:false 一律不动）。

配套：fill_template.py 按 edits.json 显式地址填充；
      qa_layout.py --baseline slots 对应的模板基线防误报。
"""
import argparse
import io
import json
import sys

from pptx import Presentation
from pptx.util import Emu

# 允许填充操作的 shape 类型（python-pptx MSO_SHAPE_TYPE 枚举值）
EDITABLE_TYPES = {"TEXT_BOX", "PLACEHOLDER", "TABLE", "CHART", "AUTO_SHAPE",
                  "OLE_CONTROL_OBJECT"}
DECOR_TYPES = {"PICTURE", "FREEFORM", "LINE", "GROUP"}


def _in(v):
    try:
        return round(Emu(int(v)).inches, 2)
    except Exception:
        return None


def _shape_entry(sh, page_no):
    t = str(sh.shape_type).split(" ")[0] if sh.shape_type is not None else "UNKNOWN"
    entry = {
        "shape_id": sh.shape_id,
        "name": sh.name,
        "type": t,
        "page": page_no,
        "x_in": _in(sh.left), "y_in": _in(sh.top),
        "w_in": _in(sh.width), "h_in": _in(sh.height),
    }
    editable = t in EDITABLE_TYPES
    entry["editable"] = editable
    # 占位符额外登记占位类型（title/body/... → 猜槽位角色）
    if sh.is_placeholder:
        phf = sh.placeholder_format
        entry["placeholder"] = {"idx": phf.idx,
                                "type": str(phf.type).split(" ")[0]}
    # 现文本（截断 60 字，供人工映射参考）
    if sh.has_text_frame:
        txt = sh.text_frame.text.strip().replace("\n", " | ")
        entry["text_preview"] = txt[:60] or None
    if sh.has_table:
        tb = sh.table
        entry["table"] = {"rows": len(tb.rows), "cols": len(tb.columns)}
    return entry


def index_template(template_path, out_path=None):
    prs = Presentation(template_path)
    master_layouts = []
    for mi, m in enumerate(prs.slide_masters):
        for lay in m.slide_layouts:
            master_layouts.append({"master": mi, "layout": lay.name})
    slides = []
    for si, slide in enumerate(prs.slides, 1):
        shapes = [_shape_entry(sh, si) for sh in slide.shapes]
        editable_cnt = sum(1 for s in shapes if s["editable"])
        slides.append({
            "page": si,
            "layout": slide.slide_layout.name,
            "shape_count": len(shapes),
            "editable_count": editable_cnt,
            "shapes": shapes,
        })
    result = {
        "template": template_path,
        "slide_size_in": [_in(prs.slide_width), _in(prs.slide_height)],
        "masters_layouts": master_layouts,
        "slides": slides,
        "usage": (
            "fill_template.py 用显式地址编辑："
            '[{"slide":N,"shape_id":M,"op":"replace_text","value":"..."}] '
            "editable=false 的 shape 不允许出现在 edits 里"
        ),
    }
    if out_path:
        with io.open(out_path, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=1)
    return result


def summarize(result, max_rows=40):
    """人读摘要：每页一行 + 可编辑槽位表。"""
    lines = [f"模板：{result['template']}  画布 {result['slide_size_in']} in",
             f"版式库：{len(result['masters_layouts'])} 个 / 页数 {len(result['slides'])}"]
    for s in result["slides"]:
        lines.append(f"  p{s['page']:>2} [{s['layout']}] shapes={s['shape_count']} "
                     f"可编辑={s['editable_count']}")
    n = 0
    for s in result["slides"]:
        for sh in s["shapes"]:
            if sh["editable"] and n < max_rows:
                prev = sh.get("text_preview") or ""
                lines.append(f"    p{s['page']}#{sh['shape_id']} {sh['type']}"
                             f"{'[PH:'+sh['placeholder']['type']+']' if sh.get('placeholder') else ''}"
                             f" «{prev}»")
                n += 1
    if n >= max_rows:
        lines.append("    …（截断，完整看 slots.json）")
    return "\n".join(lines)


def main(argv=None):
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8",
                                  errors="replace")
    ap = argparse.ArgumentParser(description="模板槽位扫描")
    ap.add_argument("template", help="模板 .pptx 路径")
    ap.add_argument("-o", "--out", help="slots.json 输出路径")
    args = ap.parse_args(argv)
    r = index_template(args.template, args.out)
    print(summarize(r))
    if args.out:
        print(f"→ {args.out}")


if __name__ == "__main__":
    main()
