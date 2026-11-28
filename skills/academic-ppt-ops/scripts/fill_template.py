# -*- coding: utf-8 -*-
"""fill_template — F9 槽位填充（edits.json 显式地址替换）。

输入：底版 .pptx + edits.json（显式地址数组）→ 输出新 .pptx。
edits.json 格式（Gorden 铁律：显式地址，声明式，无猜测）：
  {"edits": [
     {"slide": 1, "shape_id": 2, "op": "replace_text", "value": "新标题"},
     {"slide": 2, "shape_id": 5, "op": "set_table_cell",
      "row": 1, "col": 2, "value": "0.85"},
     {"slide": 3, "shape_id": 4, "op": "delete_shape"},
     {"slide": 4, "shape_id": 3, "op": "set_notes", "value": "讲稿……"}
   ]}

安全铁律：
  - shape_id 必须存在且 editable=true（index_template.py 登记）；
    不可编辑（图片/装饰）→ 拒绝该条 edit 并继续其余（fail-soft）。
  - replace_text 保留原 run 格式：只改第一个 run 的 text，其余 run 清空——
    原字体字号颜色不动（对齐 anthropics skill 的 run.text 赋值保格式铁律）。
  - 角色缺失不强造：模板没有对应页就别写这条 edit（fail-soft 提示）。
  - set_table_cell 定位 (row,col) 从 0 计，含表头行。

用法：
  python fill_template.py base.pptx edits.json -o filled.pptx
"""
import argparse
import copy
import io
import json
import sys

from pptx import Presentation


def _find_shape(slide, shape_id):
    for sh in slide.shapes:
        if sh.shape_id == shape_id:
            return sh
    return None


def _is_editable(sh):
    if sh is None:
        return False, "shape 不存在"
    t = str(sh.shape_type).split(" ")[0] if sh.shape_type is not None else ""
    if t in ("PICTURE", "FREEFORM", "LINE"):
        return False, f"装饰元素（{t}）不可编辑"
    if t == "GROUP":
        return False, "组合形状不支持直接编辑"
    return True, ""


def _replace_text_keep_format(tf, new_text):
    """改第一个 run 文本、清空其余 run——保住原格式。多行用 \\n。"""
    lines = str(new_text).split("\n")
    p0 = tf.paragraphs[0]
    if not p0.runs:
        p0.text = lines[0]
    else:
        p0.runs[0].text = lines[0]
        for r in p0.runs[1:]:
            r.text = ""
    # 删除其余段落，或把剩余行追加为新段落（复制第一段格式）
    txBody = tf._txBody
    from pptx.oxml.ns import qn
    paras = txBody.findall(qn("a:p"))
    # 清掉第一段之外的所有段落
    for p in paras[1:]:
        txBody.remove(p)
    # 追加剩余行
    for line in lines[1:]:
        new_p = copy.deepcopy(paras[0])
        txBody.append(new_p)
        # 追加段落的 runs 已复制，改文本：首个 run 留格式
        rs = new_p.findall(qn("a:r"))
        if rs:
            # 清空该段所有 run 文本后设置第一个
            t0 = rs[0].find(qn("a:t"))
            if t0 is not None:
                t0.text = line
            for r in rs[1:]:
                t = r.find(qn("a:t"))
                if t is not None:
                    t.text = ""


def apply_edits(prs, edits):
    """就地应用 edits，返回 (applied, skipped) 清单。"""
    applied, skipped = [], []
    n_slides = len(prs.slides._sldIdLst)
    for e in edits:
        no = e.get("slide")
        sid = e.get("shape_id")
        op = e.get("op")
        try:
            slide = prs.slides[no - 1]
        except Exception:
            skipped.append({**e, "reason": f"slide {no} 不存在（共 {n_slides} 页）"})
            continue
        sh = _find_shape(slide, sid)
        ok, why = _is_editable(sh)
        if not ok:
            skipped.append({**e, "reason": why})
            continue
        if op == "replace_text":
            if not sh.has_text_frame:
                skipped.append({**e, "reason": "shape 无文本框"})
                continue
            _replace_text_keep_format(sh.text_frame, e.get("value", ""))
            applied.append(e)
        elif op == "set_table_cell":
            if not sh.has_table:
                skipped.append({**e, "reason": "shape 不是表格"})
                continue
            r, c = int(e["row"]), int(e["col"])
            cell = sh.table.cell(r, c)
            _replace_text_keep_format(cell.text_frame, e.get("value", ""))
            applied.append(e)
        elif op == "delete_shape":
            sh._element.getparent().remove(sh._element)
            applied.append(e)
        elif op == "set_notes":
            slide.notes_slide.notes_text_frame.text = str(e.get("value", ""))
            applied.append(e)
        else:
            skipped.append({**e, "reason": f"未知 op: {op}"})
    return applied, skipped


def main(argv=None):
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8",
                                  errors="replace")
    ap = argparse.ArgumentParser(description="槽位填充")
    ap.add_argument("base", help="底版 .pptx")
    ap.add_argument("edits", help="edits.json 路径")
    ap.add_argument("-o", "--out", required=True, help="输出 .pptx")
    args = ap.parse_args(argv)
    prs = Presentation(args.base)
    spec = json.load(io.open(args.edits, encoding="utf-8"))
    edits = spec["edits"] if isinstance(spec, dict) else spec
    applied, skipped = apply_edits(prs, edits)
    prs.save(args.out)
    print(f"applied={len(applied)} skipped={len(skipped)} → {args.out}")
    for s in skipped:
        print(f"  SKIP p{s.get('slide')}#{s.get('shape_id')} {s.get('op')}: {s.get('reason')}")


if __name__ == "__main__":
    main()
