# -*- coding: utf-8 -*-
"""parallel_pages — F26 多智能体逐页并行生成 + 独立盲审工作流。

背景（design_dev_plan §5.1 F26）：DSH 原生支持 subagent。逐页并行生成
（一页一 agent）+ 独立盲审（生成者≠审阅者，防谄媚）：
- 并行不增总 token（各页各写各的），盲审 +10-15% 增量但能拦截返工，净省；
- 墙钟约减半（页与页独立，无依赖）；
- ≤6 页不拆发（开销大于收益，直接单 agent 顺序做）。

本模块只提供「拆分/合并」的确定性部分（无 LLM 调用，纯文件操作）：
- split_outline：把 outline.md 按页切成 N 份子 outline（共享 front matter）；
- merge_results：把各 agent 产出的子 outline 合并回一份主 outline。
真正的「派发 agent / 收结果 / 盲审」由 SKILL.md 的工作流指令驱动（agent
用 subagent 工具跑），本模块保证文件层的原子性。

用法：
    python parallel_pages.py split <outline.md> --chunks 3 --dir out/_par
    python parallel_pages.py merge <out/_par> -o merged_outline.md
"""
import argparse
import io
import os
import re
import sys


def split_outline(outline_path, chunks=3, out_dir="out/_par"):
    """按页均匀切 N 份子 outline；front matter（--- 块）复制到每份。

    返回子文件路径列表（按页序）。每份头部带 marker 注释标明页码范围。
    """
    text = io.open(outline_path, "r", encoding="utf-8").read()
    m = re.match(r"\s*---\n(.*?)\n---\n", text, re.DOTALL)
    front = m.group(0) if m else ""
    body = text[m.end():] if m else text
    # ## page_type 分页
    pages = re.split(r"(?m)^(?=## )", body)
    pages = [p for p in pages if p.strip()]
    if not pages:
        raise SystemExit("outline 无 ## 分页")
    n = len(pages)
    if n <= 6:
        # ≤6 页不拆发（设计红线）：返回原文件本身
        return [outline_path], list(range(1, n + 1))

    chunks = max(1, min(chunks, n))
    per = (n + chunks - 1) // chunks
    os.makedirs(out_dir, exist_ok=True)
    paths, ranges = [], []
    for ci in range(chunks):
        lo, hi = ci * per, min((ci + 1) * per, n)
        if lo >= hi:
            break
        seg = "".join(pages[lo:hi])
        fp = os.path.join(out_dir, f"chunk_{ci + 1}_p{lo + 1}-{hi}.md")
        io.open(fp, "w", encoding="utf-8").write(
            f"<!-- chunk {ci + 1}: pages {lo + 1}-{hi} of {n} -->\n"
            + front + "\n" + seg)
        paths.append(fp)
        ranges.append((lo + 1, hi))
    return paths, ranges


def merge_results(par_dir, out_path):
    """合并 out/_par 下所有 chunk_*.md（按文件名里的页码范围排序）。

    去掉各 chunk 的 marker 注释行；front matter 只保留第一份的。
    """
    files = [f for f in os.listdir(par_dir)
             if re.match(r"chunk_\d+_p\d+-\d+\.md$", f)]
    if not files:
        raise SystemExit(f"{par_dir} 无 chunk_*.md")

    def _lo(fp):
        return int(re.search(r"_p(\d+)-", fp).group(1))

    files.sort(key=_lo)
    front, bodies = None, []
    for fp in files:
        text = io.open(os.path.join(par_dir, fp), "r", encoding="utf-8").read()
        text = re.sub(r"(?m)^<!-- chunk .*? -->\n", "", text)
        m = re.match(r"\s*---\n(.*?)\n---\n", text, re.DOTALL)
        if front is None:
            front = m.group(0) if m else ""
        body = text[m.end():] if m else text
        bodies.append(body.strip("\n"))
    io.open(out_path, "w", encoding="utf-8").write(
        front + "\n" + "\n".join(bodies) + "\n")
    return out_path, len(files)


def main():
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    sp = sub.add_parser("split")
    sp.add_argument("outline")
    sp.add_argument("--chunks", type=int, default=3)
    sp.add_argument("--dir", default="out/_par")
    mp = sub.add_parser("merge")
    mp.add_argument("par_dir")
    mp.add_argument("-o", "--out", default="merged_outline.md")
    args = ap.parse_args()
    if args.cmd == "split":
        paths, ranges = split_outline(args.outline, args.chunks, args.dir)
        for fp, (lo, hi) in zip(paths, ranges):
            print(f"{fp}  (pages {lo}-{hi})")
        if len(paths) == 1 and paths[0] == args.outline:
            print("≤6 页：不拆发，直接用原 outline")
    else:
        out, n = merge_results(args.par_dir, args.out)
        print(f"merged {n} chunks → {out}")


if __name__ == "__main__":
    sys.exit(main())
