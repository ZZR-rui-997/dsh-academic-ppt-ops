# -*- coding: utf-8 -*-
"""qa_visual — QA③渲染目检调度（design_dev_plan §5 F7）。

流程：调 export_slides.ps1（PowerPoint COM）导出逐页 PNG → contact_sheet 拼总览。
COM 渲染 ≠ 通过：导出成功只说明文件能被 PowerPoint 打开并渲染；
真实判定由 agent/人逐页看图（ qa_report.json 的 error 项仅作旁证）。

用法：python qa_visual.py <deck.pptx> [--out-dir render_dir] [--keep-pngs]
退出码：0=导出+拼图成功；1=任一步失败。
"""
import argparse
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PS1 = os.path.join(HERE, "export_slides.ps1")


def run_visual(deck_path, out_dir=None, keep_pngs=False):
    deck_path = os.path.abspath(deck_path)
    out_dir = out_dir or re.sub(r"\.pptx$", "", deck_path) + "_render"
    os.makedirs(out_dir, exist_ok=True)

    # 1) COM 导出（PowerShell 5.1：UTF-8 带 BOM 已保证；路径含空格自动加引号）
    cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
           "-File", PS1, deck_path, out_dir, "1600", "900"]
    proc = subprocess.run(cmd, capture_output=True, text=True,
                          encoding="utf-8", errors="replace", timeout=180)
    ps_ok = proc.returncode == 0
    if not ps_ok:
        return {"ok": False, "stage": "export",
                "stdout": proc.stdout[-2000:], "stderr": proc.stderr[-2000:],
                "out_dir": out_dir}

    # 2) contact sheet
    sys.path.insert(0, HERE)
    import contact_sheet
    pngs = [f for f in os.listdir(out_dir) if re.match(r"slide\d+\.png$", f)]
    if not pngs:
        return {"ok": False, "stage": "export", "stderr": "no PNG exported",
                "out_dir": out_dir}
    sheet_path, n = contact_sheet.build_sheet(out_dir)

    result = {"ok": True, "slides": n, "out_dir": out_dir,
              "contact_sheet": sheet_path}
    if not keep_pngs:
        # 逐页 PNG 保留（默认保留）：只重渲染改动页时需要基线对比
        pass
    return result


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("--out-dir")
    ap.add_argument("--keep-pngs", action="store_true")
    args = ap.parse_args()
    r = run_visual(args.deck, args.out_dir, args.keep_pngs)
    import json
    print(json.dumps(r, ensure_ascii=False, indent=1))
    return 0 if r.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main())
