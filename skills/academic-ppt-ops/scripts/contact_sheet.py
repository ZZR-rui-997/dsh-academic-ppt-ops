# -*- coding: utf-8 -*-
"""contact_sheet — 把逐页 PNG 拼成一张总览图（QA③ 目检辅助）。

用法：python contact_sheet.py <slides_dir> [-o out.png] [--cols 3] [--cell WxH]
把 slides_dir 里的 slideNN.png 按页码排序拼成网格，每格左上角标页码。
只依赖 Pillow。
"""
import argparse
import glob
import os
import re
import sys

from PIL import Image, ImageDraw, ImageFont

_FONT_CANDIDATES = ["C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf"]


def _font(size):
    for p in _FONT_CANDIDATES:
        if os.path.isfile(p):
            try:
                return ImageFont.truetype(p, size)
            except Exception:
                continue
    return ImageFont.load_default()


def build_sheet(slides_dir, out_path=None, cols=3, cell=(640, 360)):
    files = glob.glob(os.path.join(slides_dir, "slide*.png"))
    def _no(fp):
        m = re.search(r"slide(\d+)\.png$", os.path.basename(fp))
        return int(m.group(1)) if m else 999
    files.sort(key=_no)
    if not files:
        raise SystemExit(f"no slide*.png in {slides_dir}")

    label_h = 34
    cw, ch = cell
    rows = (len(files) + cols - 1) // cols
    W = cols * (cw + 12) + 12
    H = rows * (ch + label_h + 12) + 12
    sheet = Image.new("RGB", (W, H), "#F2F2F2")
    draw = ImageDraw.Draw(sheet)
    font = _font(22)

    for idx, fp in enumerate(files):
        r, c = divmod(idx, cols)
        x = 12 + c * (cw + 12)
        y = 12 + r * (ch + label_h + 12)
        try:
            img = Image.open(fp).convert("RGB")
            img.thumbnail((cw, ch), Image.LANCZOS)
            # 居中贴
            ox = x + (cw - img.width) // 2
            oy = y + label_h + (ch - img.height) // 2
            sheet.paste(img, (ox, oy))
        except Exception as e:
            draw.text((x + 8, y + label_h + 8), f"READ FAIL: {e}", fill="#B00", font=font)
        draw.rectangle([x, y, x + cw, y + label_h + ch], outline="#999", width=1)
        draw.text((x + 8, y + 4), f"p{_no(fp)}  {os.path.basename(fp)}",
                  fill="#1F4E79", font=font)

    out_path = out_path or os.path.join(slides_dir, "contact_sheet.png")
    sheet.save(out_path)
    return out_path, len(files)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("slides_dir")
    ap.add_argument("-o", "--out")
    ap.add_argument("--cols", type=int, default=3)
    args = ap.parse_args()
    path, n = build_sheet(args.slides_dir, args.out, args.cols)
    print(f"contact sheet: {path} ({n} slides)")


if __name__ == "__main__":
    main()
