# -*- coding: utf-8 -*-
"""data_feed — F18 数据文件直读出图：xlsx/csv → chart 字段（result_chart 页）。

从 outline 的 chart 字段里引用 data 文件：
    chart:
      data: relative/or/abs/path.xlsx     # 或 .csv
      sheet: Sheet1                        # xlsx 可选，默认第一个
      x_col: category                      # 可选：类目列名（csv/xlsx 均支持）
      y_series: [series_a, series_b]       # 可选：数值列名列表（默认全部数值列）
      type: column                         # 覆盖默认（默认 column）
      y_axis: ...  source: ...             # 其余字段与手写一致

build_deck 渲染 result_chart 前调用 resolve_chart() 把 data 文件展开为
categories + series 原生字段。依赖 pandas（可选，仅数据直读路径需要）。

CLI 单测：python data_feed.py <file.xlsx> [--sheet S] [--x-col C] [--y-series a,b]
"""
import io
import os
import sys

import pandas as pd


def _num(v):
    """数值容错：'—'/空/非数值 → None（与 charts_native 断点口径一致）。"""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return None if pd.isna(v) else float(v)
    s = str(v).strip()
    if not s or s in {"—", "-", "–", "nan", "NaN", "None"}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def resolve_chart(chart, base_dir=None):
    """把 chart dict 中的 data 引用展开为 categories/series。返回 (chart, warnings)。"""
    warns = []
    data_path = chart.get("data")
    if not data_path:
        return chart, warns
    if base_dir and not os.path.isabs(data_path):
        data_path = os.path.join(base_dir, data_path)
    if not os.path.isfile(data_path):
        warns.append(f"data 文件不存在: {data_path}")
        return chart, warns

    ext = os.path.splitext(data_path)[1].lower()
    try:
        if ext in (".xlsx", ".xlsm"):
            df = pd.read_excel(data_path, sheet_name=chart.get("sheet") or 0)
        elif ext == ".csv":
            for enc in ("utf-8-sig", "utf-8", "gbk"):
                try:
                    df = pd.read_csv(data_path, encoding=enc)
                    break
                except UnicodeDecodeError:
                    continue
            else:
                warns.append(f"csv 编码无法识别: {data_path}")
                return chart, warns
        else:
            warns.append(f"不支持的 data 类型 {ext}（支持 xlsx/csv）")
            return chart, warns
    except Exception as e:
        warns.append(f"data 读取失败 {data_path}: {e}")
        return chart, warns

    df.columns = [str(c).strip() for c in df.columns]
    x_col = chart.get("x_col")
    y_cols = chart.get("y_series") or []

    if x_col and x_col in df.columns:
        categories = [str(v) for v in df[x_col].tolist()]
    else:
        # 无 x_col：索引作类目
        categories = [str(i + 1) for i in range(len(df))]

    if y_cols:
        missing = [c for c in y_cols if str(c) not in df.columns]
        if missing:
            warns.append(f"y_series 列不存在: {missing}（可用列 {list(df.columns)}）")
        y_cols = [str(c) for c in y_cols if str(c) in df.columns]
    else:
        y_cols = [c for c in df.columns if c != x_col
                  and pd.api.types.is_numeric_dtype(df[c])]
        if not y_cols:
            warns.append("无数值列可作 series（可用列 " + str(list(df.columns)) + "）")
            return chart, warns

    series = []
    for c in y_cols:
        values = [_num(v) for v in df[c].tolist()]
        nn = sum(1 for v in values if v is not None)
        if nn == 0:
            warns.append(f"列 {c} 全部非数值，跳过")
            continue
        if nn < len(values):
            warns.append(f"列 {c} 含 {len(values) - nn} 个非数值点（按断点处理）")
        series.append({"name": str(c), "values": values})

    if series:
        chart = dict(chart)
        chart["categories"] = categories
        chart["series"] = series
        chart.setdefault("type", "column")
        # data 引用转为溯源说明
        if not chart.get("source"):
            chart["source"] = f"数据源：{os.path.basename(data_path)}"
    return chart, warns


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    import argparse, json
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("--sheet")
    ap.add_argument("--x-col")
    ap.add_argument("--y-series", help="逗号分隔列名")
    args = ap.parse_args()
    chart = {"data": args.file}
    if args.sheet:
        chart["sheet"] = args.sheet
    if args.x_col:
        chart["x_col"] = args.x_col
    if args.y_series:
        chart["y_series"] = args.y_series.split(",")
    chart, warns = resolve_chart(chart)
    out = dict(chart)
    print(json.dumps({"chart": out, "warnings": warns}, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
