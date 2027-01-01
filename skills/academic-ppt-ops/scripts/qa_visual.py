# -*- coding: utf-8 -*-
"""qa_visual — QA③渲染目检调度（design_dev_plan §5 F7）。

流程：调 export_slides.ps1（F33 双引擎：默认 -Engine auto，WPS KWPP 优先、PowerPoint COM 回退）导出逐页 PNG → contact_sheet 拼总览。
COM 渲染 ≠ 通过：导出成功只说明文件能被 PowerPoint 打开并渲染；
真实判定由 agent/人逐页看图（ qa_report.json 的 error 项仅作旁证）。

用法：python qa_visual.py <deck.pptx> [--out-dir render_dir] [--keep-pngs] [--no-live]
默认 --live：COM 导出阶段每页增量写盘（export_slides.ps1 -LiveManifest，F29），
构建中的 deck 也能在审阅面板逐页出现；--no-live 关闭（收口时单次原子写）。
退出码：0=导出+拼图成功；1=任一步失败。
"""
import argparse
import io
import json
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PS1 = os.path.join(HERE, "export_slides.ps1")


def _page_of(entry):
    """从 QA 条目文本里抠页号（如「p7 …」「slide 7 …」）；抠不到返回 0。"""
    m = re.search(r"p(\d+)", str(entry))
    return int(m.group(1)) if m else 0


def _qa_log(out_dir, deck, msg):
    """F30：渲染/QA 阶段过程时间线（追加 manifest.log，写失败不阻塞）。"""
    try:
        import build_deck
        build_deck._emit_log(out_dir, deck, msg)
    except Exception:
        pass
def _qa_log(out_dir, deck, msg):
    """F30：渲染/QA 阶段过程时间线（追加 manifest.log，写失败不阻塞）。
    先把面板 latest 既有 log（含构建期条目）播种进本 out_dir manifest，
    避免 _emit_log 镜像时把构建期条目从面板抹掉。"""
    try:
        import build_deck
        try:
            _latest = build_deck._review_latest_dir()
            if _latest:
                _mp = os.path.join(_latest, "manifest.json")
                with io.open(_mp, encoding="utf-8") as _fh:
                    _prev_log = (json.load(_fh).get("log") or [])
                _cur = build_deck._read_live(out_dir)
                _have = {(e.get("t"), e.get("msg")) for e in (_cur.get("log") or [])}
                _seed = [e for e in _prev_log if (e.get("t"), e.get("msg")) not in _have]
                if _seed:
                    _cur["log"] = (_seed + (_cur.get("log") or []))[-60:]
                    build_deck._write_live(out_dir, _cur)
        except Exception:
            pass
        build_deck._emit_log(out_dir, deck, msg)
    except Exception:
        pass


def run_visual(deck_path, out_dir=None, keep_pngs=False, live=True):
    deck_path = os.path.abspath(deck_path)
    out_dir = out_dir or re.sub(r"\.pptx$", "", deck_path) + "_render"
    os.makedirs(out_dir, exist_ok=True)
    # F30：把构建期时间线（latest 镜像）播种进本 out_dir manifest（一次）
    try:
        import build_deck as _bd30
        _latest30 = _bd30._review_latest_dir()
        if _latest30:
            _mp30 = os.path.join(_latest30, "manifest.json")
            with io.open(_mp30, encoding="utf-8") as _fh30:
                _prev30 = (json.load(_fh30).get("log") or [])
            _cur30 = _bd30._read_live(out_dir)
            _have30 = {(e.get("t"), e.get("msg")) for e in (_cur30.get("log") or [])}
            _seed30 = [e for e in _prev30 if (e.get("t"), e.get("msg")) not in _have30]
            if _seed30:
                _cur30["log"] = _seed30[-60:]  # 只保留构建期条目，丢弃旧 run 的导出历史
                _bd30._write_live(out_dir, _cur30)
    except Exception:
        pass

    # 1) COM 导出（PowerShell 5.1：UTF-8 带 BOM 已保证；路径含空格自动加引号）
    cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
           "-File", PS1, deck_path, out_dir, "1600", "900"]
    if live:
        cmd.append("-LiveManifest")  # F29：导出阶段每页增量写盘
    proc = subprocess.run(cmd, capture_output=True, text=True,
                          encoding="utf-8", errors="replace", timeout=180)
    ps_ok = proc.returncode == 0
    if not ps_ok:
        return {"ok": False, "stage": "export",
                "stdout": proc.stdout[-2000:], "stderr": proc.stderr[-2000:],
                "out_dir": out_dir}

    _qa_log(out_dir, os.path.basename(deck_path), "PNG 导出完成（{n} 页）——生成拼贴图".replace("{n}", str(len([f for f in os.listdir(out_dir) if re.match(r"slide\d+\.png$", f)]))))
    # 2) contact sheet
    sys.path.insert(0, HERE)
    import contact_sheet
    pngs = [f for f in os.listdir(out_dir) if re.match(r"slide\d+\.png$", f)]
    if not pngs:
        return {"ok": False, "stage": "export", "stderr": "no PNG exported",
                "out_dir": out_dir}
    sheet_path, n = contact_sheet.build_sheet(out_dir)

    # 3) manifest.json —— 审阅面板（sidebar-quote v1.0.14）轮询消费：
    #    每页 PNG 路径 + 页号 + QA 结论摘要，构建过程中逐张出现。
    manifest = {"deck": os.path.basename(deck_path), "out_dir": out_dir,
                "slides": n, "updated": __import__("datetime").datetime.now().isoformat(timespec="seconds"),
                "pages": []}
    qa_path = re.sub(r"\.pptx$", "", deck_path) + "_qa_report.json"
    qa_errors, qa_warnings = [], []
    if os.path.exists(qa_path):
        try:
            _qa = json.load(io.open(qa_path, encoding="utf-8"))
            qa_errors = _qa.get("qa_layout", {}).get("errors", []) or []
            qa_warnings = _qa.get("qa_layout", {}).get("warnings", []) or []
        except Exception:
            pass
    for f in sorted(pngs, key=lambda s: int(re.search(r"(\d+)", s).group(1))):
        no = int(re.search(r"(\d+)", f).group(1))
        manifest["pages"].append({
            "page": no,
            "png": os.path.join(out_dir, f),
            "errors": [e for e in qa_errors if _page_of(e) == no],
            "warnings": [w for w in qa_warnings if _page_of(w) == no],
        })
    # F30：收口态写回 out_dir manifest（building=False + 全程 log 合并，去重）
    manifest.setdefault("building", False)
    def _f30_latest_dir():
        _home = ""
        for _var in ("USERPROFILE", "HOME"):
            _v = os.environ.get(_var)
            if _v and os.path.isdir(_v):
                _home = _v
                break
        if not _home:
            _h = os.path.expanduser("~")
            _h = os.path.expanduser("~")
            if os.path.isdir(_h) and _h != "~":
                _home = _h
            else:
                for _var in ("LOCALAPPDATA", "APPDATA"):
                    _v = os.environ.get(_var)
                    if _v and os.path.isdir(os.path.dirname(_v)):
                        _home = os.path.dirname(_v)
                        break
        return os.path.join(_home, ".dsh", "sidebar-quote", "ppt-review", "latest")
    def _f30_collect_logs():
        _acc = []
        for _src in (os.path.join(out_dir, "manifest.json"),):
            try:
                with io.open(_src, encoding="utf-8") as _fh:
                    _acc.extend(json.load(_fh).get("log") or [])
            except Exception:
                pass
        _seen, _out = set(), []
        for _e in _acc:
            _k = (_e.get("t"), _e.get("msg"))
            if _k in _seen:
                continue
            _seen.add(_k)
            _out.append(_e)
        return _out
    _merge = _f30_collect_logs()
    _merge.append({"t": __import__("datetime").datetime.now().strftime("%H:%M:%S"), "msg": "全部完成：审阅面板已收口（" + str(n) + " 页 PNG 就绪）"})
    manifest["log"] = _merge[-60:]
    with io.open(os.path.join(out_dir, "manifest.json"), "w", encoding="utf-8") as fh:
        json.dump(manifest, fh, ensure_ascii=False, indent=1)

    # 双写到审阅面板轮询位（sidebar-quote v1.0.14）：写失败不阻塞 QA
    try:
        _home = ""
        for _var in ("USERPROFILE", "HOME"):
            _v = os.environ.get(_var)
            if _v and os.path.isdir(_v):
                _home = _v
                break
        if not _home:
            _h = os.path.expanduser("~")
            _h = os.path.expanduser("~")
            if os.path.isdir(_h) and _h != "~":
                _home = _h
            else:
                for _var in ("LOCALAPPDATA", "APPDATA"):
                    _v = os.environ.get(_var)
                    if _v and os.path.isdir(os.path.dirname(_v)):
                        _home = os.path.dirname(_v)
                        break
        _review_root = os.path.join(_home, ".dsh", "sidebar-quote", "ppt-review", "latest")
        os.makedirs(_review_root, exist_ok=True)
        _panel = dict(manifest)
        _panel["building"] = False
        _panel.setdefault("log", [])
        _panel["log"] = _panel["log"][-60:]
        _panel["pages"] = [dict(pg, png=os.path.abspath(pg["png"])) for pg in manifest["pages"]]
        with io.open(os.path.join(_review_root, "manifest.json"), "w", encoding="utf-8") as fh:
            json.dump(_panel, fh, ensure_ascii=False, indent=1)
    except Exception:
        pass

    result = {"ok": True, "slides": n, "out_dir": out_dir,
              "contact_sheet": sheet_path,
              "manifest": os.path.join(out_dir, "manifest.json")}
    if not keep_pngs:
        # 逐页 PNG 保留（默认保留）：只重渲染改动页时需要基线对比
        pass
    return result


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("--out-dir")
    ap.add_argument("--keep-pngs", action="store_true")
    ap.add_argument("--no-live", dest="no_live", action="store_true")
    args = ap.parse_args()
    r = run_visual(args.deck, args.out_dir, args.keep_pngs, live=not args.no_live)
    import json
    print(json.dumps(r, ensure_ascii=False, indent=1))
    return 0 if r.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main())
