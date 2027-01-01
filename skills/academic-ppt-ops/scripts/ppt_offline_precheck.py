#!/usr/bin/env python3
"""PPT offline Python/package precheck and CJK text-wrap guard (stdlib only).

Extracted/adapted from hugohe3/ppt-master @ 10418bdd618ac3258cf21e7986b2564490aec17e (v8.6.0, MIT
Copyright (c) 2025-2026 Hugo He) — see LICENSE-ppt-master.txt next to this file.
D-6 static-review scope:
- Preflight helpers adapted from scripts/preflight.py (active_python_path / format_cli_command /
  _parse_pep440_basic / _version_satisfies_min / _marker_matches).
- Line-start prohibition (kinsoku) set and cjk_orphan_length from scripts/text_measure.py;
  estimate_advance_em / wrap_cjk_text below are self-contained stdlib replacements that do not
  pull in upstream svg_to_pptx / font_resolver / project_specs closures.
- EXCLUDED: attribution_guard.py (self-attribution guard), network font download/embed, external
  calibration cache writes, subprocess fc-match/pip calls. Never installs anything.
"""

from __future__ import annotations
import argparse
import importlib
import importlib.metadata
import json
import os
import re
import sys
import unicodedata
from pathlib import Path

CLOSING_PUNCTUATION = frozenset(',.;:!?)]}、，。；：！？）》」』】”’،؛؟')
NO_LINE_START = CLOSING_PUNCTUATION | frozenset(
    'ぁぃぅぇぉっゃゅょゎゕゖァィゥェォッャュョヮヵヶㇰㇱㇲㇳㇴㇵㇶㇷㇸㇹㇺㇻㇼㇽㇾㇿ'
    'ー々ゝゞヽヾ・'
)

def active_python_path() -> str:
    """Return the active Python executable path without resolving venv symlinks."""
    return sys.executable or "python3"


def format_cli_command(argv: Sequence[str], *, platform: str | None = None) -> str:
    """Quote a runnable CLI command for the host shell (POSIX shlex, Windows list2cmdline)."""
    target_platform = platform if platform is not None else sys.platform
    if target_platform.startswith("win") or target_platform == "nt":
        return subprocess.list2cmdline(list(argv))
    return shlex.join(argv)


_PEP440_BASIC_RE = re.compile(
    r"^\s*"
    r"(?:(?P<epoch>\d+)!)?"
    r"(?P<release>\d+(?:\.\d+)*)"
    r"(?:[-_.]?(?P<pre_l>a|alpha|b|beta|c|rc|pre|preview)[-_.]?(?P<pre_n>\d+)?)?"
    r"(?:[-_.]?(?:post|rev|r)[-_.]?(?P<post_n>\d+))?"
    r"(?:[-_.]?dev[-_.]?(?P<dev_n>\d+))?"
    r"(?:\+[A-Za-z0-9._-]+)?"
    r"\s*$",
    re.IGNORECASE,
)
_PRE_RANK = {
    "a": 0, "alpha": 0,
    "b": 1, "beta": 1,
    "c": 2, "rc": 2, "pre": 2, "preview": 2,
}


def _parse_pep440_basic(raw: str) -> tuple[int, tuple[int, ...], int, int, int, int, int, int, int] | None:
    match = _PEP440_BASIC_RE.fullmatch(raw or "")
    if not match:
        return None
    epoch = int(match.group("epoch") or 0)
    release = tuple(int(part) for part in match.group("release").split("."))
    pre_l = (match.group("pre_l") or "").lower()
    pre_n = int(match.group("pre_n") or 0) if pre_l else 0
    has_post = match.group("post_n") is not None
    post_n = int(match.group("post_n") or 0)
    has_dev = match.group("dev_n") is not None
    dev_n = int(match.group("dev_n") or 0)
    if pre_l:
        stage = -1
        pre_rank = _PRE_RANK[pre_l]
    elif has_post:
        stage = 1
        pre_rank = 0
    elif has_dev:
        stage = -2
        pre_rank = 0
    else:
        stage = 0
        pre_rank = 0
    post_flag = 1 if has_post else 0
    dev_flag = -1 if has_dev else 0
    return (epoch, release, stage, pre_rank, pre_n, post_flag, post_n, dev_flag, dev_n)


def _version_satisfies_min(installed: str, minimum: str) -> bool | None:
    """Return True/False for PEP 440 comparison, or None if version cannot be verified."""
    try:
        from packaging.version import InvalidVersion, Version  # type: ignore

        try:
            return Version(installed) >= Version(minimum)
        except InvalidVersion:
            return None
    except ImportError:
        pass
    inst = _parse_pep440_basic(installed)
    req = _parse_pep440_basic(minimum)
    if inst is None or req is None:
        return None
    max_len = max(len(inst[1]), len(req[1]))
    inst_norm = (inst[0], inst[1] + (0,) * (max_len - len(inst[1])), *inst[2:])
    req_norm = (req[0], req[1] + (0,) * (max_len - len(req[1])), *req[2:])
    return inst_norm >= req_norm


def _marker_matches(marker: str, py_ver: tuple[int, int]) -> bool:
    text = marker.strip()
    if not text:
        return True
    match = re.fullmatch(
        r'python_version\s*(>=|<=|>|<|==|!=)\s*["\'](\d+(?:\.\d+)?)["\']',
        text,
    )
    if not match:
        return True
    op, rhs_raw = match.groups()
    parts = [int(p) for p in rhs_raw.split(".")]
    rhs = (parts[0], parts[1] if len(parts) > 1 else 0)
    ops = {
        ">=": py_ver >= rhs,
        "<=": py_ver <= rhs,
        ">": py_ver > rhs,
        "<": py_ver < rhs,
        "==": py_ver == rhs,
        "!=": py_ver != rhs,
    }
    return ops[op]
def cjk_orphan_length(previous: str, tail: str, *, display_title: bool = False) -> int:
    """Return the length of a stranded Han ending, excluding surrounding punctuation."""
    if not previous or not tail or tail[0] in '·•●▪■◆◇◦‣-–—' or previous[-1] in '。！？；：.?!;:':
        return 0
    core = tail.strip(' \t\r\n。！？；：、，.?!,;:"\'“”‘’（）()【】[]〔〕《》〈〉「」『』—–-·…')
    if not re.fullmatch(r'[\u4e00-\u9fff]{1,2}', core) or not re.search(r'[\u4e00-\u9fff]', previous):
        return 0
    minimum = 12 if len(core) == 2 else (4 if display_title else 8)
    return len(core) if len(''.join(previous.split())) >= minimum else 0

def check_python_env(required: list[dict]) -> dict:
    """Offline check of current interpreter identity and package version/import (never pip-installs)."""
    pkgs = []
    ok = True
    for spec in required:
        dist = spec["dist"]
        mod = spec.get("module")
        min_v = spec.get("min_version")
        row = {"dist": dist, "module": mod, "min_version": min_v, "installed": None, "ok": True, "issue": None}
        try:
            row["installed"] = importlib.metadata.version(dist)
        except importlib.metadata.PackageNotFoundError:
            row["ok"] = False
            row["issue"] = "not_installed_in_this_interpreter"
        if row["installed"] and min_v and not _version_satisfies_min(row["installed"], min_v):
            row["ok"] = False
            row["issue"] = "version_below_min:" + str(row["installed"]) + "<" + str(min_v)
        if mod:
            try:
                importlib.import_module(mod)
            except Exception as exc:
                row["ok"] = False
                row["issue"] = (row["issue"] or "") + " import_failed:" + type(exc).__name__
        if not row["ok"]:
            ok = False
        pkgs.append(row)
    return {"ok": ok, "executable": active_python_path(), "version": sys.version.split()[0], "packages": pkgs}


def estimate_advance_em(text: str) -> float:
    """Self-contained stdlib advance estimate (em units) conservative for Chinese PPT fonts."""
    narrow_punct = "iljI.,:;!|" + chr(39)
    total = 0.0
    for ch in text:
        if unicodedata.category(ch) in ("Mn", "Mc", "Me", "Cf"):
            continue
        ea = unicodedata.east_asian_width(ch)
        if ea in ("F", "W"):
            total += 1.0
        elif ch == " ":
            total += 0.28
        elif ch in narrow_punct:
            total += 0.28
        elif ea == "N" and ch.isascii() and ch.isalnum():
            total += 0.52
        else:
            total += 0.56
    return total


def wrap_cjk_text(text: str, max_width_em: float) -> dict:
    """Greedy CJK+Latin wrap with kinsoku line-start guard and 2-char Han tail carry."""
    if max_width_em <= 0:
        raise ValueError("max_width_em must be > 0")
    tokens = []
    for ch in text:
        if ch in NO_LINE_START and tokens:
            tokens[-1] += ch
        elif tokens and re.fullmatch(r"[A-Za-z0-9_.-]+", tokens[-1]) and re.fullmatch(r"[A-Za-z0-9_.-]", ch):
            tokens[-1] += ch
        else:
            tokens.append(ch)
    lines = []
    cur = ""
    for tok in tokens:
        cand = cur + tok
        if estimate_advance_em(cand) <= max_width_em or not cur:
            cur = cand
            continue
        if len(cur) >= 6 and all("\u4e00" <= ch <= "\u9fff" for ch in cur[-2:]):
            lines.append(cur[:-2])
            cur = cur[-2:] + tok.lstrip(" ")
        else:
            lines.append(cur.rstrip(" "))
            cur = tok.lstrip(" ")
    if cur or not lines:
        lines.append(cur)
    orphan = sum(1 for i in range(1, len(lines)) if cjk_orphan_length(lines[i - 1], lines[i]))
    max_w = max((estimate_advance_em(l) for l in lines), default=0.0)
    return {"lines": lines, "line_count": len(lines), "orphan_han_lines": orphan, "max_em_est": round(max_w, 3), "budget_em": round(max_width_em, 3)}


def _selftest() -> int:
    env = check_python_env([{"dist": "nonexistent-pkg-xyz-12345"}])
    assert env["ok"] is False and env["packages"][0]["issue"] == "not_installed_in_this_interpreter"
    w = wrap_cjk_text("灰色方格背景下的数据增长曲线平稳上升。下一步开展现场验证。", 10.0)
    assert w["line_count"] >= 2, w
    for line in w["lines"][1:]:
        assert line[0] not in NO_LINE_START, ("line-start punctuation violation", line)
    w_en = wrap_cjk_text("prefix EnglishWords suffix", 4.5)
    assert any("EnglishWords" in l for l in w_en["lines"]), w_en
    assert _version_satisfies_min("1.2.3", "1.0.0") is True
    assert _version_satisfies_min("0.9", "1.0.0") is False
    print("SELFTEST OK: ppt_offline_precheck " + json.dumps({"lines": w["line_count"], "orphan": w["orphan_han_lines"]}, ensure_ascii=False))
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Offline PPT Python precheck and CJK wrap estimator (no network/install)")
    ap.add_argument("--selftest", action="store_true")
    ap.add_argument("--check-json", help="JSON list of {dist,module,min_version}")
    ap.add_argument("--wrap-text")
    ap.add_argument("--max-em", type=float, default=24.0)
    args = ap.parse_args(argv)
    if args.selftest:
        return _selftest()
    out = {}
    if args.check_json:
        out["env"] = check_python_env(json.loads(args.check_json))
    if args.wrap_text is not None:
        out["wrap"] = wrap_cjk_text(args.wrap_text, args.max_em)
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0 if out.get("env", {"ok": True})["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
