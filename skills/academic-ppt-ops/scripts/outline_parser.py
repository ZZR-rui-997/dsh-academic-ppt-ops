# -*- coding: utf-8 -*-
"""outline_parser — 解析 outline.md（YAML 子集，无 PyYAML 依赖）。

outline.md 结构约定（design_dev_plan §3.1）：
---
scenario: groupmeeting            # groupmeeting|defense|conference
title: ...
presenter: ...
advisor: ...
date: ...
theme: academic_blue
page_budget:
  total: 12
  backup: 3
---
## cover
title: 报告题目
subtitle: 组会汇报
notes: 开场白……

值类型支持：标量、[a, b, c] 行内列表、'- ' 列表项（与键同缩进或深缩进均可）、
缩进嵌套 dict、notes: | 多行块。解析宽松：不认识的行进 warnings，不抛异常。
"""
import re

_FRONT_RE = re.compile(r"^---\s*$")
_PAGE_RE = re.compile(r"^##\s+(.+?)\s*$")


def _indent_of(line):
    return len(line) - len(line.lstrip(" "))


def _scalar(v):
    v = v.strip()
    if len(v) >= 2 and v[0] == v[-1] and v[0] in "\"'":
        return v[1:-1]
    if v.startswith("{") and v.endswith("}"):
        # 行内 dict：{total: 12, backup: 3}
        out = {}
        for part in v[1:-1].split(","):
            if ":" in part:
                k, _, val = part.partition(":")
                out[k.strip()] = _scalar(val)
        return out
    if v.startswith("[") and v.endswith("]"):
        inner = v[1:-1].strip()
        return [_scalar(x) for x in inner.split(",")] if inner else []
    low = v.lower()
    if low == "true":
        return True
    if low == "false":
        return False
    return v


class _BlockParser:
    def __init__(self):
        self.warnings = []

    def parse(self, lines, start, indent):
        """返回 (value, next_i)。value 为 dict（键值块）或 list（'- ' 项块）。"""
        out_dict, out_list = {}, []
        last_key = None
        i = start
        while i < len(lines):
            line = lines[i]
            s = line.strip()
            if not s or s.startswith("#"):
                i += 1
                continue
            cur = _indent_of(line)
            if cur < indent:
                break
            if cur > indent:
                if last_key is not None:
                    val, i = self.parse(lines, i, cur)
                    out_dict[last_key] = val
                    last_key = None
                else:
                    self.warnings.append(f"意外缩进: {s}")
                    i += 1
                continue
            if s.startswith("- "):
                item = s[2:].strip()
                # 列表项内嵌 dict：'- key: val' 后跟更深缩进的键行
                m = re.match(r"^([A-Za-z_\u4e00-\u9fff][\w\u4e00-\u9fff]*)\s*:\s*(.*)$", item)
                if m and m.group(2):
                    sub = {m.group(1): _scalar(m.group(2))}
                    j = i + 1
                    while j < len(lines):
                        s2 = lines[j].strip()
                        if not s2 or s2.startswith("#"):
                            j += 1
                            continue
                        if _indent_of(lines[j]) > cur and not s2.startswith("- "):
                            val, j = self.parse(lines, j, _indent_of(lines[j]))
                            if isinstance(val, dict):
                                sub.update(val)
                            else:
                                sub["values"] = val
                            continue
                        break
                    if last_key is not None:
                        prev = out_dict.get(last_key, "")
                        lst = prev if isinstance(prev, list) else ([] if prev == "" else [prev])
                        lst.append(sub)
                        out_dict[last_key] = lst
                        last_key = None
                    else:
                        out_list.append(sub)
                    i = j
                    continue
                if last_key is not None:            # 与键同缩进的 YAML 列表
                    prev = out_dict.get(last_key, "")
                    lst = prev if isinstance(prev, list) else ([] if prev == "" else [prev])
                    lst.append(_scalar(item))
                    out_dict[last_key] = lst
                    last_key = None
                else:
                    out_list.append(_scalar(item))
                i += 1
                continue
            if ":" in s:
                key, _, v = s.partition(":")
                key, v = key.strip(), v.strip()
                if v in ("|", "|-", ">", ">-"):     # 多行块
                    block, i = self._collect_block(lines, i + 1, cur)
                    out_dict[key] = "\n".join(block).strip()
                    last_key = None
                    continue
                if v == "":
                    nxt = self._next_meaningful(lines, i + 1)
                    if nxt is not None and _indent_of(lines[nxt]) > cur:
                        val, i = self.parse(lines, nxt, _indent_of(lines[nxt]))
                        out_dict[key] = val
                        last_key = None
                        continue
                    out_dict[key] = ""
                    last_key = key                   # 可能接同缩进 '- ' 项
                    i += 1
                    continue
                out_dict[key] = _scalar(v)
                last_key = None
                i += 1
                continue
            self.warnings.append(f"无法解析的行: {s}")
            i += 1
        if out_list and not out_dict:
            return out_list, i
        return out_dict, i

    @staticmethod
    def _next_meaningful(lines, i):
        while i < len(lines):
            s = lines[i].strip()
            if s and not s.startswith("#"):
                return i
            i += 1
        return None

    def _collect_block(self, lines, i, key_indent):
        block = []
        while i < len(lines):
            line = lines[i]
            s = line.strip()
            if s and _indent_of(line) <= key_indent:
                break
            block.append(line.strip())
            i += 1
        return block, i


def parse_outline(path_or_text):
    """解析 outline 文件/文本 → {'meta': dict, 'pages': [dict], 'warnings': [str]}。

    每个 page = {'type': 页型名, 'fields': dict, 'notes': str, 'lineno': 起始行号}
    """
    text = path_or_text
    if "\n" not in path_or_text or (not path_or_text.strip().startswith("---")
                                    and "## " not in path_or_text):
        try:
            with open(path_or_text, encoding="utf-8") as f:
                text = f.read()
        except (OSError, ValueError):
            pass
    lines = text.replace("\r\n", "\n").split("\n")
    parser = _BlockParser()
    meta, pages = {}, []

    i = 0
    # front matter
    if lines and _FRONT_RE.match(lines[0]):
        j = 1
        while j < len(lines) and not _FRONT_RE.match(lines[j]):
            j += 1
        meta, i = parser.parse(lines[1:j], 0, 0)
        i = j + 1

    # 页面小节
    cur_type, cur_fields, cur_lineno = None, {}, None
    buf = []

    def _flush():
        nonlocal cur_type, cur_fields, cur_lineno, buf
        if cur_type is not None:
            fields, _ = parser.parse(buf, 0, 0)
            if not isinstance(fields, dict):
                # 小节里只有 '- ' 列表项时 parse 返回 list——不是键值块，按空页处理
                parser.warnings.append(f"小节 {cur_type!r}（第 {cur_lineno} 行）内容不是键值块，已忽略")
                fields = {}
            notes = fields.pop("notes", "")
            pages.append({"type": cur_type.strip().lower(), "fields": fields,
                          "notes": notes if isinstance(notes, str) else str(notes),
                          "lineno": cur_lineno})
        cur_type, cur_fields, cur_lineno, buf = None, {}, None, []

    while i < len(lines):
        m = _PAGE_RE.match(lines[i])
        if m:
            _flush()
            cur_type = m.group(1)
            cur_lineno = i + 1
        elif cur_type is not None:
            buf.append(lines[i])
        elif lines[i].strip():
            parser.warnings.append(f"front matter 之外的游离行: {lines[i].strip()}")
        i += 1
    _flush()

    return {"meta": meta, "pages": pages, "warnings": parser.warnings}


# 页型合法集（layouts.py 渲染器注册表保持一致；此处只做提示级校验）
KNOWN_PAGE_TYPES = {
    # 结构组 5
    "cover", "toc", "section", "thanks", "backup",
    # 内容组 6
    "overview", "bullets", "two_col", "table_page", "image_page", "result_media",
    # 特殊视觉页（F14 Edge headless 截图管线）
    "html_page",
    # 强调组 2
    "statement", "quote",
    # 分析组 5（F24 SmartArt 视觉等价）
    "cycle", "hierarchy", "relationship", "matrix", "pyramid",
    # 学术组 12
    "background", "literature", "framework", "method", "setup",
    "result_chart", "result_image", "discussion", "conclusion",
    "limitation", "blockers", "plan",
    # 答辩研究问题页（断言 + 子问题清单）
    "question",
}


def validate_pages(pages):
    """返回问题清单（提示级，不阻断构建）。"""
    problems = []
    for n, pg in enumerate(pages, 1):
        if pg["type"] not in KNOWN_PAGE_TYPES:
            problems.append(f"第 {n} 页（第 {pg['lineno']} 行）页型未知: {pg['type']} "
                            f"→ 将按 bullets 版式降级渲染")
    return problems
