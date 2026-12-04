# -*- coding: utf-8 -*-
"""formulas — F23 公式三级管线（v1.1）。

L1：$...$ LaTeX 子集 → Unicode 上下标（MVP，translate_inline）
L2：LaTeX 子集 → OMML 原生公式（latex_to_omml + attach_omml_to_paragraph；
    PoC 闸门已通过：PowerPoint COM 识别为原生公式，双击可编辑，渲染实检
    τ = kγⁿ + 真上标数学字体）
L3：超子集公式 → MathML → Edge headless 截图（兜底，M1 未启用）

L1 翻译表：希腊字母 32 项、上下标 Unicode、关系/运算/箭头/积分 ~40 项。
"""
import re

from lxml import etree
"""formulas — 公式三级渲染（F23）。

L1（MVP）：Unicode 上下标 + 希腊字母翻译表，直接进文本 run。
   outline 里写受限 LaTeX 子集，如 $T^{n+1}$、$\alpha_f$、$k_{Permeability}$
L2（v1.1 PoC 闸门）：OMML 原生公式（本模块预留 _omml 入口，M1 不启用）。
L3（v1.1 兜底）：MathML → Edge headless 截图（M1 不启用）。
"""
import re

# LaTeX → Unicode 映射（受限子集：够学术汇报常用符号）
_GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε",
    "varepsilon": "ε", "zeta": "ζ", "eta": "η", "theta": "θ", "iota": "ι",
    "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π",
    "rho": "ρ", "sigma": "σ", "tau": "τ", "upsilon": "υ", "phi": "φ", "chi": "χ",
    "psi": "ψ", "omega": "ω", "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ",
    "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ", "Phi": "Φ", "Psi": "Ψ",
    "Omega": "Ω",
}
_SUP = {"0": "⁰", "1": "¹", "2": "²", "3": "³", "4": "⁴", "5": "⁵", "6": "⁶",
        "7": "⁷", "8": "⁸", "9": "⁹", "+": "⁺", "-": "⁻", "n": "ⁿ", "N": "ᴺ",
        "i": "ⁱ", "T": "ᵀ", "a": "ᵃ", "b": "ᵇ", "c": "ᶜ", "d": "ᵈ", "e": "ᵉ",
        "f": "ᶠ", "g": "ᵍ", "h": "ʰ", "j": "ʲ", "k": "ᵏ", "l": "ˡ", "m": "ᵐ",
        "o": "ᵒ", "p": "ᵖ", "r": "ʳ", "s": "ˢ", "t": "ᵗ", "u": "ᵘ", "v": "ᵛ",
        "w": "ʷ", "x": "ˣ", "y": "ʸ", "z": "ᶻ"}
_SUB = {"0": "₀", "1": "₁", "2": "₂", "3": "₃", "4": "₄", "5": "₅", "6": "₆",
        "7": "₇", "8": "₈", "9": "₉", "+": "₊", "-": "₋", "a": "ₐ", "e": "ₑ",
        "h": "ₕ", "i": "ᵢ", "j": "ⱼ", "k": "ₖ", "l": "ₗ", "m": "ₘ", "n": "ₙ",
        "o": "ₒ", "p": "ₚ", "r": "ᵣ", "s": "ₛ", "t": "ₜ", "u": "ᵤ", "v": "ᵥ",
        "x": "ₓ"}
# 常用运算符/关系符
_OPS = {"times": "×", "div": "÷", "pm": "±", "cdot": "·", "circ": "∘",
        "leq": "≤", "geq": "≥", "neq": "≠", "approx": "≈", "equiv": "≡",
        "sim": "∼", "propto": "∝", "infty": "∞", "partial": "∂", "nabla": "∇",
        "sum": "Σ", "prod": "Π", "int": "∫", "iint": "∬", "oint": "∮",
        "sqrt": "√", "rightarrow": "→", "to": "→", "leftarrow": "←",
        "Rightarrow": "⇒", "Leftarrow": "⇐", "leftrightarrow": "↔",
        "in": "∈", "subset": "⊂", "subseteq": "⊆", "cup": "∪", "cap": "∩",
        "forall": "∀", "exists": "∃", "perp": "⊥", "parallel": "∥",
        "angle": "∠", "degree": "°", "prime": "′", "ell": "ℓ",
        "Re": "ℜ", "Im": "ℑ", "hbar": "ℏ", "circ_": "°"}
# 音标命令：L1 无组合附加符号 → 剥掉音标保留主体（τ̇→τ 等）
_ACCENT_STRIP = {"dot": "", "ddot": "", "hat": "", "tilde": "", "bar": "",
                 "vec": "", "overline": ""}


def _map_word(body):
    """\\alpha → α 等；\\mathrm{...}/\\text{...} 剥壳。"""
    body = body.strip()
    m = re.match(r"^(?:mathrm|text|mathbf|bm)\{(.*)\}$", body)
    if m:
        body = m.group(1)
    m = re.match(r"^(dot|ddot|hat|tilde|bar|vec|overline)\{(.*)\}$", body)
    if m:
        return m.group(2)          # 剥掉音标保留主体（L1 不做组合附加符号）
    if body in _GREEK:
        return _GREEK[body]
    if body in _OPS:
        return _OPS[body]
    if body == "max":
        return "max"
    if body == "min":
        return "min"
    if body == "exp":
        return "exp"
    if body == "ln":
        return "ln"
    if body == "log":
        return "log"
    if body == "sin":
        return "sin"
    if body == "cos":
        return "cos"
    if body == "tan":
        return "tan"
    return None


def _script_to_unicode(s, table):
    out = []
    for ch in s:
        out.append(table.get(ch, ""))
    return "".join(out)


def _translate_script(inner, table, depth=0):
    """上/下标体翻译：希腊字母/运算符替换 + 可转 Unicode 的纯字母数字转上下标。"""
    inner = _translate_latex_body(inner, depth + 1)
    uni = _script_to_unicode(inner, table)
    if uni and not any(ch in uni for ch in "{}^_"):
        return uni
    return inner           # 无法转 → 原样保留（渲染为普通字号，QA 提示 L2 升级）


def _translate_latex_body(s, depth=0):
    """翻译受限 LaTeX 子集正文（不含 $ 定界符）。"""
    if depth > 8:
        return s
    # \frac{a}{b} → a/b（L1 无堆叠分式）
    s = re.sub(r"\\frac\{((?:[^{}]|\{[^{}]*\})*)\}\{((?:[^{}]|\{[^{}]*\})*)\}",
               lambda m: f"({m.group(1)})/({m.group(2)})", s)
    # \sqrt{a} → √(a)
    s = re.sub(r"\\sqrt\{((?:[^{}]|\{[^{}]*\})*)\}", lambda m: f"√({m.group(1)})", s)
    # \dot{γ} 等音标命令：剥音标保留主体（必须先于普通命令替换）
    s = re.sub(r"\\(dot|ddot|hat|tilde|bar|vec|overline)\{([^{}]*)\}",
               lambda m: m.group(2), s)
    # \text{...}/\mathrm{...}/\mathbf{...} 剥壳（须先于普通命令替换，否则壳命令名残留）
    s = re.sub(r"\\(?:text|mathrm|mathbf|bm)\{((?:[^{}]|\{[^{}]*\})*)\}",
               lambda m: m.group(1), s)
    # \alpha 等命令
    s = re.sub(r"\\([A-Za-z]+)", lambda m: _map_word(m.group(1)) or m.group(1), s)
    # ^{...}/_{...} 与 ^x/_x
    s = re.sub(r"\^\{([^{}]*)\}", lambda m: _translate_script(m.group(1), _SUP, depth), s)
    s = re.sub(r"_\{([^{}]*)\}", lambda m: _translate_script(m.group(1), _SUB, depth), s)
    s = re.sub(r"\^([A-Za-z0-9+\-])", lambda m: _translate_script(m.group(1), _SUP, depth), s)
    s = re.sub(r"_([A-Za-z0-9+\-])", lambda m: _translate_script(m.group(1), _SUB, depth), s)
    # \left\right 剥壳、\, \; \! 间距
    s = s.replace(r"\left", "").replace(r"\right", "")
    s = re.sub(r"\\[,;!]", "", s)
    s = re.sub(r"\\;", " ", s)
    s = s.replace("{", "").replace("}", "")          # 残留花括号剥掉
    return s


def translate_inline(text):
    """把文本里的 $...$ LaTeX 片段翻译为 Unicode 口径；其余原样。"""
    if not text:
        return text
    return re.sub(r"\$([^$]+)\$", lambda m: _translate_latex_body(m.group(1)), str(text))


FORMULA_LEVEL = {"L1", "L2", "L3"}


def detect_level(text):
    """探测文本仍需要的公式等级：含残留 ^ _ \\ 命令 → 建议 L2。"""
    if re.search(r"\$[^$]*[\^_][^$]*\$", str(text or "")):
        return "L2"
    return "L1"


def _omml_placeholder(latex):
    """L2 预留入口（v1.1 已实现，见 latex_to_omml）。"""
    raise NotImplementedError("请改用 latex_to_omml / attach_omml_to_paragraph")


# ---------------------------------------------------------------- L2 OMML
# v1.1：LaTeX 子集 → m:oMath 原生公式（PowerPoint 双击可编辑）。
# 结构依据 PoC（out/_f23_poc3.pptx COM 验证通过：mc:AlternateContent 内联
# 声明 mc/a14/m 三命名空间，Choice Requires="a14" 包 a14:m/oMathPara/oMath，
# Fallback 放 Unicode 兜底文本）。渲染实检：τ = kγⁿ + 原生数学字体真上标。

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"

# LaTeX 命令 → OMML 结构（支持子集；不在表内的走文本+希腊映射）
_OMML_FUNCS = {"frac", "sqrt", "sum", "int", "prod", "lim"}


def _mk(parent, tag, ns=M_NS, **attrs):
    e = etree.SubElement(parent, "{%s}%s" % (ns, tag))
    for k, v in attrs.items():
        e.set(k, str(v))
    return e


def _omml_run(parent, text):
    r = _mk(parent, "r")
    _mk(r, "t").text = text
    return r


def _latex_to_omml_nodes(parent, latex):
    """把 LaTeX 体递归转为 oMath 子节点（r/sSup/sSub/frac/...）。"""
    i = 0
    buf = ""

    def flush():
        nonlocal buf
        if buf:
            # 希腊/运算符号映射后写入
            _omml_run(parent, _GREEK.get(buf, buf) if len(buf) <= 12 and buf.startswith("\\") else buf)
            buf = ""

    while i < len(latex):
        c = latex[i]
        if c == "\\":
            flush()
            m = re.match(r"\\([A-Za-z]+)", latex[i:])
            if not m:
                i += 1
                continue
            name = m.group(1)
            i += len(m.group(0))
            if name in ("frac",):
                m2 = re.match(r"\{([^{}]*)\}\{([^{}]*)\}", latex[i:])
                if m2:
                    i += len(m2.group(0))
                    fr = _mk(parent, "f")
                    num = _mk(fr, "num")
                    _latex_to_omml_nodes(num, m2.group(1))
                    den = _mk(fr, "den")
                    _latex_to_omml_nodes(den, m2.group(2))
                else:
                    _omml_run(parent, f"\\{name}")
            elif name == "sqrt":
                m2 = re.match(r"\{([^{}]*)\}", latex[i:])
                if m2:
                    i += len(m2.group(0))
                    rad = _mk(parent, "rad")
                    _mk(rad, "deg")
                    e2 = _mk(rad, "e")
                    _latex_to_omml_nodes(e2, m2.group(1))
                else:
                    _omml_run(parent, "√")
            elif name in _GREEK:
                _omml_run(parent, _GREEK[name])
            elif name in _OPS:
                _omml_run(parent, _OPS[name])
            elif name in ("left", "right", ",", ";", "!", " ", "quad"):
                continue  # 剥壳/空白
            else:
                _omml_run(parent, name)
        elif c == "^":
            flush()
            m2 = re.match(r"\{([^{}]*)\}|([A-Za-z0-9])", latex[i + 1:])
            if m2:
                i += 1 + len(m2.group(0))
                ss = _mk(parent, "sSup")
                # base 缺省留空段：attach 端由两遍法保证 sSup 前有 base run；
                # 直接调用路径（单遍）此处 e 置空由 PowerPoint 容错。
                _mk(ss, "e")
                sup = _mk(ss, "sup")
                _latex_to_omml_nodes(sup, m2.group(1) or m2.group(2))
        elif c == "_":
            flush()
            m2 = re.match(r"\{([^{}]*)\}|([A-Za-z0-9])", latex[i + 1:])
            if m2:
                i += 1 + len(m2.group(0))
                ss = _mk(parent, "sSub")
                _mk(ss, "e")
                sub = _mk(ss, "sub")
                _latex_to_omml_nodes(sub, m2.group(1) or m2.group(2))
        elif c in "{}":
            i += 1  # 分组已由上面的正则消费；裸花括号剥掉
        else:
            buf += c
            i += 1
    flush()


def _attach_script(omath, kind, body):
    """把上/下标挂到前一个 run：前 run 包进 sSup/sSub 的 e，body 进 sup/sub。"""
    last = omath[-1] if len(omath) else None
    if last is None or not last.tag.endswith("}r"):
        _omml_run(omath, ("^" if kind == "sSup" else "_") + body)
        return
    omath.remove(last)
    ss = _mk(omath, kind)
    e = _mk(ss, "e")
    e.append(last)
    slot = _mk(ss, "sup" if kind == "sSup" else "sub")
    _latex_to_omml_nodes(slot, body)


def latex_to_omml(latex_body):
    """LaTeX 体 → m:oMath 元素。哨兵法：^x/_x 折叠为控制符原子。"""
    omath = etree.Element("{%s}oMath" % M_NS)
    text = re.sub(r"\^\{([^{}]*)\}", lambda m: "\x01" + m.group(1) + "\x02", latex_body)
    text = re.sub(r"\^([A-Za-z0-9])", lambda m: "\x01" + m.group(1) + "\x02", text)
    text = re.sub(r"_\{([^{}]*)\}", lambda m: "\x03" + m.group(1) + "\x02", text)
    text = re.sub(r"_([A-Za-z0-9])", lambda m: "\x03" + m.group(1) + "\x02", text)
    i = 0
    while i < len(text):
        c = text[i]
        if c == "\x01":
            j = text.find("\x02", i)
            body = text[i + 1:j]
            _attach_script(omath, "sSup", body)
            i = j + 1
        elif c == "\x03":
            j = text.find("\x02", i)
            body = text[i + 1:j]
            _attach_script(omath, "sSub", body)
            i = j + 1
        else:
            j = i
            while j < len(text) and text[j] not in "\x01\x03":
                j += 1
            _latex_to_omml_nodes(omath, text[i:j])
            i = j
    return omath



def attach_omml_to_paragraph(para, latex_body, fallback_text=None):
    """把 oMath（mc:AlternateContent 包装）放进 DrawingML 文本段落。

    fallback_text：低版本/非 PowerPoint 打开时的兜底（缺省用 L1 Unicode）。
    返回 True=成功。
    """
    if fallback_text is None:
        fallback_text = _translate_latex_body(latex_body)
    alt = etree.SubElement(para, "{%s}AlternateContent" % MC_NS,
                           nsmap={"mc": MC_NS, "a14": A14_NS, "m": M_NS})
    choice = _mk(alt, "Choice", ns=MC_NS)
    choice.set("Requires", "a14")
    a14m = _mk(choice, "m", ns=A14_NS)
    omp = _mk(a14m, "oMathPara")
    omp.append(latex_to_omml(latex_body))
    fb = _mk(alt, "Fallback", ns=MC_NS)
    fbp = _mk(fb, "p", ns=A_NS)
    fr = _mk(fbp, "r", ns=A_NS)
    _mk(fr, "t", ns=A_NS).text = fallback_text
    return True
