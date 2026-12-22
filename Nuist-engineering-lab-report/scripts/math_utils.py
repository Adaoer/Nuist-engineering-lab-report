from __future__ import annotations

import re

# ── OMML namespace ──────────────────────────────────────────────
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _q(tag: str) -> str:
    """Prefix a tag with the OMML namespace."""
    return f"{{{M_NS}}}{tag}"


# ── OMML 可用性标记 ────────────────────────────────────────────
_OMML_AVAILABLE = False
_Element = None
_SubElement = None
_tostring = None
try:
    import latex2mathml.converter as _lmc
    from lxml import etree as _lxml_etree

    _OMML_AVAILABLE = True
    _Element = _lxml_etree.Element
    _SubElement = _lxml_etree.SubElement
    _tostring = _lxml_etree.tostring
except ModuleNotFoundError:
    pass
except ImportError:
    pass


def omml_available() -> bool:
    """检查 LaTeX→OMML 转换是否可用（需要 latex2mathml 库）。"""
    return _OMML_AVAILABLE


# ── LaTeX → Unicode 文本转换（后备） ──────────────────────────

LATEX_TO_UNICODE = {
    r"\pi": "π",
    r"\approx": "≈",
    r"\rightarrow": "→",
    r"\leftarrow": "←",
    r"\Rightarrow": "⇒",
    r"\Leftarrow": "⇐",
    r"\infty": "∞",
    r"\alpha": "α",
    r"\beta": "β",
    r"\gamma": "γ",
    r"\theta": "θ",
    r"\mu": "μ",
    r"\sigma": "σ",
    r"\partial": "∂",
    r"\sum": "∑",
    r"\prod": "∏",
    r"\int": "∫",
    r"\cdot": "·",
    r"\times": "×",
    r"\div": "÷",
    r"\geq": "≥",
    r"\leq": "≤",
    r"\neq": "≠",
    r"\pm": "±",
    r"\Delta": "Δ",
    r"\delta": "δ",
    r"\lambda": "λ",
    r"\omega": "ω",
    r"\phi": "φ",
    r"\Phi": "Φ",
}


def convert_math_text(text: str) -> str:
    """将 LaTeX 数学表达式转换为易读的 Unicode 数学文本。"""
    text = re.sub(r"\\\[|\\\]|\\\\\(|\\\\\)|\$\$", "", text)
    text = re.sub(r"(?<!\$)\$(?!\$)", "", text)
    # Unicode 分数（常见简单分数）
    FRAC_MAP = {
        "1/2": "½", "1/3": "⅓", "2/3": "⅔",
        "1/4": "¼", "3/4": "¾", "1/5": "⅕",
        "2/5": "⅖", "3/5": "⅗", "4/5": "⅘",
        "1/6": "⅙", "5/6": "⅚", "1/8": "⅛",
        "3/8": "⅜", "5/8": "⅝", "7/8": "⅞",
    }
    for cmd, ch in LATEX_TO_UNICODE.items():
        text = text.replace(cmd, ch)
    text = re.sub(
        r"\\frac\{([^}]*)\}\{([^}]*)\}",
        lambda m: FRAC_MAP.get(f"{m.group(1)}/{m.group(2)}", f"{m.group(1)}⁄{m.group(2)}"),
        text,
    )
    # \sqrt[n]{x} → ⁿ√x 或 √(x)
    text = re.sub(
        r"\\sqrt(?:\[([^}]*)\])?\{([^}]*)\}",
        lambda m: f"{m.group(1)}√({m.group(2)})" if m.group(1) else f"√({m.group(2)})" if "," in m.group(2) or "+" in m.group(2) else f"√{m.group(2)}",
        text,
    )
    text = text.replace("{", "").replace("}", "")
    return text.strip()


# ── LaTeX → OMML 转换（主入口，前后端分离） ──────────────────

def latex_to_omml(latex: str, display: str = "block"):
    """将 LaTeX 表达式转换为 OMML XML 元素（lxml 节点）。

    返回 ``<m:oMath>``（inline）或 ``<m:oMathPara>``（block）根元素；
    当 ``latex2mathml`` 不可用时返回 ``None``。
    """
    if not _OMML_AVAILABLE:
        return None

    # latex2mathml 输出 MathML
    mathml = _lmc.convert(latex, display=display)

    # 使用 lxml 解析 MathML（保留命名空间）
    mathml_root = _lxml_etree.fromstring(mathml.encode("utf-8"))

    # 构建 OMML 结构
    if display == "block":
        omathpara = _Element(_q("oMathPara"))
        omath = _SubElement(omathpara, _q("oMath"))
    else:
        omath = _Element(_q("oMath"))

    _convert_mathml_node(mathml_root, omath)

    if display == "block":
        return omathpara
    return omath


# ── MathML → OMML 递归转换 ────────────────────────────────────

def _convert_mathml_node(mml, omml_parent):
    """递归将 MathML 节点转换为 OMML 节点并追加到 omml_parent。"""
    import html as _html

    local = _local_tag(mml.tag)

    # ── 容器节点：直接遍历子节点 ──
    if local in ("math", "mrow", "mstyle"):
        for child in mml:
            _convert_mathml_node(child, omml_parent)
        _append_tail_text(mml, omml_parent)
        return

    # ── 文本节点 ──
    if local in ("mi", "mn", "mo", "mtext", "ms"):
        text = mml.text or ""
        tail = mml.tail or ""
        r = _SubElement(omml_parent, _q("r"))
        if local in ("mi", "mn"):
            rpr = _SubElement(r, _q("rPr"))
            sty = _SubElement(rpr, _q("sty"))
            sty.set(_q("val"), "p")
        t = _SubElement(r, _q("t"))
        t.text = _html.unescape(text)
        if tail:
            _append_tail_text(mml, omml_parent)
        return

    # ── 分数 ──
    if local == "mfrac":
        children = list(mml)
        if len(children) >= 2:
            f = _SubElement(omml_parent, _q("f"))
            num = _SubElement(f, _q("num"))
            _convert_mathml_node(children[0], num)
            den = _SubElement(f, _q("den"))
            _convert_mathml_node(children[1], den)
        return

    # ── 平方根 ──
    if local == "msqrt":
        rad = _SubElement(omml_parent, _q("rad"))
        deg = _SubElement(rad, _q("deg"))
        e = _SubElement(rad, _q("e"))
        for child in mml:
            _convert_mathml_node(child, e)
        return

    # ── n 次方根 ──
    if local == "mroot":
        children = list(mml)
        if len(children) >= 2:
            rad = _SubElement(omml_parent, _q("rad"))
            deg = _SubElement(rad, _q("deg"))
            _convert_mathml_node(children[1], deg)
            e = _SubElement(rad, _q("e"))
            _convert_mathml_node(children[0], e)
        return

    # ── 上标 ──
    if local == "msup":
        children = list(mml)
        if len(children) >= 2:
            ssup = _SubElement(omml_parent, _q("sSup"))
            e = _SubElement(ssup, _q("e"))
            _convert_mathml_node(children[0], e)
            sup = _SubElement(ssup, _q("sup"))
            _convert_mathml_node(children[1], sup)
        return

    # ── 下标 ──
    if local == "msub":
        children = list(mml)
        if len(children) >= 2:
            ssub = _SubElement(omml_parent, _q("sSub"))
            e = _SubElement(ssub, _q("e"))
            _convert_mathml_node(children[0], e)
            sub = _SubElement(ssub, _q("sub"))
            _convert_mathml_node(children[1], sub)
        return

    # ── 上下标 ──
    if local == "msubsup":
        children = list(mml)
        if len(children) >= 3:
            ssubsup = _SubElement(omml_parent, _q("sSubSup"))
            e = _SubElement(ssubsup, _q("e"))
            _convert_mathml_node(children[0], e)
            sub = _SubElement(ssubsup, _q("sub"))
            _convert_mathml_node(children[1], sub)
            sup = _SubElement(ssubsup, _q("sup"))
            _convert_mathml_node(children[2], sup)
        return

    # ── 大型运算符（求和 ∑ / 积分 ∫） ──
    if local == "munderover":
        children = list(mml)
        if len(children) >= 3:
            nary = _SubElement(omml_parent, _q("nary"))
            _SubElement(nary, _q("naryPr"))
            sub = _SubElement(nary, _q("sub"))
            _convert_mathml_node(children[1], sub)
            sup = _SubElement(nary, _q("sup"))
            _convert_mathml_node(children[2], sup)
            e = _SubElement(nary, _q("e"))
            _convert_mathml_node(children[0], e)
        return

    if local == "munder":
        children = list(mml)
        if len(children) >= 2:
            limlow = _SubElement(omml_parent, _q("limLow"))
            e = _SubElement(limlow, _q("e"))
            _convert_mathml_node(children[0], e)
            lim = _SubElement(limlow, _q("lim"))
            _convert_mathml_node(children[1], lim)
        return

    if local == "mover":
        children = list(mml)
        if len(children) >= 2:
            limupp = _SubElement(omml_parent, _q("limUpp"))
            e = _SubElement(limupp, _q("e"))
            _convert_mathml_node(children[0], e)
            lim = _SubElement(limupp, _q("lim"))
            _convert_mathml_node(children[1], lim)
        return

    # ── 未知标签：降级为纯文本 ──
    if mml.text:
        _add_text_run(omml_parent, _html.unescape(mml.text))
    for child in mml:
        _convert_mathml_node(child, omml_parent)
    _append_tail_text(mml, omml_parent)


def _local_tag(tag: str) -> str:
    """提取本地标签名（去掉命名空间前缀）。"""
    return tag.split("}")[1] if "}" in tag else tag


def _add_text_run(parent, text: str) -> None:
    """向 OMML 父节点追加一条纯文本运行。"""
    r = _SubElement(parent, _q("r"))
    t = _SubElement(r, _q("t"))
    t.text = text


def _append_tail_text(mml, omml_parent) -> None:
    """将 MathML 元素的 tail 文本追加到 OMML 父节点。"""
    import html as _html

    tail = mml.tail
    if tail and tail.strip():
        _add_text_run(omml_parent, _html.unescape(tail.strip()))