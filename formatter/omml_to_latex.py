"""将 Word 原生 OMML (<m:oMath>) XML 转换为标准 LaTeX 字符串，供 MathType 静默转换。"""

from __future__ import annotations

from typing import Dict


M_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"

# 常用 Unicode 数学符号与希腊字母 -> LaTeX 映射
SYMBOL_MAP: Dict[str, str] = {
    "α": r"\alpha ",
    "β": r"\beta ",
    "γ": r"\gamma ",
    "δ": r"\delta ",
    "ε": r"\epsilon ",
    "ϵ": r"\varepsilon ",
    "ζ": r"\zeta ",
    "η": r"\eta ",
    "θ": r"\theta ",
    "ϑ": r"\vartheta ",
    "ι": r"\iota ",
    "κ": r"\kappa ",
    "λ": r"\lambda ",
    "μ": r"\mu ",
    "ν": r"\nu ",
    "ξ": r"\xi ",
    "π": r"\pi ",
    "ρ": r"\rho ",
    "σ": r"\sigma ",
    "τ": r"\tau ",
    "υ": r"\upsilon ",
    "φ": r"\phi ",
    "ϕ": r"\varphi ",
    "χ": r"\chi ",
    "ψ": r"\psi ",
    "ω": r"\omega ",
    "Γ": r"\Gamma ",
    "Δ": r"\Delta ",
    "Θ": r"\Theta ",
    "Λ": r"\Lambda ",
    "Ξ": r"\Xi ",
    "Π": r"\Pi ",
    "Σ": r"\Sigma ",
    "Υ": r"\Upsilon ",
    "Φ": r"\Phi ",
    "Ψ": r"\Psi ",
    "Ω": r"\Omega ",
    "±": r"\pm ",
    "∓": r"\mp ",
    "×": r"\times ",
    "÷": r"\div ",
    "·": r"\cdot ",
    "⋅": r"\cdot ",
    "≤": r"\le ",
    "≥": r"\ge ",
    "≠": r"\ne ",
    "≈": r"\approx ",
    "≡": r"\equiv ",
    "∼": r"\sim ",
    "∝": r"\propto ",
    "∞": r"\infty ",
    "∂": r"\partial ",
    "∇": r"\nabla ",
    "∈": r"\in ",
    "∉": r"\notin ",
    "⊂": r"\subset ",
    "⊆": r"\subseteq ",
    "∪": r"\cup ",
    "∩": r"\cap ",
    "∀": r"\forall ",
    "∃": r"\exists ",
    "→": r"\to ",
    "←": r"\leftarrow ",
    "⇒": r"\Rightarrow ",
    "⇐": r"\Leftarrow ",
    "⇔": r"\Leftrightarrow ",
    "∑": r"\sum ",
    "∏": r"\prod ",
    "∫": r"\int ",
    "∬": r"\iint ",
    "∭": r"\iiint ",
    "∮": r"\oint ",
    "√": r"\sqrt ",
    "°": r"^\circ ",
    "…": r"\dots ",
    "⋯": r"\cdots ",
    "‖": r"\|",
    "−": "-",
    "–": "-",
}

NARY_MAP: Dict[str, str] = {
    "∑": r"\sum",
    "∏": r"\prod",
    "∫": r"\int",
    "∬": r"\iint",
    "∭": r"\iiint",
    "∮": r"\oint",
    "⋃": r"\bigcup",
    "⋂": r"\bigcap",
}

ACCENT_MAP: Dict[str, str] = {
    "\u0302": r"\hat",
    "^": r"\hat",
    "\u0303": r"\tilde",
    "~": r"\tilde",
    "\u0304": r"\bar",
    "\u0305": r"\bar",
    "\u0307": r"\dot",
    "\u0308": r"\ddot",
    "\u20d7": r"\vec",
    "→": r"\vec",
}


def _local(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _get_val(parent, child_name: str, default: str = "") -> str:
    el = parent.find(f"{M_NS}{child_name}")
    if el is None:
        return default
    for k, v in el.attrib.items():
        if k.endswith("}val") or k == "val":
            return v
    return default


def _convert_text(text: str) -> str:
    out = []
    for ch in text:
        out.append(SYMBOL_MAP.get(ch, ch))
    return "".join(out)


def _node_to_latex(el) -> str:
    tag = _local(el.tag)

    if tag in ("oMath", "oMathPara", "e", "num", "den", "sub", "sup", "deg", "lim", "fName"):
        return "".join(_node_to_latex(c) for c in el)

    if tag == "r":
        parts = []
        for c in el:
            if _local(c.tag) == "t" and c.text:
                parts.append(_convert_text(c.text))
        return "".join(parts)

    if tag == "f":  # 分数
        num = el.find(f"{M_NS}num")
        den = el.find(f"{M_NS}den")
        n_str = _node_to_latex(num) if num is not None else ""
        d_str = _node_to_latex(den) if den is not None else ""
        return rf"\frac{{{n_str}}}{{{d_str}}}"

    if tag == "sSup":  # 上标
        e = el.find(f"{M_NS}e")
        sup = el.find(f"{M_NS}sup")
        return f"{{{_node_to_latex(e)}}}^{{{_node_to_latex(sup)}}}"

    if tag == "sSub":  # 下标
        e = el.find(f"{M_NS}e")
        sub = el.find(f"{M_NS}sub")
        return f"{{{_node_to_latex(e)}}}_{{{_node_to_latex(sub)}}}"

    if tag == "sSubSup":  # 上下标
        e = el.find(f"{M_NS}e")
        sub = el.find(f"{M_NS}sub")
        sup = el.find(f"{M_NS}sup")
        return f"{{{_node_to_latex(e)}}}_{{{_node_to_latex(sub)}}}^{{{_node_to_latex(sup)}}}"

    if tag == "rad":  # 根号
        e = el.find(f"{M_NS}e")
        deg = el.find(f"{M_NS}deg")
        deg_str = _node_to_latex(deg).strip() if deg is not None else ""
        e_str = _node_to_latex(e) if e is not None else ""
        if deg_str:
            return rf"\sqrt[{deg_str}]{{{e_str}}}"
        return rf"\sqrt{{{e_str}}}"

    if tag == "nary":  # 求和/积分/连乘
        pr = el.find(f"{M_NS}naryPr")
        ch = _get_val(pr, "chr", "∫") if pr is not None else "∫"
        op = NARY_MAP.get(ch, r"\int")
        sub = el.find(f"{M_NS}sub")
        sup = el.find(f"{M_NS}sup")
        e = el.find(f"{M_NS}e")
        sub_s = _node_to_latex(sub).strip() if sub is not None else ""
        sup_s = _node_to_latex(sup).strip() if sup is not None else ""
        e_s = _node_to_latex(e) if e is not None else ""
        res = op
        if sub_s:
            res += f"_{{{sub_s}}}"
        if sup_s:
            res += f"^{{{sup_s}}}"
        return f"{res} {e_s}"

    if tag == "d":  # 括号/定界符
        pr = el.find(f"{M_NS}dPr")
        beg = _get_val(pr, "begChr", "(") if pr is not None else "("
        end = _get_val(pr, "endChr", ")") if pr is not None else ")"
        sep = _get_val(pr, "sepChr", ",") if pr is not None else ","
        if beg == "{":
            beg = r"\{"
        if end == "}":
            end = r"\}"
        left_tok = rf"\left{beg}" if beg else r"\left."
        right_tok = rf"\right{end}" if end else r"\right."
        items = [_node_to_latex(c) for c in el if _local(c.tag) == "e"]
        return f"{left_tok}{sep.join(items)}{right_tok}"

    if tag == "func":  # 函数 sin / cos / log / lim
        fn = el.find(f"{M_NS}fName")
        e = el.find(f"{M_NS}e")
        fn_s = _node_to_latex(fn).strip() if fn is not None else ""
        e_s = _node_to_latex(e) if e is not None else ""
        return f"{fn_s} {e_s}".strip()

    if tag == "limLow":
        e = el.find(f"{M_NS}e")
        lim = el.find(f"{M_NS}lim")
        return f"\\mathop{{{_node_to_latex(e)}}}_{{{_node_to_latex(lim)}}}"

    if tag == "limUpp":
        e = el.find(f"{M_NS}e")
        lim = el.find(f"{M_NS}lim")
        return f"\\mathop{{{_node_to_latex(e)}}}^{{{_node_to_latex(lim)}}}"

    if tag == "acc":  # 重音/帽子/向量
        pr = el.find(f"{M_NS}accPr")
        ch = _get_val(pr, "chr", "^") if pr is not None else "^"
        cmd = ACCENT_MAP.get(ch, r"\hat")
        e = el.find(f"{M_NS}e")
        return f"{cmd}{{{_node_to_latex(e)}}}"

    if tag == "bar":
        pr = el.find(f"{M_NS}barPr")
        pos = _get_val(pr, "pos", "top") if pr is not None else "top"
        e = el.find(f"{M_NS}e")
        cmd = r"\underline" if pos == "bot" else r"\overline"
        return f"{cmd}{{{_node_to_latex(e)}}}"

    if tag == "m":  # 矩阵
        rows = []
        for mr in el.findall(f"{M_NS}mr"):
            cells = [_node_to_latex(ce) for ce in mr.findall(f"{M_NS}e")]
            rows.append(" & ".join(cells))
        return r"\begin{matrix}" + r" \\ ".join(rows) + r"\end{matrix}"

    if tag == "eqArr":
        rows = [_node_to_latex(c) for c in el.findall(f"{M_NS}e")]
        return r"\begin{aligned}" + r" \\ ".join(rows) + r"\end{aligned}"

    # 忽略属性节点（*Pr）
    if tag.endswith("Pr"):
        return ""

    return "".join(_node_to_latex(c) for c in el)


def omml_to_latex(omml_el) -> str:
    """将 <m:oMath> 或 <m:oMathPara> 元素转为干净的 LaTeX 字符串。"""
    raw = _node_to_latex(omml_el)
    # 折叠多余空白
    return " ".join(raw.split()).strip()
