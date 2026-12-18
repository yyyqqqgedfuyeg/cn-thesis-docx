"""Native editable Word OMML (<m:oMath> / <m:oMathPara>) formula builder from LaTeX."""

from __future__ import annotations

from typing import Any

from docx.document import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from lxml import etree

from ..errors import DocxCliError, ERR_BATCH_SPEC_INVALID

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NSMAP = {"m": M_NS, "w": W_NS}

_LATEX_SYMBOLS = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε", "varepsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "lambda": "λ", "mu": "μ", "nu": "ν",
    "xi": "ξ", "pi": "π", "rho": "ρ", "sigma": "σ", "tau": "τ", "phi": "φ",
    "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Sigma": "Σ", "Phi": "Φ", "Omega": "Ω",
    "pm": "±", "mp": "∓", "times": "×", "div": "÷", "cdot": "·", "leq": "≤", "le": "≤",
    "geq": "≥", "ge": "≥", "neq": "≠", "ne": "≠", "approx": "≈", "equiv": "≡",
    "infty": "∞", "partial": "∂", "nabla": "∇", "in": "∈", "notin": "∉", "subset": "⊂",
    "rightarrow": "→", "to": "→", "leftarrow": "←", "Rightarrow": "⇒", "forall": "∀", "exists": "∃",
}

_NARY_SYMBOLS = {"sum": "∑", "prod": "∏", "int": "∫"}
_ACCENT_SYMBOLS = {"hat": "\u0302", "bar": "\u0304", "tilde": "\u0303", "vec": "\u20d7", "dot": "\u0307"}


def _m(tag: str) -> etree._Element:
    return etree.Element(f"{{{M_NS}}}{tag}", nsmap=NSMAP)


def _make_run(text: str) -> etree._Element:
    r = _m("r")
    t = _m("t")
    t.text = text
    r.append(t)
    return r


def _parse_group(expr: str, pos: int) -> tuple[str, int]:
    while pos < len(expr) and expr[pos].isspace():
        pos += 1
    if pos >= len(expr):
        return "", pos
    if expr[pos] == "{":
        depth = 1
        start = pos + 1
        pos += 1
        while pos < len(expr) and depth > 0:
            if expr[pos] == "{":
                depth += 1
            elif expr[pos] == "}":
                depth -= 1
            pos += 1
        return expr[start : pos - 1], pos
    if expr[pos] == "\\":
        start = pos
        pos += 1
        while pos < len(expr) and expr[pos].isalpha():
            pos += 1
        return expr[start:pos], pos
    return expr[pos], pos + 1


def _build_nodes(expr: str) -> list[etree._Element]:
    nodes: list[etree._Element] = []
    pos = 0
    n = len(expr)

    while pos < n:
        ch = expr[pos]
        if ch.isspace():
            pos += 1
            continue

        if ch == "\\":
            pos += 1
            start = pos
            while pos < n and expr[pos].isalpha():
                pos += 1
            cmd = expr[start:pos]
            if not cmd and pos < n:
                nodes.append(_make_run(expr[pos]))
                pos += 1
                continue

            if cmd == "frac":
                num_s, pos = _parse_group(expr, pos)
                den_s, pos = _parse_group(expr, pos)
                f = _m("f")
                num = _m("num")
                for el in _build_nodes(num_s):
                    num.append(el)
                den = _m("den")
                for el in _build_nodes(den_s):
                    den.append(el)
                f.append(num)
                f.append(den)
                nodes.append(f)
            elif cmd == "sqrt":
                rad_s, pos = _parse_group(expr, pos)
                rad = _m("rad")
                rad_pr = _m("radPr")
                deg_hide = _m("degHide")
                deg_hide.set(f"{{{M_NS}}}val", "1")
                rad_pr.append(deg_hide)
                rad.append(rad_pr)
                rad.append(_m("deg"))
                e = _m("e")
                for el in _build_nodes(rad_s):
                    e.append(el)
                rad.append(e)
                nodes.append(rad)
            elif cmd in _NARY_SYMBOLS:
                sub_s, sup_s = "", ""
                for _ in range(2):
                    while pos < n and expr[pos].isspace():
                        pos += 1
                    if pos < n and expr[pos] == "_":
                        sub_s, pos = _parse_group(expr, pos + 1)
                    elif pos < n and expr[pos] == "^":
                        sup_s, pos = _parse_group(expr, pos + 1)
                nary = _m("nary")
                nary_pr = _m("naryPr")
                chr_el = _m("chr")
                chr_el.set(f"{{{M_NS}}}val", _NARY_SYMBOLS[cmd])
                nary_pr.append(chr_el)
                nary.append(nary_pr)
                sub = _m("sub")
                for el in _build_nodes(sub_s):
                    sub.append(el)
                sup = _m("sup")
                for el in _build_nodes(sup_s):
                    sup.append(el)
                e = _m("e")
                nary.extend([sub, sup, e])
                nodes.append(nary)
            elif cmd in _ACCENT_SYMBOLS:
                inner_s, pos = _parse_group(expr, pos)
                acc = _m("acc")
                acc_pr = _m("accPr")
                chr_el = _m("chr")
                chr_el.set(f"{{{M_NS}}}val", _ACCENT_SYMBOLS[cmd])
                acc_pr.append(chr_el)
                acc.append(acc_pr)
                e = _m("e")
                for el in _build_nodes(inner_s):
                    e.append(el)
                acc.append(e)
                nodes.append(acc)
            elif cmd in ("left", "right"):
                if pos < n:
                    sym = expr[pos]
                    pos += 1
                    if sym != ".":
                        nodes.append(_make_run(sym))
            elif cmd in _LATEX_SYMBOLS:
                nodes.append(_make_run(_LATEX_SYMBOLS[cmd]))
            else:
                nodes.append(_make_run(cmd))
            continue

        if ch in ("_", "^") and nodes:
            base = nodes.pop()
            sub_s, sup_s = None, None
            if ch == "_":
                sub_s, pos = _parse_group(expr, pos + 1)
                while pos < n and expr[pos].isspace():
                    pos += 1
                if pos < n and expr[pos] == "^":
                    sup_s, pos = _parse_group(expr, pos + 1)
            else:
                sup_s, pos = _parse_group(expr, pos + 1)
                while pos < n and expr[pos].isspace():
                    pos += 1
                if pos < n and expr[pos] == "_":
                    sub_s, pos = _parse_group(expr, pos + 1)

            if sub_s is not None and sup_s is not None:
                wrap = _m("sSubSup")
                e = _m("e")
                e.append(base)
                sub = _m("sub")
                for el in _build_nodes(sub_s):
                    sub.append(el)
                sup = _m("sup")
                for el in _build_nodes(sup_s):
                    sup.append(el)
                wrap.extend([e, sub, sup])
                nodes.append(wrap)
            elif sub_s is not None:
                wrap = _m("sSub")
                e = _m("e")
                e.append(base)
                sub = _m("sub")
                for el in _build_nodes(sub_s):
                    sub.append(el)
                wrap.extend([e, sub])
                nodes.append(wrap)
            else:
                wrap = _m("sSup")
                e = _m("e")
                e.append(base)
                sup = _m("sup")
                for el in _build_nodes(sup_s or ""):
                    sup.append(el)
                wrap.extend([e, sup])
                nodes.append(wrap)
            continue

        if ch == "{":
            grp, pos = _parse_group(expr, pos)
            nodes.extend(_build_nodes(grp))
            continue

        nodes.append(_make_run(ch))
        pos += 1

    return nodes


def latex_to_omml(latex: str, *, display: bool = True) -> etree._Element:
    """Build native Word OMML (<m:oMathPara> for display, <m:oMath> for inline)."""
    cleaned = latex.strip().strip("$")
    omath = _m("oMath")
    for el in _build_nodes(cleaned):
        omath.append(el)
    if not display:
        return omath
    para = _m("oMathPara")
    para.append(omath)
    return para


def insert_formula(
    doc: DocxDocument,
    *,
    latex: str,
    display: bool = True,
    after: dict[str, Any] | None = None,
    equation_number: str | None = None,
) -> dict[str, Any]:
    """Insert an editable OMML formula paragraph (or inline into target paragraph)."""
    if not latex.strip():
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, "Formula 'latex' cannot be empty.")

    anchor_el = None
    if after:
        if "index" in after:
            idx = int(after["index"])
            if 0 <= idx < len(doc.paragraphs):
                anchor_el = doc.paragraphs[idx]._p
        elif after.get("contains") or after.get("heading"):
            needle = after.get("contains") or after.get("heading")
            for p in doc.paragraphs:
                if needle in p.text:
                    anchor_el = p._p
                    break

    omml = latex_to_omml(latex, display=display)

    if not display and anchor_el is not None:
        anchor_el.append(omml)
        return {"mode": "inline", "latex": latex}

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p._p.append(omml)
    if equation_number:
        p.add_run(f"    {equation_number}")

    if anchor_el is not None:
        anchor_el.addnext(p._p)

    return {"mode": "display", "latex": latex, "equation_number": equation_number}
