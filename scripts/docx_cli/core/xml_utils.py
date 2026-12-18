"""Shared WordML XML utilities for style inheritance and safe node manipulation."""

from __future__ import annotations

from copy import deepcopy
from typing import Iterable

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

THEME_FONT_ATTRS = (
    qn("w:asciiTheme"),
    qn("w:hAnsiTheme"),
    qn("w:eastAsiaTheme"),
    qn("w:csTheme"),
)


def first_run_rpr(p_el) -> object | None:
    """Return a deep copy of the first non-empty run's <w:rPr>, or the paragraph's rPr."""
    for r in p_el.findall(qn("w:r")):
        rpr = r.find(qn("w:rPr"))
        if rpr is not None:
            return deepcopy(rpr)
    ppr = p_el.find(qn("w:pPr"))
    if ppr is not None:
        rpr = ppr.find(qn("w:rPr"))
        if rpr is not None:
            return deepcopy(rpr)
    return None


def clone_ppr(p_el, *, strip_page_break: bool = True) -> object | None:
    """Deep-copy <w:pPr>, optionally stripping pageBreakBefore/sectPr to avoid accidental breaks."""
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        return None
    cloned = deepcopy(ppr)
    if strip_page_break:
        for tag in (qn("w:pageBreakBefore"), qn("w:sectPr")):
            node = cloned.find(tag)
            if node is not None:
                cloned.remove(node)
    return cloned


def set_paragraph_text_preserving_style(p_el, text: str, *, inherited_rpr=None) -> None:
    """Replace all runs in <w:p> with a single styled run carrying `text`, keeping <w:pPr>."""
    rpr = deepcopy(inherited_rpr) if inherited_rpr is not None else first_run_rpr(p_el)

    # Preserve pPr and remove existing content children (runs, hyperlinks, proofErr, etc.)
    ppr = p_el.find(qn("w:pPr"))
    for child in list(p_el):
        if child is not ppr:
            p_el.remove(child)

    run = OxmlElement("w:r")
    if rpr is not None:
        run.append(rpr)
    t = OxmlElement("w:t")
    if text.startswith(" ") or text.endswith(" "):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    run.append(t)
    p_el.append(run)


def build_paragraph_element(
    text: str,
    *,
    ppr=None,
    rpr=None,
    style_id: str | None = None,
) -> object:
    """Create a fresh <w:p> element with optional cloned pPr/rPr or explicit style_id."""
    p = OxmlElement("w:p")
    new_ppr = deepcopy(ppr) if ppr is not None else OxmlElement("w:pPr")
    if style_id:
        pstyle = new_ppr.find(qn("w:pStyle"))
        if pstyle is None:
            pstyle = OxmlElement("w:pStyle")
            new_ppr.insert(0, pstyle)
        pstyle.set(qn("w:val"), style_id)
    if len(new_ppr) > 0:
        p.append(new_ppr)

    run = OxmlElement("w:r")
    if rpr is not None:
        run.append(deepcopy(rpr))
    t = OxmlElement("w:t")
    if text.startswith(" ") or text.endswith(" "):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    run.append(t)
    p.append(run)
    return p


def paragraph_has_break(p_el) -> bool:
    """Return True if paragraph contains an explicit page break, pageBreakBefore, or sectPr."""
    ppr = p_el.find(qn("w:pPr"))
    if ppr is not None:
        if ppr.find(qn("w:sectPr")) is not None:
            return True
        if ppr.find(qn("w:pageBreakBefore")) is not None:
            return True
    for br in p_el.findall(".//" + qn("w:br")):
        if br.get(qn("w:type")) in (None, "page", "column"):
            return True
    return False


def remove_elements(elements: Iterable[object]) -> int:
    """Remove XML elements from their parent nodes safely, returning count removed."""
    removed = 0
    for el in elements:
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
            removed += 1
    return removed
