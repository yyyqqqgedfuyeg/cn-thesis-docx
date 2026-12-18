"""Multilevel heading numbering (1 / 1.1 / 1.1.1) and pageBreakBefore control."""

from __future__ import annotations

from typing import Any

from docx.document import Document as DocxDocument
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import XmlPart
from docx.opc.packuri import PackURI
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

from .style_lock import _ensure_style_element
from .xml_utils import remove_elements

_LEVEL_DEFS = [
    (0, "Heading1", "heading 1", "%1"),
    (1, "Heading2", "heading 2", "%1.%2"),
    (2, "Heading3", "heading 3", "%1.%2.%3"),
    (3, "Heading4", "heading 4", "%1.%2.%3.%4"),
]


def _ensure_numbering_root(doc: DocxDocument):
    """Return <w:numbering> root element, creating word/numbering.xml if absent."""
    doc_part = doc.part
    try:
        return doc_part.numbering_part.numbering_definitions._numbering
    except (NotImplementedError, AttributeError, KeyError):
        pass

    # Create a minimal numbering part and relate it to word/document.xml
    xml_bytes = f'<w:numbering {nsdecls("w")}/>'.encode("utf-8")
    part = XmlPart(PackURI("/word/numbering.xml"), CT.WML_NUMBERING, parse_xml(xml_bytes), doc_part.package)
    doc_part.relate_to(part, RT.NUMBERING)
    return part.element


def _next_id(root, tag: str, attr: str) -> int:
    max_id = 0
    for el in root.findall(qn(tag)):
        val = el.get(qn(attr))
        if val is not None:
            try:
                max_id = max(max_id, int(val))
            except ValueError:
                pass
    return max_id + 1


def _build_abstract_num(abstract_num_id: int, style_ids: list[str], level_formats: list[str]):
    abs_el = OxmlElement("w:abstractNum")
    abs_el.set(qn("w:abstractNumId"), str(abstract_num_id))

    mlt = OxmlElement("w:multiLevelType")
    mlt.set(qn("w:val"), "multilevel")
    abs_el.append(mlt)

    for ilvl, (sid, lvl_text) in enumerate(zip(style_ids, level_formats)):
        lvl = OxmlElement("w:lvl")
        lvl.set(qn("w:ilvl"), str(ilvl))

        start = OxmlElement("w:start")
        start.set(qn("w:val"), "1")
        lvl.append(start)

        num_fmt = OxmlElement("w:numFmt")
        num_fmt.set(qn("w:val"), "decimal")
        lvl.append(num_fmt)

        pstyle = OxmlElement("w:pStyle")
        pstyle.set(qn("w:val"), sid)
        lvl.append(pstyle)

        txt = OxmlElement("w:lvlText")
        txt.set(qn("w:val"), lvl_text)
        lvl.append(txt)

        jc = OxmlElement("w:lvlJc")
        jc.set(qn("w:val"), "left")
        lvl.append(jc)

        suff = OxmlElement("w:suff")
        suff.set(qn("w:val"), "space")
        lvl.append(suff)

        abs_el.append(lvl)
    return abs_el


def _set_style_numpr_and_break(style_el, num_id: int, ilvl: int, page_break_before: bool) -> None:
    ppr = style_el.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        style_el.append(ppr)

    # Set outlineLvl so Word TOC & Navigation Pane recognize the heading hierarchy
    ol = ppr.find(qn("w:outlineLvl"))
    if ol is None:
        ol = OxmlElement("w:outlineLvl")
        ppr.append(ol)
    ol.set(qn("w:val"), str(ilvl))

    # Bind <w:numPr> on the heading style
    old_numpr = ppr.find(qn("w:numPr"))
    if old_numpr is not None:
        ppr.remove(old_numpr)
    numpr = OxmlElement("w:numPr")
    ilvl_el = OxmlElement("w:ilvl")
    ilvl_el.set(qn("w:val"), str(ilvl))
    numid_el = OxmlElement("w:numId")
    numid_el.set(qn("w:val"), str(num_id))
    numpr.append(ilvl_el)
    numpr.append(numid_el)
    ppr.append(numpr)

    # Configure pageBreakBefore
    existing_pb = ppr.find(qn("w:pageBreakBefore"))
    if page_break_before and existing_pb is None:
        ppr.append(OxmlElement("w:pageBreakBefore"))
    elif not page_break_before and existing_pb is not None:
        ppr.remove(existing_pb)


def apply_multilevel_numbering(
    doc: DocxDocument,
    *,
    levels: int = 3,
    page_break_levels: list[int] | None = None,
    strip_leading_empty_before_breaks: bool = True,
) -> dict[str, Any]:
    """Bind multilevel decimal numbering (1, 1.1, 1.1.1...) to Heading styles + pageBreakBefore."""
    levels = max(1, min(levels, len(_LEVEL_DEFS)))
    break_set = set(page_break_levels or [])
    styles_root = doc.styles.element
    numbering_root = _ensure_numbering_root(doc)

    # Collect styleIds actually referenced by body paragraphs so we bind to active styles first
    used_style_ids = {
        ps.get(qn("w:val"))
        for ps in doc.element.body.findall(".//" + qn("w:pStyle"))
        if ps.get(qn("w:val"))
    }

    # Ensure heading styles exist (resolving localized Chinese Word styleIds in-place!)
    bound_styles: list[tuple[int, str, str, object]] = []
    for ilvl, default_sid, canonical_name, lvl_fmt in _LEVEL_DEFS[:levels]:
        st_el = _ensure_style_element(
            styles_root, default_sid, canonical_name, preferred_ids=used_style_ids
        )
        actual_sid = st_el.get(qn("w:styleId")) or default_sid
        bound_styles.append((ilvl, actual_sid, lvl_fmt, st_el))

    abstract_id = _next_id(numbering_root, "w:abstractNum", "w:abstractNumId")
    num_id = _next_id(numbering_root, "w:num", "w:numId")

    abs_el = _build_abstract_num(
        abstract_id,
        [s[1] for s in bound_styles],
        [s[2] for s in bound_styles],
    )
    # Insert <w:abstractNum> before any <w:num> to satisfy OOXML schema ordering
    first_num = numbering_root.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(abs_el)
    else:
        numbering_root.append(abs_el)

    num_el = OxmlElement("w:num")
    num_el.set(qn("w:numId"), str(num_id))
    abs_ref = OxmlElement("w:abstractNumId")
    abs_ref.set(qn("w:val"), str(abstract_id))
    num_el.append(abs_ref)
    numbering_root.append(num_el)

    break_style_ids: set[str] = set()
    for ilvl, actual_sid, _fmt, st_el in bound_styles:
        lvl_num = ilvl + 1
        want_break = lvl_num in break_set
        _set_style_numpr_and_break(st_el, num_id=num_id, ilvl=ilvl, page_break_before=want_break)
        if want_break:
            break_style_ids.add(actual_sid)

    # Also enforce explicit pageBreakBefore on matching paragraphs (skipping very first paragraph)
    # and optionally strip empty spacer paragraphs right before page-breaking headings.
    headings_with_break = 0
    empty_spacers_removed = 0
    to_remove = []
    for idx, p in enumerate(doc.paragraphs):
        ppr = p._p.find(qn("w:pPr"))
        pstyle = ppr.find(qn("w:pStyle")) if ppr is not None else None
        sid = pstyle.get(qn("w:val")) if pstyle is not None else ""
        if sid in break_style_ids:
            if ppr is None:
                ppr = OxmlElement("w:pPr")
                p._p.insert(0, ppr)
            if ppr.find(qn("w:pageBreakBefore")) is None:
                ppr.append(OxmlElement("w:pageBreakBefore"))
            headings_with_break += 1
            if strip_leading_empty_before_breaks and idx > 0:
                prev_idx = idx - 1
                while prev_idx >= 0 and not doc.paragraphs[prev_idx].text.strip():
                    prev_p = doc.paragraphs[prev_idx]._p
                    # Never remove a paragraph carrying sectPr or explicit page break
                    if prev_p.find(".//" + qn("w:sectPr")) is not None or prev_p.find(".//" + qn("w:br")) is not None:
                        break
                    to_remove.append(prev_p)
                    prev_idx -= 1

    if to_remove:
        empty_spacers_removed = remove_elements(to_remove)

    return {
        "abstract_num_id": abstract_id,
        "num_id": num_id,
        "bound_levels": [{"level": s[0] + 1, "style_id": s[1], "format": s[2]} for s in bound_styles],
        "page_break_levels": sorted(break_set),
        "headings_with_break": headings_with_break,
        "empty_spacers_removed": empty_spacers_removed,
    }
