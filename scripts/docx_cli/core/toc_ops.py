"""Insert native Word Table of Contents (TOC field) with updateFields on open."""

from __future__ import annotations

from typing import Any

from docx.document import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .cross_ref_ops import enable_update_fields_on_open


def insert_toc(
    doc: DocxDocument,
    *,
    title: str = "目  录",
    levels: str = "1-3",
    after_index: int | None = None,
    after_contains: str | None = None,
    page_break_after: bool = True,
) -> dict[str, Any]:
    """Insert a Word native TOC field and mark word/settings.xml updateFields=true."""
    anchor_el = None
    if after_index is not None and 0 <= after_index < len(doc.paragraphs):
        anchor_el = doc.paragraphs[after_index]._p
    elif after_contains:
        for p in doc.paragraphs:
            if after_contains in p.text:
                anchor_el = p._p
                break

    title_p = doc.add_paragraph(title)
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    toc_p = doc.add_paragraph()
    p_el = toc_p._p

    r_begin = OxmlElement("w:r")
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    fld_begin.set(qn("w:dirty"), "true")
    r_begin.append(fld_begin)

    r_instr = OxmlElement("w:r")
    instr = OxmlElement("w:instrText")
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = f' TOC \\o "{levels}" \\h \\z \\u '
    r_instr.append(instr)

    r_sep = OxmlElement("w:r")
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep.append(fld_sep)

    r_hint = OxmlElement("w:r")
    t_hint = OxmlElement("w:t")
    t_hint.text = "（在 Microsoft Word 中打开时将自动更新目录）"
    r_hint.append(t_hint)

    r_end = OxmlElement("w:r")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end.append(fld_end)

    p_el.extend([r_begin, r_instr, r_sep, r_hint, r_end])

    br_p = None
    if page_break_after:
        br_p = doc.add_paragraph()
        r_br = OxmlElement("w:r")
        br = OxmlElement("w:br")
        br.set(qn("w:type"), "page")
        r_br.append(br)
        br_p._p.append(r_br)

    if anchor_el is not None:
        anchor_el.addnext(title_p._p)
        title_p._p.addnext(toc_p._p)
        if br_p is not None:
            toc_p._p.addnext(br_p._p)

    enable_update_fields_on_open(doc)
    return {
        "title": title,
        "levels": levels,
        "update_fields_enabled": True,
        "page_break_after": page_break_after,
    }
