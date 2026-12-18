"""Native Word dynamic cross-references (bookmarkStart/End + REF field + updateFields)."""

from __future__ import annotations

import re
from typing import Any

from docx.document import Document as DocxDocument
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from ..errors import DocxCliError, ERR_BATCH_SPEC_INVALID

_BOOKMARK_NAME_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]{0,39}$")


def enable_update_fields_on_open(doc: DocxDocument) -> None:
    """Set <w:updateFields w:val='true'/> in word/settings.xml so Word refreshes fields on open."""
    settings_el = doc.settings.element
    existing = settings_el.find(qn("w:updateFields"))
    if existing is None:
        existing = OxmlElement("w:updateFields")
        settings_el.append(existing)
    existing.set(qn("w:val"), "true")


def _next_bookmark_id(doc: DocxDocument) -> int:
    max_id = 0
    for bm in doc.element.body.findall(".//" + qn("w:bookmarkStart")):
        val = bm.get(qn("w:id"))
        if val is not None:
            try:
                max_id = max(max_id, int(val))
            except ValueError:
                pass
    return max_id + 1


def _resolve_paragraph(doc: DocxDocument, target: dict[str, Any]):
    if not isinstance(target, dict):
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, "target must be a JSON object.")
    if "index" in target:
        idx = int(target["index"])
        if 0 <= idx < len(doc.paragraphs):
            return idx, doc.paragraphs[idx]
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"Paragraph index {idx} out of range.")
    needle = target.get("contains") or target.get("heading")
    if needle:
        for idx, p in enumerate(doc.paragraphs):
            if needle in p.text:
                return idx, p
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"No paragraph matching {needle!r} found.")
    raise DocxCliError(ERR_BATCH_SPEC_INVALID, "target requires 'index', 'contains', or 'heading'.")


def add_bookmark(doc: DocxDocument, target: dict[str, Any], bookmark_name: str) -> str:
    """Wrap the target paragraph's runs with <w:bookmarkStart> and <w:bookmarkEnd>."""
    if not _BOOKMARK_NAME_RE.match(bookmark_name):
        raise DocxCliError(
            ERR_BATCH_SPEC_INVALID,
            f"Invalid bookmark name {bookmark_name!r}: must start with letter/underscore and be <= 40 ASCII chars.",
        )

    idx, p = _resolve_paragraph(doc, target)
    p_el = p._p
    # Remove any existing bookmark with the same name to keep idempotent
    for old_start in doc.element.body.findall(".//" + qn("w:bookmarkStart")):
        if old_start.get(qn("w:name")) == bookmark_name:
            old_id = old_start.get(qn("w:id"))
            old_start.getparent().remove(old_start)
            for old_end in doc.element.body.findall(".//" + qn("w:bookmarkEnd")):
                if old_end.get(qn("w:id")) == old_id:
                    old_end.getparent().remove(old_end)

    bm_id = str(_next_bookmark_id(doc))
    start_el = OxmlElement("w:bookmarkStart")
    start_el.set(qn("w:id"), bm_id)
    start_el.set(qn("w:name"), bookmark_name)

    end_el = OxmlElement("w:bookmarkEnd")
    end_el.set(qn("w:id"), bm_id)

    ppr = p_el.find(qn("w:pPr"))
    insert_pos = list(p_el).index(ppr) + 1 if ppr is not None else 0
    p_el.insert(insert_pos, start_el)
    p_el.append(end_el)
    return f"bm:{bookmark_name}@p_{idx}"


def _build_ref_field_runs(bookmark_name: str, *, switches: str = r"\h", display_text: str = "") -> list[object]:
    r_begin = OxmlElement("w:r")
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin.append(fld_begin)

    r_instr = OxmlElement("w:r")
    instr = OxmlElement("w:instrText")
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = f" REF {bookmark_name} {switches} ".replace("  ", " ")
    r_instr.append(instr)

    r_sep = OxmlElement("w:r")
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep.append(fld_sep)

    r_val = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = display_text or f"[{bookmark_name}]"
    r_val.append(t)

    r_end = OxmlElement("w:r")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end.append(fld_end)

    return [r_begin, r_instr, r_sep, r_val, r_end]


def insert_ref_field(
    doc: DocxDocument,
    *,
    target: dict[str, Any],
    bookmark_name: str,
    prefix_text: str = "",
    suffix_text: str = "",
    switches: str = r"\h",
    display_text: str = "",
) -> str:
    """Append a native Word REF field (with optional prefix/suffix text) into target paragraph."""
    idx, p = _resolve_paragraph(doc, target)
    p_el = p._p

    if prefix_text:
        r_pre = OxmlElement("w:r")
        t_pre = OxmlElement("w:t")
        t_pre.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t_pre.text = prefix_text
        r_pre.append(t_pre)
        p_el.append(r_pre)

    for run_el in _build_ref_field_runs(bookmark_name, switches=switches, display_text=display_text):
        p_el.append(run_el)

    if suffix_text:
        r_suf = OxmlElement("w:r")
        t_suf = OxmlElement("w:t")
        t_suf.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t_suf.text = suffix_text
        r_suf.append(t_suf)
        p_el.append(r_suf)

    enable_update_fields_on_open(doc)
    return f"ref:{bookmark_name}@p_{idx}"


def execute_cross_ref_operations(doc: DocxDocument, operations: list[dict[str, Any]]) -> list[str]:
    affected: list[str] = []
    for idx, op in enumerate(operations):
        if not isinstance(op, dict) or "op" not in op:
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"cross-ref operation #{idx} missing 'op'.")
        kind = str(op["op"])
        if kind == "add_bookmark":
            affected.append(add_bookmark(doc, op.get("target"), str(op["bookmark_name"])))
        elif kind == "insert_ref":
            affected.append(
                insert_ref_field(
                    doc,
                    target=op.get("target"),
                    bookmark_name=str(op["bookmark_name"]),
                    prefix_text=str(op.get("prefix_text", "")),
                    suffix_text=str(op.get("suffix_text", "")),
                    switches=str(op.get("switches", r"\h")),
                    display_text=str(op.get("display_text", "")),
                )
            )
        else:
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"Unsupported cross-ref op: {kind!r}")
    enable_update_fields_on_open(doc)
    return affected
