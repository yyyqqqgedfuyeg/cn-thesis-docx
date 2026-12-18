"""Batch paragraph and table-cell editing operations with style inheritance."""

from __future__ import annotations

from typing import Any

from docx.document import Document as DocxDocument

from ..errors import DocxCliError, ERR_BATCH_SPEC_INVALID
from .xml_utils import (
    build_paragraph_element,
    clone_ppr,
    first_run_rpr,
    remove_elements,
    set_paragraph_text_preserving_style,
)


def _resolve_paragraph(doc: DocxDocument, target: dict[str, Any]):
    if not isinstance(target, dict):
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, "Operation 'target' must be a JSON object.")

    if "index" in target:
        idx = int(target["index"])
        if idx < 0 or idx >= len(doc.paragraphs):
            raise DocxCliError(
                ERR_BATCH_SPEC_INVALID,
                f"Paragraph index {idx} out of range (0..{len(doc.paragraphs) - 1}).",
            )
        return idx, doc.paragraphs[idx]

    needle = target.get("heading") or target.get("contains")
    if needle:
        for idx, p in enumerate(doc.paragraphs):
            if needle in p.text:
                return idx, p
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"No paragraph matching {needle!r} found.")

    raise DocxCliError(
        ERR_BATCH_SPEC_INVALID,
        "Target must specify 'index', 'heading', or 'contains'.",
    )


def _normalize_paragraph_item(item: Any) -> tuple[str, str | None]:
    if isinstance(item, str):
        return item, None
    if isinstance(item, dict) and "text" in item:
        style = item.get("style")
        if style == "inherit":
            style = None
        return str(item["text"]), style
    raise DocxCliError(
        ERR_BATCH_SPEC_INVALID,
        "Each entry in 'paragraphs' must be a string or an object with a 'text' field.",
    )


def _apply_insert(doc: DocxDocument, op: dict[str, Any], *, before: bool) -> list[str]:
    idx, anchor = _resolve_paragraph(doc, op.get("target"))
    items = op.get("paragraphs")
    if not isinstance(items, list) or not items:
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, "Insert operation requires non-empty 'paragraphs' list.")

    inherit = op.get("inherit_style", True)
    base_ppr = clone_ppr(anchor._p) if inherit else None
    base_rpr = first_run_rpr(anchor._p) if inherit else None

    affected: list[str] = []
    cursor = anchor._p
    for offset, item in enumerate(items):
        text, style_id = _normalize_paragraph_item(item)
        new_p = build_paragraph_element(
            text,
            ppr=None if style_id else base_ppr,
            rpr=None if style_id else base_rpr,
            style_id=style_id,
        )
        if before:
            cursor.addprevious(new_p)
        else:
            cursor.addnext(new_p)
            cursor = new_p
        affected.append(f"p_ins_{idx}_{offset}")
    return affected


def _apply_set_cell_text(doc: DocxDocument, op: dict[str, Any]) -> list[str]:
    t_idx = int(op["table_index"])
    r_idx = int(op["row"])
    c_idx = int(op["col"])
    if not (0 <= t_idx < len(doc.tables)):
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"table_index {t_idx} out of range.")
    tbl = doc.tables[t_idx]
    if not (0 <= r_idx < len(tbl.rows)) or not (0 <= c_idx < len(tbl.rows[r_idx].cells)):
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"Cell ({r_idx}, {c_idx}) out of range in table {t_idx}.")

    items = op.get("paragraphs")
    if items is None and "text" in op:
        items = [op["text"]]
    if not isinstance(items, list) or not items:
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, "set_cell_text requires 'text' or non-empty 'paragraphs'.")

    cell = tbl.rows[r_idx].cells[c_idx]
    first_p = cell.paragraphs[0]._p
    base_ppr = clone_ppr(first_p)
    base_rpr = first_run_rpr(first_p)

    # Clear extra paragraphs first.
    remove_elements([p._p for p in cell.paragraphs[1:]])

    first_text, first_style = _normalize_paragraph_item(items[0])
    if first_style:
        new_first = build_paragraph_element(first_text, style_id=first_style)
        first_p.addnext(new_first)
        remove_elements([first_p])
        cursor = new_first
    else:
        set_paragraph_text_preserving_style(first_p, first_text, inherited_rpr=base_rpr)
        cursor = first_p

    for item in items[1:]:
        text, style_id = _normalize_paragraph_item(item)
        new_p = build_paragraph_element(
            text,
            ppr=None if style_id else base_ppr,
            rpr=None if style_id else base_rpr,
            style_id=style_id,
        )
        cursor.addnext(new_p)
        cursor = new_p

    return [f"tbl_{t_idx}_r{r_idx}_c{c_idx}"]


def _apply_replace_text(doc: DocxDocument, op: dict[str, Any]) -> list[str]:
    find_str = str(op.get("find") or "")
    replace_str = str(op.get("replace", ""))
    scope = str(op.get("scope", "all"))
    if not find_str:
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, "replace_text requires non-empty 'find'.")

    affected: list[str] = []
    if scope in ("body", "all"):
        for idx, p in enumerate(doc.paragraphs):
            if find_str in p.text:
                set_paragraph_text_preserving_style(p._p, p.text.replace(find_str, replace_str))
                affected.append(f"p_{idx}")
    if scope in ("tables", "all"):
        for t_idx, tbl in enumerate(doc.tables):
            seen: set[object] = set()
            for r_idx, row in enumerate(tbl.rows):
                for c_idx, cell in enumerate(row.cells):
                    if cell._tc in seen:
                        continue
                    seen.add(cell._tc)
                    for p in cell.paragraphs:
                        if find_str in p.text:
                            set_paragraph_text_preserving_style(
                                p._p, p.text.replace(find_str, replace_str)
                            )
                            affected.append(f"tbl_{t_idx}_r{r_idx}_c{c_idx}")
    return affected


def execute_batch_operations(doc: DocxDocument, operations: list[dict[str, Any]]) -> list[str]:
    """Execute a list of batch edit operations sequentially, returning affected IDs."""
    affected: list[str] = []
    for step_idx, op in enumerate(operations):
        if not isinstance(op, dict) or "op" not in op:
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"Operation #{step_idx} missing 'op' field.")
        kind = str(op["op"])

        if kind == "replace_paragraph":
            idx, p = _resolve_paragraph(doc, op.get("target"))
            text = str(op.get("text", ""))
            set_paragraph_text_preserving_style(p._p, text)
            affected.append(f"p_{idx}")

        elif kind == "insert_after":
            affected.extend(_apply_insert(doc, op, before=False))

        elif kind == "insert_before":
            affected.extend(_apply_insert(doc, op, before=True))

        elif kind == "append_paragraph":
            items = op.get("paragraphs") or ([op["text"]] if "text" in op else [])
            if not items:
                raise DocxCliError(ERR_BATCH_SPEC_INVALID, "append_paragraph requires 'paragraphs' or 'text'.")
            last_p = doc.paragraphs[-1]._p if doc.paragraphs else None
            base_ppr = clone_ppr(last_p) if last_p is not None else None
            base_rpr = first_run_rpr(last_p) if last_p is not None else None
            sect_pr = doc.element.body.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sectPr")
            for i, item in enumerate(items):
                text, style_id = _normalize_paragraph_item(item)
                new_p = build_paragraph_element(
                    text,
                    ppr=None if style_id else base_ppr,
                    rpr=None if style_id else base_rpr,
                    style_id=style_id,
                )
                if sect_pr is not None:
                    sect_pr.addprevious(new_p)
                else:
                    doc.element.body.append(new_p)
                affected.append(f"p_app_{i}")

        elif kind == "delete_paragraph":
            idx, p = _resolve_paragraph(doc, op.get("target"))
            remove_elements([p._p])
            affected.append(f"p_del_{idx}")

        elif kind == "delete_range":
            target = op.get("target") or {}
            start = int(target["start_index"])
            end = int(target["end_index"])
            els = [
                doc.paragraphs[i]._p
                for i in range(max(0, start), min(len(doc.paragraphs), end + 1))
            ]
            remove_elements(els)
            affected.append(f"p_del_{start}_{end}")

        elif kind == "set_cell_text":
            affected.extend(_apply_set_cell_text(doc, op))

        elif kind == "replace_text":
            affected.extend(_apply_replace_text(doc, op))

        else:
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"Unsupported batch op: {kind!r}")

    return affected
