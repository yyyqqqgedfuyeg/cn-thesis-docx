"""Table creation, cell merging, cell content/image writing, and manual cross-page splitting."""

from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from typing import Any

from docx.document import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu

from ..errors import DocxCliError, ERR_BATCH_SPEC_INVALID
from .image_ops import compute_scaled_dimensions_emu
from .page_layout import EMU_PER_TWIP, get_section_content_box
from .xml_utils import (
    build_paragraph_element,
    clone_ppr,
    first_run_rpr,
    remove_elements,
    set_paragraph_text_preserving_style,
)

# Supported table style presets
TABLE_STYLE_PRESETS = ("default", "grid", "three_line")


def _set_table_borders_grid(tbl_el) -> None:
    tbl_pr = tbl_el.find(qn("w:tblPr"))
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        tbl_el.insert(0, tbl_pr)
    old = tbl_pr.find(qn("w:tblBorders"))
    if old is not None:
        tbl_pr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "4")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "000000")
        borders.append(b)
    tbl_pr.append(borders)


def _set_table_width_twips(tbl_el, width_twips: int) -> None:
    tbl_pr = tbl_el.find(qn("w:tblPr"))
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        tbl_el.insert(0, tbl_pr)
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(width_twips))
    tbl_w.set(qn("w:type"), "dxa")


def _mark_header_row(row_el) -> None:
    tr_pr = row_el.find(qn("w:trPr"))
    if tr_pr is None:
        tr_pr = OxmlElement("w:trPr")
        row_el.insert(0, tr_pr)
    if tr_pr.find(qn("w:tblHeader")) is None:
        tr_pr.append(OxmlElement("w:tblHeader"))
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def _set_table_borders_three_line(tbl_el, header_rows: int = 1) -> None:
    """Apply standard Chinese academic three-line table borders (1.5pt top/bottom, 0.75pt mid, no verticals)."""
    tbl_pr = tbl_el.find(qn("w:tblPr"))
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        tbl_el.insert(0, tbl_pr)
    old = tbl_pr.find(qn("w:tblBorders"))
    if old is not None:
        tbl_pr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for side, val, sz in (
        ("top", "single", "12"),
        ("bottom", "single", "12"),
        ("left", "none", "0"),
        ("right", "none", "0"),
        ("insideH", "none", "0"),
        ("insideV", "none", "0"),
    ):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), val)
        if val != "none":
            b.set(qn("w:sz"), sz)
            b.set(qn("w:space"), "0")
            b.set(qn("w:color"), "000000")
        borders.append(b)
    tbl_pr.append(borders)

    tr_list = tbl_el.findall(qn("w:tr"))
    mid_idx = max(0, min(header_rows - 1, len(tr_list) - 1))
    if tr_list:
        for tc in tr_list[mid_idx].findall(qn("w:tc")):
            tc_pr = tc.find(qn("w:tcPr"))
            if tc_pr is None:
                tc_pr = OxmlElement("w:tcPr")
                tc.insert(0, tc_pr)
            tc_b = tc_pr.find(qn("w:tcBorders"))
            if tc_b is None:
                tc_b = OxmlElement("w:tcBorders")
                tc_pr.append(tc_b)
            old_bot = tc_b.find(qn("w:bottom"))
            if old_bot is not None:
                tc_b.remove(old_bot)
            bot = OxmlElement("w:bottom")
            bot.set(qn("w:val"), "single")
            bot.set(qn("w:sz"), "6")
            bot.set(qn("w:space"), "0")
            bot.set(qn("w:color"), "000000")
            tc_b.append(bot)


def _apply_preset(tbl_el, preset: str, *, header_rows: int = 1) -> None:
    if preset not in TABLE_STYLE_PRESETS:
        raise DocxCliError(
            ERR_BATCH_SPEC_INVALID,
            f"Unknown table style preset {preset!r}. Supported: {', '.join(TABLE_STYLE_PRESETS)}",
        )
    if preset == "three_line":
        _set_table_borders_three_line(tbl_el, header_rows=header_rows)
    else:
        _set_table_borders_grid(tbl_el)


def _create_table(doc: DocxDocument, op: dict[str, Any]) -> str:
    rows_data = op.get("rows")
    num_rows = int(op.get("num_rows", len(rows_data) if isinstance(rows_data, list) else 0))
    num_cols = int(
        op.get("num_cols", max((len(r) for r in rows_data), default=0) if isinstance(rows_data, list) else 0)
    )
    if num_rows <= 0 or num_cols <= 0:
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, "create_table requires positive rows/cols.")

    box = get_section_content_box(doc, 0)
    if op.get("caption"):
        cap = doc.add_paragraph(str(op["caption"]))
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    tbl = doc.add_table(rows=num_rows, cols=num_cols)
    _set_table_width_twips(tbl._tbl, box.content_width_twips)
    header_rows = int(op.get("header_rows", 1))
    _apply_preset(tbl._tbl, str(op.get("style_preset", "default")), header_rows=header_rows)

    col_w_twips = box.content_width_twips // num_cols
    for r_idx, row in enumerate(tbl.rows):
        if r_idx < int(op.get("header_rows", 1)):
            _mark_header_row(row._tr)
        else:
            tr_pr = row._tr.get_or_add_trPr()
            if tr_pr.find(qn("w:cantSplit")) is None:
                tr_pr.append(OxmlElement("w:cantSplit"))
        for c_idx, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(col_w_twips))
            tc_w.set(qn("w:type"), "dxa")
            if isinstance(rows_data, list) and r_idx < len(rows_data) and c_idx < len(rows_data[r_idx]):
                set_paragraph_text_preserving_style(cell.paragraphs[0]._p, str(rows_data[r_idx][c_idx]))

    return f"tbl_{len(doc.tables) - 1}"


def _merge_cells(doc: DocxDocument, op: dict[str, Any]) -> str:
    t_idx = int(op["table_index"])
    if not (0 <= t_idx < len(doc.tables)):
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"table_index {t_idx} out of range.")
    tbl = doc.tables[t_idx]
    r1, c1 = int(op["start_row"]), int(op["start_col"])
    r2, c2 = int(op["end_row"]), int(op["end_col"])
    merged = tbl.cell(r1, c1).merge(tbl.cell(r2, c2))
    if "text" in op:
        set_paragraph_text_preserving_style(merged.paragraphs[0]._p, str(op["text"]))
        if len(merged.paragraphs) > 1:
            remove_elements([p._p for p in merged.paragraphs[1:]])
    return f"tbl_{t_idx}_merge_{r1}_{c1}_{r2}_{c2}"


def _set_cell_content(doc: DocxDocument, op: dict[str, Any]) -> str:
    t_idx = int(op["table_index"])
    r_idx, c_idx = int(op["row"]), int(op["col"])
    if not (0 <= t_idx < len(doc.tables)):
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"table_index {t_idx} out of range.")
    tbl = doc.tables[t_idx]
    cell = tbl.cell(r_idx, c_idx)

    if "text" in op:
        set_paragraph_text_preserving_style(cell.paragraphs[0]._p, str(op["text"]))
        if len(cell.paragraphs) > 1:
            remove_elements([p._p for p in cell.paragraphs[1:]])

    if "image" in op:
        img_path = Path(str(op["image"])).expanduser().resolve()
        box = get_section_content_box(doc, 0)
        # Estimate cell max width from table column count (or explicit tcW)
        tc_w = cell._tc.find(".//" + qn("w:tcW"))
        if tc_w is not None and tc_w.get(qn("w:type")) == "dxa" and tc_w.get(qn("w:w")):
            cell_w_emu = int(int(tc_w.get(qn("w:w"))) * EMU_PER_TWIP * 0.9)
        else:
            cell_w_emu = int((box.content_width_emu / max(1, len(tbl.columns))) * 0.9)
        w_emu, h_emu, _ = compute_scaled_dimensions_emu(img_path, max_width_emu=cell_w_emu)
        p = cell.add_paragraph() if cell.paragraphs[0].text.strip() else cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(img_path), width=Emu(w_emu), height=Emu(h_emu))

    return f"tbl_{t_idx}_r{r_idx}_c{c_idx}"


def _find_continuation_template_p(doc: DocxDocument, style_source_index: Any = None):
    if style_source_index is not None:
        idx = int(style_source_index)
        if not (0 <= idx < len(doc.paragraphs)):
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"style_source_index {idx} out of range.")
        return doc.paragraphs[idx]._p
    for p in doc.paragraphs:
        if p.text.strip().startswith("续表"):
            return p._p
    return None


def _fix_split_vmerge_boundary(first_moved_tr) -> None:
    """Ensure continuation table's first data row restarts any vertical merge broken by split."""
    for tc in first_moved_tr.findall(qn("w:tc")):
        tcpr = tc.find(qn("w:tcPr"))
        if tcpr is None:
            continue
        vm = tcpr.find(qn("w:vMerge"))
        if vm is not None and vm.get(qn("w:val")) != "restart":
            vm.set(qn("w:val"), "restart")


def _split_table(doc: DocxDocument, op: dict[str, Any]) -> str:
    """Manually split a table after `split_after_row`, adding a continuation label + repeated header."""
    t_idx = int(op["table_index"])
    split_after = int(op["split_after_row"])
    header_rows = int(op.get("header_rows", 1))
    label = str(op.get("continuation_label", "续表"))
    add_page_break = bool(op.get("page_break_before", True))
    inherit_style = bool(op.get("inherit_continuation_style", True))
    style_source_index = op.get("style_source_index")

    if not (0 <= t_idx < len(doc.tables)):
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"table_index {t_idx} out of range.")
    tbl = doc.tables[t_idx]
    tbl_el = tbl._tbl
    tr_list = tbl_el.findall(qn("w:tr"))
    if split_after < header_rows - 1 or split_after >= len(tr_list) - 1:
        raise DocxCliError(
            ERR_BATCH_SPEC_INVALID,
            f"split_after_row={split_after} invalid for table with {len(tr_list)} rows.",
        )

    # Build new table element cloning tblPr, tblGrid, and header rows
    new_tbl = OxmlElement("w:tbl")
    for child in tbl_el:
        tag = child.tag.split("}")[-1]
        if tag in ("tblPr", "tblGrid"):
            new_tbl.append(deepcopy(child))

    for h_tr in tr_list[:header_rows]:
        cloned_h = deepcopy(h_tr)
        _mark_header_row(cloned_h)
        new_tbl.append(cloned_h)

    # Move trailing rows from original table into the continuation table
    moved_rows = tr_list[split_after + 1 :]
    if moved_rows:
        _fix_split_vmerge_boundary(moved_rows[0])
    for tr in moved_rows:
        tbl_el.remove(tr)
        new_tbl.append(tr)

    # Build continuation label paragraph inheriting existing "续表" formatting when present
    tpl_p = (
        _find_continuation_template_p(doc, style_source_index)
        if (inherit_style or style_source_index is not None)
        else None
    )
    if tpl_p is not None:
        cloned_ppr = clone_ppr(tpl_p, strip_page_break=True)
        ppr = cloned_ppr if cloned_ppr is not None else OxmlElement("w:pPr")
        if add_page_break and ppr.find(qn("w:pageBreakBefore")) is None:
            ppr.append(OxmlElement("w:pageBreakBefore"))
        rpr = first_run_rpr(tpl_p)
        label_p = build_paragraph_element(label, ppr=ppr, rpr=rpr)
    else:
        ppr = OxmlElement("w:pPr")
        if add_page_break:
            ppr.append(OxmlElement("w:pageBreakBefore"))
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), "center")
        ppr.append(jc)
        label_p = build_paragraph_element(label, ppr=ppr)

    tbl_el.addnext(label_p)
    label_p.addnext(new_tbl)

    return f"tbl_{t_idx}_split_after_r{split_after}"


def execute_table_operations(doc: DocxDocument, operations: list[dict[str, Any]]) -> list[str]:
    """Execute a batch of table operations (create, merge, set_cell, split)."""
    affected: list[str] = []
    for idx, op in enumerate(operations):
        if not isinstance(op, dict) or "op" not in op:
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"Table operation #{idx} missing 'op'.")
        kind = str(op["op"])
        if kind == "create_table":
            affected.append(_create_table(doc, op))
        elif kind == "merge_cells":
            affected.append(_merge_cells(doc, op))
        elif kind == "set_cell":
            affected.append(_set_cell_content(doc, op))
        elif kind == "split_table":
            affected.append(_split_table(doc, op))
        else:
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"Unsupported table op: {kind!r}")
    return affected
