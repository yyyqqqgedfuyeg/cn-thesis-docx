#!/usr/bin/env python3
"""Read-only verification script for Batch 2 DOCX outputs (numbering, pageBreak, images, tables)."""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
from pathlib import Path
from typing import Any

import docx
from docx.oxml.ns import qn

EMU_PER_CM = 360000
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"


def inspect_batch2(path: Path) -> dict[str, Any]:
    if not path.is_file() or not zipfile.is_zipfile(path):
        return {"ok": False, "error": f"Invalid or missing .docx: {path}"}

    doc = docx.Document(str(path))
    sec0 = doc.sections[0] if doc.sections else None
    content_w_emu = (
        int(sec0.page_width - sec0.left_margin - sec0.right_margin)
        if sec0 and sec0.page_width and sec0.left_margin and sec0.right_margin
        else int(16.5 * EMU_PER_CM)
    )

    # 1. Inspect numbering.xml multilevel binding
    has_numbering_xml = False
    multilevel_formats: list[str] = []
    bound_pstyles: list[str] = []
    try:
        num_root = doc.part.numbering_part.numbering_definitions._numbering
        has_numbering_xml = True
        for abs_num in num_root.findall(qn("w:abstractNum")):
            mlt = abs_num.find(qn("w:multiLevelType"))
            if mlt is not None and mlt.get(qn("w:val")) == "multilevel":
                for lvl in abs_num.findall(qn("w:lvl")):
                    lt = lvl.find(qn("w:lvlText"))
                    ps = lvl.find(qn("w:pStyle"))
                    if lt is not None and lt.get(qn("w:val")):
                        multilevel_formats.append(lt.get(qn("w:val")))
                    if ps is not None and ps.get(qn("w:val")):
                        bound_pstyles.append(ps.get(qn("w:val")))
    except Exception:
        pass

    # 2. Inspect heading styles & pageBreakBefore
    heading1_ids: set[str] = set()
    heading_styles_with_numpr: list[str] = []
    heading1_style_has_page_break = False
    for st in doc.styles.element.findall(qn("w:style")):
        if st.get(qn("w:type")) != "paragraph":
            continue
        sid = st.get(qn("w:styleId")) or ""
        nm_el = st.find(qn("w:name"))
        sname = (nm_el.get(qn("w:val")) or "").lower() if nm_el is not None else ""
        ppr = st.find(qn("w:pPr"))
        if ppr is not None and ppr.find(qn("w:numPr")) is not None:
            if "heading" in sname or "标题" in sname or sid in {"1", "2", "3", "Heading1", "Heading2", "Heading3"}:
                heading_styles_with_numpr.append(f"{sid}({sname})")
        if sname == "heading 1" or sid in {"1", "Heading1"}:
            heading1_ids.add(sid)
            if ppr is not None and ppr.find(qn("w:pageBreakBefore")) is not None:
                heading1_style_has_page_break = True

    heading1_paragraphs: list[dict[str, Any]] = []
    for idx, p in enumerate(doc.paragraphs):
        ppr = p._p.find(qn("w:pPr"))
        pstyle = ppr.find(qn("w:pStyle")) if ppr is not None else None
        sid = pstyle.get(qn("w:val")) if pstyle is not None else ""
        sname = (p.style.name or "").lower() if p.style else ""
        if sid in heading1_ids or sname == "heading 1":
            has_pb = bool(heading1_style_has_page_break or (ppr is not None and ppr.find(qn("w:pageBreakBefore")) is not None))
            prev_empty = idx > 0 and not doc.paragraphs[idx - 1].text.strip()
            heading1_paragraphs.append(
                {"index": idx, "text": p.text.strip(), "pageBreakBefore": has_pb, "preceded_by_empty_para": prev_empty}
            )

    # 3. Inspect inline images (body & tables)
    images_info: list[dict[str, Any]] = []
    for extent in doc.element.body.findall(f".//{{{WP_NS}}}extent"):
        cx = int(extent.get("cx") or 0)
        cy = int(extent.get("cy") or 0)
        in_table = False
        parent = extent.getparent()
        while parent is not None:
            if parent.tag == qn("w:tc"):
                in_table = True
                break
            parent = parent.getparent()
        images_info.append(
            {
                "width_cm": round(cx / EMU_PER_CM, 2),
                "height_cm": round(cy / EMU_PER_CM, 2),
                "aspect_ratio": round(cx / cy, 3) if cy else 0,
                "fits_content_width": cx <= content_w_emu + 5000,
                "in_table_cell": in_table,
            }
        )

    # 4. Inspect tables, merges, continuation labels & repeated headers
    all_texts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    continuation_labels = [t for t in all_texts if "续表" in t]

    tables_summary: list[dict[str, Any]] = []
    for ti, tbl in enumerate(doc.tables):
        grid_spans = [int(gs.get(qn("w:val")) or 1) for gs in tbl._tbl.findall(".//" + qn("w:gridSpan"))]
        has_vmerge = bool(tbl._tbl.findall(".//" + qn("w:vMerge")))
        has_tbl_header = bool(tbl._tbl.findall(".//" + qn("w:tblHeader")))
        row0 = []
        if tbl.rows:
            seen: set[object] = set()
            for c in tbl.rows[0].cells:
                if c._tc not in seen:
                    seen.add(c._tc)
                    row0.append(c.text.strip()[:30])
        tables_summary.append(
            {
                "table_index": ti,
                "rows": len(tbl.rows),
                "cols": len(tbl.columns),
                "max_gridSpan": max(grid_spans, default=1),
                "has_vMerge": has_vmerge,
                "has_tblHeader": has_tbl_header,
                "row0": row0,
            }
        )

    return {
        "ok": True,
        "file": str(path),
        "content_width_cm": round(content_w_emu / EMU_PER_CM, 2),
        "has_numbering_xml": has_numbering_xml,
        "multilevel_formats": multilevel_formats[:6],
        "bound_pstyles": bound_pstyles[:6],
        "heading_styles_with_numpr": heading_styles_with_numpr,
        "heading1_style_has_page_break": heading1_style_has_page_break,
        "heading1_paragraphs": heading1_paragraphs,
        "images": images_info,
        "table_count": len(doc.tables),
        "continuation_labels": continuation_labels,
        "tables": tables_summary,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify Batch 2 DOCX artifacts (read-only).")
    parser.add_argument("docx_path", help="Path to .docx file")
    args = parser.parse_args()
    report = inspect_batch2(Path(args.docx_path).expanduser().resolve())
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main())
