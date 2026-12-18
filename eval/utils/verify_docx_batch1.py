#!/usr/bin/env python3
"""Read-only verification script for Batch 1 DOCX outputs (used by Grader)."""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
from pathlib import Path
from typing import Any

import docx
from docx.oxml.ns import qn

THEME_ATTRS = (
    qn("w:asciiTheme"),
    qn("w:hAnsiTheme"),
    qn("w:eastAsiaTheme"),
    qn("w:csTheme"),
)


def inspect_docx_for_grading(path: Path) -> dict[str, Any]:
    if not path.is_file():
        return {"ok": False, "error": f"File not found: {path}"}
    if not zipfile.is_zipfile(path):
        return {"ok": False, "error": f"Not a valid ZIP/DOCX archive: {path}"}

    doc = docx.Document(str(path))
    full_body_text = "\n".join(p.text for p in doc.paragraphs)
    all_table_texts: list[str] = []
    table_cells_map: dict[str, str] = {}
    for ti, tbl in enumerate(doc.tables):
        for ri, row in enumerate(tbl.rows):
            seen: set[object] = set()
            for ci, cell in enumerate(row.cells):
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                txt = cell.text.strip()
                all_table_texts.append(txt)
                table_cells_map[f"tbl_{ti}_r{ri}_c{ci}"] = txt

    combined_text = full_body_text + "\n" + "\n".join(all_table_texts)

    # Check styles.xml explicit locking & theme drift
    styles_root = doc.styles.element
    theme_refs_in_styles = 0
    for rf in styles_root.findall(".//" + qn("w:rFonts")):
        for attr in THEME_ATTRS:
            if attr in rf.attrib:
                theme_refs_in_styles += 1

    theme_refs_in_body = 0
    for rf in doc.element.body.findall(".//" + qn("w:rFonts")):
        for attr in THEME_ATTRS:
            if attr in rf.attrib:
                theme_refs_in_body += 1

    core_name_map = {
        "normal": "Normal",
        "body text": "BodyText",
        "body text indent": "BodyTextIndent",
        "heading 1": "Heading1",
        "heading 2": "Heading2",
        "heading 3": "Heading3",
    }
    core_styles: dict[str, dict[str, Any]] = {}
    qformat_styles: list[str] = []
    for st in styles_root.findall(qn("w:style")):
        if st.get(qn("w:type")) != "paragraph":
            continue
        sid = st.get(qn("w:styleId")) or ""
        nm_el = st.find(qn("w:name"))
        sname = (nm_el.get(qn("w:val")) or "") if nm_el is not None else ""
        is_qfmt = st.find(qn("w:qFormat")) is not None
        if is_qfmt:
            qformat_styles.append(f"{sid}({sname})" if sname else sid)
        canonical = core_name_map.get(sname.lower()) or (sid if sid in set(core_name_map.values()) else None)
        if canonical:
            rpr = st.find(qn("w:rPr"))
            ppr = st.find(qn("w:pPr"))
            rf = rpr.find(qn("w:rFonts")) if rpr is not None else None
            sz = rpr.find(qn("w:sz")) if rpr is not None else None
            sp = ppr.find(qn("w:spacing")) if ppr is not None else None
            ind = ppr.find(qn("w:ind")) if ppr is not None else None
            core_styles[canonical] = {
                "style_id": sid,
                "name": sname,
                "qFormat": is_qfmt,
                "eastAsia": rf.get(qn("w:eastAsia")) if rf is not None else None,
                "ascii": rf.get(qn("w:ascii")) if rf is not None else None,
                "size_pt": int(sz.get(qn("w:val"))) / 2 if sz is not None and sz.get(qn("w:val")) else None,
                "line": sp.get(qn("w:line")) if sp is not None else None,
                "firstLineChars": ind.get(qn("w:firstLineChars")) if ind is not None else None,
            }

    # Check table 1 & table 2 content paragraphs & inherited run styling
    cell_paragraph_stats: dict[str, Any] = {}
    for ti in (1, 2):
        if ti < len(doc.tables) and len(doc.tables[ti].rows) > 1:
            cell = doc.tables[ti].rows[1].cells[0]
            non_empty_ps = [p for p in cell.paragraphs if p.text.strip()]
            has_rpr = all(
                bool(p._p.findall(".//" + qn("w:rPr"))) or bool(p.style and p.style.name)
                for p in non_empty_ps
            )
            cell_paragraph_stats[f"tbl_{ti}_r1_c0"] = {
                "non_empty_paragraphs": len(non_empty_ps),
                "total_chars": sum(len(p.text.strip()) for p in non_empty_ps),
                "has_style_or_rpr": has_rpr,
            }

    sec0 = doc.sections[0] if doc.sections else None
    margins_cm = (
        {
            "top": round(sec0.top_margin.cm, 2) if sec0.top_margin else None,
            "bottom": round(sec0.bottom_margin.cm, 2) if sec0.bottom_margin else None,
            "left": round(sec0.left_margin.cm, 2) if sec0.left_margin else None,
            "right": round(sec0.right_margin.cm, 2) if sec0.right_margin else None,
        }
        if sec0
        else {}
    )

    return {
        "ok": True,
        "file": str(path),
        "paragraph_count": len(doc.paragraphs),
        "table_count": len(doc.tables),
        "section_count": len(doc.sections),
        "margins_cm": margins_cm,
        "has_cover_title": ("中 北 大 学" in combined_text or "中北大学" in combined_text) and ("毕业设计开题报告" in combined_text),
        "has_instruction_page_leftover": "开题报告填写要求" in combined_text,
        "has_appendix_leftover": "附件：参考文献注释格式" in combined_text or "纳米粒子的控制生长" in combined_text,
        "has_xxx_placeholder_leftover": "××××" in combined_text,
        "theme_refs_in_styles": theme_refs_in_styles,
        "theme_refs_in_body": theme_refs_in_body,
        "qformat_styles": qformat_styles,
        "core_styles": core_styles,
        "cell_paragraph_stats": cell_paragraph_stats,
        "cover_fields_preview": {
            k: v for k, v in table_cells_map.items() if k.startswith("tbl_0_") and v
        },
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify Batch 1 DOCX artifacts (read-only).")
    parser.add_argument("docx_path", help="Path to .docx file to verify")
    args = parser.parse_args()
    report = inspect_docx_for_grading(Path(args.docx_path).expanduser().resolve())
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main())
