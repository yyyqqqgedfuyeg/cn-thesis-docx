"""Word-rendered cross-page table detection and continuation style inspection."""

from __future__ import annotations

import os
import re
import shutil
import subprocess
from pathlib import Path
from typing import Any

import docx
from docx.document import Document as DocxDocument
from docx.oxml.ns import qn

from .word_bridge import export_to_pdf

from ..envelope import resolve_report_dir
from ..errors import DocxCliError, ERR_NOT_IMPLEMENTED

_WS_RE = re.compile(r"\s+")


def _norm(text: str) -> str:
    return _WS_RE.sub("", text or "")


def find_continuation_paragraphs(doc: DocxDocument) -> list[dict[str, Any]]:
    """Return metadata and style descriptors for all '续表*' paragraphs in the document."""
    results: list[dict[str, Any]] = []
    for idx, p in enumerate(doc.paragraphs):
        txt = p.text.strip()
        if not txt.startswith("续表"):
            continue
        ppr = p._p.find(qn("w:pPr"))
        jc_el = ppr.find(qn("w:jc")) if ppr is not None else None
        spacing_el = ppr.find(qn("w:spacing")) if ppr is not None else None
        r0 = p.runs[0] if p.runs else None
        rpr = r0._r.find(qn("w:rPr")) if r0 is not None else None
        rf = rpr.find(qn("w:rFonts")) if rpr is not None else None
        sz = rpr.find(qn("w:sz")) if rpr is not None else None
        bold_el = rpr.find(qn("w:b")) if rpr is not None else None
        results.append(
            {
                "index": idx,
                "text": txt[:60],
                "style": p.style.name if p.style else "",
                "align": jc_el.get(qn("w:val")) if jc_el is not None else None,
                "page_break_before": ppr.find(qn("w:pageBreakBefore")) is not None if ppr is not None else False,
                "keep_next": ppr.find(qn("w:keepNext")) is not None if ppr is not None else False,
                "line": spacing_el.get(qn("w:line")) if spacing_el is not None else None,
                "eastAsia": rf.get(qn("w:eastAsia")) if rf is not None else None,
                "ascii": rf.get(qn("w:ascii")) if rf is not None else None,
                "size_pt": int(sz.get(qn("w:val"))) / 2 if sz is not None and sz.get(qn("w:val")) else None,
                "bold": (bold_el.get(qn("w:val"), "true") != "false") if bold_el is not None else False,
            }
        )
    return results


def _extract_pdf_pages_norm(pdf_path: Path) -> list[str]:
    """Extract per-page whitespace-normalized text from PDF using pdftotext or pypdf."""
    if shutil.which("pdftotext"):
        raw = subprocess.check_output(["pdftotext", str(pdf_path), "-"], text=True, errors="replace")
        pages = raw.split("\x0c")
        if pages and not pages[-1].strip():
            pages = pages[:-1]
        return [_norm(pg) for pg in pages]

    try:
        from pypdf import PdfReader  # type: ignore

        reader = PdfReader(str(pdf_path))
        return [_norm(pg.extract_text() or "") for pg in reader.pages]
    except ImportError as exc:
        raise DocxCliError(
            ERR_NOT_IMPLEMENTED,
            "pdftotext (poppler) or pypdf is required to inspect Word-rendered PDF pages.",
        ) from exc


def _row_fingerprints(row) -> list[str]:
    """Build non-trivial normalized substrings from cells of a table row."""
    seen: set[object] = set()
    parts: list[str] = []
    for cell in row.cells:
        if cell._tc in seen:
            continue
        seen.add(cell._tc)
        n = _norm(cell.text)
        if len(n) >= 2:
            parts.append(n)
    if not parts:
        return []
    combined = "".join(parts)
    fps: list[str] = []
    if len(combined) >= 6:
        fps.append(combined[:24])
    longest = max(parts, key=len)
    if len(longest) >= 4:
        fps.append(longest[:24])
        if len(longest) > 24:
            fps.append(longest[-20:])
    return list(dict.fromkeys(fps))


def _row_matches_page(fps: list[str], page_norm: str) -> bool:
    if not fps:
        return False
    return any(fp in page_norm for fp in fps)


def _table_context_map(doc: DocxDocument) -> list[dict[str, Any]]:
    """Map each table index to its immediately preceding and succeeding non-empty paragraphs."""
    body = doc.element.body
    p_by_el = {p._p: (idx, p) for idx, p in enumerate(doc.paragraphs)}
    t_by_el = {t._tbl: idx for idx, t in enumerate(doc.tables)}

    items: list[tuple[str, int, str]] = []
    for child in body:
        if child in p_by_el:
            p_idx, p = p_by_el[child]
            in_toc = False
            for instr in child.findall(".//" + qn("w:instrText")):
                if "TOC" in (instr.text or "").upper():
                    in_toc = True
                    break
            sname = (p.style.name if p.style else "").lower()
            if sname.startswith("toc"):
                in_toc = True
            txt = p.text.strip()
            if txt and not in_toc:
                items.append(("p", p_idx, txt))
        elif child in t_by_el:
            items.append(("t", t_by_el[child], ""))

    contexts: list[dict[str, Any]] = [{} for _ in doc.tables]
    for pos, (kind, idx, _) in enumerate(items):
        if kind != "t":
            continue
        prev_txt = ""
        for back in range(pos - 1, -1, -1):
            if items[back][0] == "p":
                prev_txt = items[back][2]
                break
        next_txt = ""
        for fwd in range(pos + 1, len(items)):
            if items[fwd][0] == "p":
                next_txt = items[fwd][2]
                break
        contexts[idx] = {"prev_text": prev_txt, "next_text": next_txt}
    return contexts


def _has_vmerge_continue(row) -> bool:
    for tc in row._tr.findall(qn("w:tc")):
        tcpr = tc.find(qn("w:tcPr"))
        if tcpr is None:
            continue
        vm = tcpr.find(qn("w:vMerge"))
        if vm is not None and vm.get(qn("w:val")) != "restart":
            return True
    return False


def _find_first_page(fps: list[str], pages_norm: list[str], start_page: int, max_lookahead: int | None = None) -> int | None:
    if not fps:
        return None
    end = len(pages_norm) if max_lookahead is None else min(len(pages_norm), start_page + max_lookahead)
    for pg in range(start_page, end):
        if _row_matches_page(fps, pages_norm[pg]):
            return pg
    return None


def probe_cross_page_tables(
    docx_path: str | Path,
    document: DocxDocument | None = None,
    *,
    report_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Export docx via local MS Word and detect any tables spanning multiple PDF pages."""
    src = Path(docx_path).expanduser().resolve()
    doc = document or docx.Document(str(src))
    continuations = find_continuation_paragraphs(doc)
    contexts = _table_context_map(doc)

    # Export inside the workspace report directory so macOS Word sandbox never prompts on /var/folders
    tmp_dir = resolve_report_dir(report_dir=report_dir, context_path=src)
    created_tmp_dir = not tmp_dir.exists()
    tmp_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = tmp_dir / f"_probe_{os.getpid()}.pdf"
    try:
        export_to_pdf(src, pdf_path, refresh_fields=False)
        pages_norm = _extract_pdf_pages_norm(pdf_path)
    finally:
        if pdf_path.is_file():
            try:
                pdf_path.unlink()
            except OSError:
                pass
        if created_tmp_dir:
            try:
                tmp_dir.rmdir()
            except OSError:
                pass

    total_pages = len(pages_norm)
    cursor_page = 0
    table_reports: list[dict[str, Any]] = []
    unsplit_cross_page: list[dict[str, Any]] = []

    for t_idx, tbl in enumerate(doc.tables):
        ctx = contexts[t_idx]
        prev_norm = _norm(ctx.get("prev_text", ""))
        next_norm = _norm(ctx.get("next_text", ""))
        prev_fp = [prev_norm[:24]] if len(prev_norm) >= 4 else []

        # Advance lower bound using preceding paragraph if matched ahead of cursor
        if prev_fp:
            p_pg = _find_first_page(prev_fp, pages_norm, cursor_page)
            if p_pg is not None:
                cursor_page = p_pg

        rows = tbl.rows
        if not rows:
            continue

        # Locate each row monotonically starting from cursor_page
        row_pages: list[int] = []
        row_cursor = cursor_page
        for r_idx, row in enumerate(rows):
            fps = _row_fingerprints(row)
            if r_idx == 0 and len(rows) > 1:
                # Combine row 0 + row 1 if row 0 is a repeated generic header
                r1_fps = _row_fingerprints(rows[1])
                matched = _find_first_page(r1_fps or fps, pages_norm, row_cursor)
                if matched is not None and fps:
                    # Check if row 0 appeared on the previous page (e.g., header at bottom of page)
                    if matched > row_cursor and _row_matches_page(fps, pages_norm[matched - 1]) and (
                        not prev_fp or _row_matches_page(prev_fp, pages_norm[matched - 1])
                    ):
                        matched = matched - 1
            else:
                matched = _find_first_page(fps, pages_norm, row_cursor, max_lookahead=3)
                if matched is None:
                    matched = _find_first_page(fps, pages_norm, row_cursor)

            if matched is not None:
                row_cursor = matched
                row_pages.append(matched)
            else:
                row_pages.append(row_cursor)

        start_pg = min(row_pages)
        end_pg = max(row_pages)
        cursor_page = end_pg

        spans_pages = end_pg > start_pg
        already_split_next = ctx.get("next_text", "").startswith("续表")

        entry: dict[str, Any] = {
            "table_index": t_idx,
            "caption": ctx.get("prev_text", "")[:60],
            "rows": len(rows),
            "cols": len(tbl.columns),
            "start_page": start_pg + 1,
            "end_page": end_pg + 1,
            "spans_pages": spans_pages,
            "already_followed_by_continuation": already_split_next,
        }

        if spans_pages and not already_split_next:
            # Find first row index that moved onto a later page than start_pg
            split_row = next((i for i, pg in enumerate(row_pages) if pg > start_pg), len(rows) - 1)
            suggested_after = max(0, split_row - 1)
            entry["suggested_split_after_row"] = suggested_after
            entry["vmerge_across_split"] = (
                _has_vmerge_continue(rows[suggested_after + 1]) if suggested_after + 1 < len(rows) else False
            )
            unsplit_cross_page.append(entry)

        table_reports.append(entry)

    return {
        "word_pages": total_pages,
        "total_tables": len(doc.tables),
        "existing_continuation_count": len(continuations),
        "continuation_style": (
            {k: v for k, v in continuations[0].items() if k not in ("index", "text")}
            if continuations
            else None
        ),
        "unsplit_cross_page_count": len(unsplit_cross_page),
        "unsplit_cross_page_tables": unsplit_cross_page,
        "tables": table_reports,
    }
