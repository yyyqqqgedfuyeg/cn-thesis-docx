"""Subcommand: inspect (batch paginated inspection of outline, styles, paragraphs, tables)."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

import docx
from docx.oxml.ns import qn

from ..core.cross_page_probe import probe_cross_page_tables
from ..core.xml_utils import THEME_FONT_ATTRS, paragraph_has_break
from ..envelope import MAX_STDOUT_CHARS, build_success, write_workspace_report
from ..errors import DocxCliError, ERR_FILE_NOT_FOUND, ERR_INVALID_ARGS


def _inspect_outline(document: docx.Document, *, offset: int = 0) -> list[dict[str, Any]]:
    outline: list[dict[str, Any]] = []
    for idx, p in enumerate(document.paragraphs):
        txt = p.text.strip()
        if not txt:
            continue
        style_name = p.style.name if p.style else ""
        ppr = p._p.find(qn("w:pPr"))
        outline_lvl = ppr.find(qn("w:outlineLvl")) if ppr is not None else None
        is_heading = (
            style_name.lower().startswith("heading")
            or "标题" in style_name
            or outline_lvl is not None
        )
        if is_heading:
            level = int(outline_lvl.get(qn("w:val"))) + 1 if outline_lvl is not None else None
            outline.append({"index": idx, "style": style_name, "level": level, "text": txt[:80]})
    return outline[max(0, offset) :]


def _heading_level(p) -> int | None:
    style_name = (p.style.name or "") if p.style else ""
    ppr = p._p.find(qn("w:pPr"))
    outline_lvl = ppr.find(qn("w:outlineLvl")) if ppr is not None else None
    if outline_lvl is not None and outline_lvl.get(qn("w:val")):
        return int(outline_lvl.get(qn("w:val"))) + 1
    lower = style_name.lower()
    for lvl in (1, 2, 3, 4):
        if lower == f"heading {lvl}" or f"标题 {lvl}" in style_name or f"标题{lvl}" in style_name:
            return lvl
    return None


def _section_slice(document: docx.Document, section_keyword: str) -> list[tuple[int, object]]:
    """Return (index, paragraph) pairs belonging to the first heading matching `section_keyword`."""
    start_idx = None
    start_lvl = None
    for idx, p in enumerate(document.paragraphs):
        lvl = _heading_level(p)
        if lvl is not None and section_keyword in p.text:
            start_idx = idx
            start_lvl = lvl
            break
    if start_idx is None:
        return []
    result: list[tuple[int, object]] = []
    for idx in range(start_idx, len(document.paragraphs)):
        p = document.paragraphs[idx]
        if idx > start_idx:
            lvl = _heading_level(p)
            if lvl is not None and start_lvl is not None and lvl <= start_lvl:
                break
        result.append((idx, p))
    return result


def _search_keyword(document: docx.Document, query: str, *, limit: int) -> dict[str, Any]:
    """Search for a keyword/phrase across body paragraphs and table cells."""
    body_hits: list[dict[str, Any]] = []
    for idx, p in enumerate(document.paragraphs):
        txt = p.text
        pos = txt.find(query)
        if pos != -1:
            start = max(0, pos - 20)
            snippet = txt[start : pos + len(query) + 40].replace("\n", " ")
            body_hits.append(
                {
                    "index": idx,
                    "style": p.style.name if p.style else "",
                    "snippet": snippet,
                }
            )
            if len(body_hits) >= limit:
                break

    table_hits: list[dict[str, Any]] = []
    for t_idx, tbl in enumerate(document.tables):
        for r_idx, row in enumerate(tbl.rows):
            seen: set[object] = set()
            for c_idx, cell in enumerate(row.cells):
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                txt = cell.text
                pos = txt.find(query)
                if pos != -1:
                    start = max(0, pos - 20)
                    snippet = txt[start : pos + len(query) + 40].replace("\n", " ")
                    table_hits.append(
                        {
                            "table_index": t_idx,
                            "row": r_idx,
                            "col": c_idx,
                            "snippet": snippet,
                        }
                    )
                    if len(table_hits) >= limit:
                        break
            if len(table_hits) >= limit:
                break
        if len(table_hits) >= limit:
            break

    return {
        "query": query,
        "body_match_count": len(body_hits),
        "table_match_count": len(table_hits),
        "body_matches": body_hits,
        "table_matches": table_hits,
    }


def _inspect_paragraphs(
    document: docx.Document,
    *,
    offset: int,
    limit: int,
    include_empty: bool,
    section: str | None = None,
) -> dict[str, Any]:
    source = (
        _section_slice(document, section)
        if section
        else list(enumerate(document.paragraphs))
    )
    rows: list[dict[str, Any]] = []
    for idx, p in source:
        txt = p.text.strip()
        if not include_empty and not txt and not paragraph_has_break(p._p):
            continue
        rows.append(
            {
                "index": idx,
                "style": p.style.name if p.style else "",
                "has_break": paragraph_has_break(p._p),
                "text": txt[:60],
            }
        )
    safe_offset = max(0, offset)
    safe_limit = max(0, limit)
    sliced = rows[safe_offset : safe_offset + safe_limit]
    has_more = (safe_offset + len(sliced)) < len(rows)
    return {
        "total_paragraphs": len(document.paragraphs),
        "section_filter": section,
        "matched_count": len(rows),
        "offset": safe_offset,
        "limit": safe_limit,
        "returned": len(sliced),
        "has_more": has_more,
        "next_offset": (safe_offset + len(sliced)) if has_more else None,
        "items": sliced,
    }


def _inspect_tables(document: docx.Document, *, offset: int, limit: int) -> dict[str, Any]:
    total = len(document.tables)
    safe_offset = max(0, offset)
    safe_limit = max(0, limit)
    tables_info: list[dict[str, Any]] = []
    for t_idx in range(safe_offset, min(total, safe_offset + safe_limit)):
        tbl = document.tables[t_idx]
        rows_preview: list[list[str]] = []
        for row in tbl.rows[:3]:
            seen: set[object] = set()
            cells: list[str] = []
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                cells.append(cell.text.strip().replace("\n", " ")[:30])
            rows_preview.append(cells)
        tables_info.append(
            {
                "table_index": t_idx,
                "rows": len(tbl.rows),
                "cols": len(tbl.columns),
                "preview": rows_preview,
            }
        )
    has_more = (safe_offset + len(tables_info)) < total
    return {
        "total_tables": total,
        "offset": safe_offset,
        "limit": safe_limit,
        "returned": len(tables_info),
        "has_more": has_more,
        "next_offset": (safe_offset + len(tables_info)) if has_more else None,
        "items": tables_info,
    }


def _inspect_styles(
    document: docx.Document,
    *,
    offset: int,
    limit: int,
    all_styles: bool = False,
) -> dict[str, Any]:
    styles_root = document.styles.element
    used_style_ids: set[str] = set()
    for p in document.paragraphs:
        ppr = p._p.find(qn("w:pPr"))
        ps = ppr.find(qn("w:pStyle")) if ppr is not None else None
        if ps is not None and ps.get(qn("w:val")):
            used_style_ids.add(ps.get(qn("w:val")))
    core_ids = {"Normal", "BodyText", "BodyTextIndent", "Heading1", "Heading2", "Heading3", "1", "2", "3", "a"}

    rows: list[dict[str, Any]] = []
    for st in styles_root.findall(qn("w:style")):
        if st.get(qn("w:type")) != "paragraph":
            continue
        qformat = st.find(qn("w:qFormat")) is not None
        sid = st.get(qn("w:styleId")) or ""
        nm_el = st.find(qn("w:name"))
        sname = (nm_el.get(qn("w:val")) or "") if nm_el is not None else ""
        if not all_styles and sid not in core_ids and sid not in used_style_ids:
            continue
        rpr = st.find(qn("w:rPr"))
        ppr = st.find(qn("w:pPr"))
        rfonts = rpr.find(qn("w:rFonts")) if rpr is not None else None
        sz = rpr.find(qn("w:sz")) if rpr is not None else None
        spacing = ppr.find(qn("w:spacing")) if ppr is not None else None
        has_theme = bool(rfonts is not None and any(a in rfonts.attrib for a in THEME_FONT_ATTRS))
        rows.append(
            {
                "style_id": sid,
                "name": sname,
                "in_use": sid in used_style_ids,
                "qFormat": qformat,
                "eastAsia": rfonts.get(qn("w:eastAsia")) if rfonts is not None else None,
                "ascii": rfonts.get(qn("w:ascii")) if rfonts is not None else None,
                "size_pt": int(sz.get(qn("w:val"))) / 2 if sz is not None and sz.get(qn("w:val")) else None,
                "line": spacing.get(qn("w:line")) if spacing is not None else None,
                "has_theme_drift": has_theme,
            }
        )
    safe_offset = max(0, offset)
    safe_limit = max(0, limit)
    sliced = rows[safe_offset : safe_offset + safe_limit]
    has_more = (safe_offset + len(sliced)) < len(rows)
    return {
        "total_matched": len(rows),
        "all_styles": all_styles,
        "offset": safe_offset,
        "limit": safe_limit,
        "returned": len(sliced),
        "has_more": has_more,
        "next_offset": (safe_offset + len(sliced)) if has_more else None,
        "items": sliced,
    }


def _inspect_sections(document: docx.Document) -> list[dict[str, Any]]:
    sections_info: list[dict[str, Any]] = []
    for i, sec in enumerate(document.sections):
        hdr = " | ".join(p.text.strip() for p in sec.header.paragraphs if p.text.strip())[:60]
        ftr = " | ".join(p.text.strip() for p in sec.footer.paragraphs if p.text.strip())[:60]
        sections_info.append(
            {
                "section": i,
                "margins_cm": {
                    "top": round(sec.top_margin.cm, 2) if sec.top_margin else None,
                    "bottom": round(sec.bottom_margin.cm, 2) if sec.bottom_margin else None,
                    "left": round(sec.left_margin.cm, 2) if sec.left_margin else None,
                    "right": round(sec.right_margin.cm, 2) if sec.right_margin else None,
                },
                "header": hdr,
                "footer": ftr,
            }
        )
    return sections_info


VALID_TARGETS = {"outline", "paragraphs", "tables", "styles", "sections", "cross-page-tables"}
_PAGINATED_TOTAL_KEY = {
    "paragraphs": "matched_count",
    "tables": "total_tables",
    "styles": "total_matched",
}


def _serialized_len(payload: dict[str, Any]) -> int:
    return len(json.dumps(payload, ensure_ascii=False, separators=(",", ":")))


def _update_paginated_meta(section: dict[str, Any], total_key: str, count: int) -> None:
    offset = int(section.get("offset") or 0)
    total = int(section.get(total_key) or 0)
    has_more = (offset + count) < total
    section["returned"] = count
    section["has_more"] = has_more
    section["next_offset"] = (offset + count) if has_more else None


def _fit_search_to_budget(payload: dict[str, Any], max_chars: int = MAX_STDOUT_CHARS) -> None:
    data = payload.get("data")
    if not isinstance(data, dict) or not isinstance(data.get("search"), dict):
        return
    if _serialized_len(payload) <= max_chars:
        return

    search = data["search"]
    body = list(search.get("body_matches") or [])
    tables = list(search.get("table_matches") or [])
    orig_body = len(body)
    orig_tables = len(tables)
    warnings = list(payload.get("warnings") or [])
    note_idx = len(warnings)
    warnings.append("")
    payload["warnings"] = warnings
    search["budget_capped"] = True

    while _serialized_len(payload) > max_chars and (len(body) > 0 or len(tables) > 0):
        body_sz = len(json.dumps(body, ensure_ascii=False, separators=(",", ":")))
        table_sz = len(json.dumps(tables, ensure_ascii=False, separators=(",", ":")))
        if body_sz >= table_sz and body:
            body.pop()
            search["body_matches"] = body
        elif tables:
            tables.pop()
            search["table_matches"] = tables
        else:
            break
        search["returned_body_matches"] = len(body)
        search["returned_table_matches"] = len(tables)
        warnings[note_idx] = (
            f"Search matches auto-sliced to fit {max_chars}-char budget "
            f"(body {len(body)}/{orig_body}, tables {len(tables)}/{orig_tables})."
        )


def _fit_inspect_to_budget(payload: dict[str, Any], max_chars: int = MAX_STDOUT_CHARS) -> None:
    """Dynamically shrink paginated inspect items to fit stdout budget without spilling to disk."""
    if _serialized_len(payload) <= max_chars:
        return

    data = payload.get("data")
    if not isinstance(data, dict):
        return

    if "search" in data:
        _fit_search_to_budget(payload, max_chars=max_chars)
        return

    paginated_keys = [
        key
        for key in ("paragraphs", "tables", "styles")
        if isinstance(data.get(key), dict) and isinstance(data[key].get("items"), list)
    ]
    has_outline_list = isinstance(data.get("outline"), list) and len(data["outline"]) > 1
    if not paginated_keys and not has_outline_list:
        return

    orig_items_map = {k: list(data[k]["items"]) for k in paginated_keys}
    orig_outline = list(data["outline"]) if has_outline_list else []
    outline_capped_info: dict[str, int] = {}
    warnings = list(payload.get("warnings") or [])
    note_idx = len(warnings)
    warnings.append("")
    payload["warnings"] = warnings

    def _refresh_warning() -> None:
        parts: list[str] = []
        if outline_capped_info:
            parts.append(
                f"outline:{outline_capped_info['returned']}/{outline_capped_info['total']}"
                f", next_offset={outline_capped_info['next_offset']}"
            )
        for k in paginated_keys:
            sec = data[k]
            if sec.get("budget_capped"):
                nxt = sec.get("next_offset")
                nxt_hint = f", next_offset={nxt}" if nxt is not None else ""
                parts.append(f"{k}:{sec['returned']}/{len(orig_items_map[k])}{nxt_hint}")
        warnings[note_idx] = (
            f"Auto-sliced to fit {max_chars}-char stdout budget ({'; '.join(parts)}). "
            "Pass --offset <next_offset> (or query a single target) to fetch the next page."
        )

    capped_to_min: set[str] = set()
    while _serialized_len(payload) > max_chars:
        candidates = [
            k for k in paginated_keys if k not in capped_to_min and len(data[k]["items"]) > 1
        ]
        if not candidates:
            break

        # Pick the paginated section currently consuming the most characters
        target_key = max(
            candidates,
            key=lambda k: len(json.dumps(data[k]["items"], ensure_ascii=False, separators=(",", ":"))),
        )
        sec = data[target_key]
        total_key = _PAGINATED_TOTAL_KEY[target_key]
        full_items = orig_items_map[target_key]
        sec["budget_capped"] = True

        # Check whether shrinking this section alone can satisfy max_chars
        sec["items"] = full_items[:1]
        _update_paginated_meta(sec, total_key, 1)
        _refresh_warning()
        if _serialized_len(payload) > max_chars:
            # Even 1 item still exceeds max_chars (likely multiple large targets); keep 1 and shrink others
            capped_to_min.add(target_key)
            continue

        # Binary search for the maximum item count that fits within max_chars
        lo, hi = 1, len(full_items) - 1
        best = 1
        while lo <= hi:
            mid = (lo + hi) // 2
            sec["items"] = full_items[:mid]
            _update_paginated_meta(sec, total_key, mid)
            _refresh_warning()
            if _serialized_len(payload) <= max_chars:
                best = mid
                lo = mid + 1
            else:
                hi = mid - 1

        sec["items"] = full_items[:best]
        _update_paginated_meta(sec, total_key, best)
        _refresh_warning()
        break

    # If still over budget and outline list is present, binary-slice outline to fit without spilling
    if _serialized_len(payload) > max_chars and has_outline_list:
        outline_offset = int(payload.get("_outline_offset") or 0)
        lo, hi = 1, len(orig_outline) - 1
        best = 1
        while lo <= hi:
            mid = (lo + hi) // 2
            data["outline"] = orig_outline[:mid]
            outline_capped_info.update(
                {"returned": mid, "total": len(orig_outline), "next_offset": outline_offset + mid}
            )
            _refresh_warning()
            if _serialized_len(payload) <= max_chars:
                best = mid
                lo = mid + 1
            else:
                hi = mid - 1
        data["outline"] = orig_outline[:best]
        outline_capped_info.update(
            {"returned": best, "total": len(orig_outline), "next_offset": outline_offset + best}
        )
        _refresh_warning()

    payload.pop("_outline_offset", None)
    if not warnings[note_idx]:
        warnings.pop(note_idx)


def handle_inspect(args: argparse.Namespace) -> dict:
    src = Path(args.input).expanduser().resolve()
    if not src.is_file():
        raise DocxCliError(ERR_FILE_NOT_FOUND, f"Document not found: {src}")

    targets = [t.strip() for t in args.targets.split(",") if t.strip()]
    unknown = [t for t in targets if t not in VALID_TARGETS]
    if unknown:
        raise DocxCliError(
            ERR_INVALID_ARGS,
            f"Unsupported inspect target(s): {', '.join(unknown)}. Valid targets: {', '.join(sorted(VALID_TARGETS))}",
        )

    document = docx.Document(str(src))
    data: dict[str, Any] = {}

    if args.query:
        data["search"] = _search_keyword(document, args.query, limit=args.limit)
        summary = (
            f"Searched {args.query!r} in {src.name}: "
            f"{data['search']['body_match_count']} body matches, "
            f"{data['search']['table_match_count']} table matches."
        )
        payload = build_success(action="inspect", summary=summary, data=data)
        _fit_inspect_to_budget(payload)
        return payload

    for target in targets:
        if target == "outline":
            data["outline"] = _inspect_outline(document, offset=args.offset)
        elif target == "paragraphs":
            data["paragraphs"] = _inspect_paragraphs(
                document,
                offset=args.offset,
                limit=args.limit,
                include_empty=args.include_empty,
                section=args.section,
            )
        elif target == "tables":
            data["tables"] = _inspect_tables(document, offset=args.offset, limit=args.limit)
        elif target == "styles":
            data["styles"] = _inspect_styles(
                document,
                offset=args.offset,
                limit=args.limit,
                all_styles=args.all_styles,
            )
        elif target == "sections":
            data["sections"] = _inspect_sections(document)
        elif target == "cross-page-tables":
            probe = probe_cross_page_tables(
                src,
                document=document,
                report_dir=getattr(args, "report_dir", None),
            )
            full_tables = probe.pop("tables", [])
            unsplit_count = int(probe.get("unsplit_cross_page_count") or 0)
            if getattr(args, "detail", False) or unsplit_count > 0:
                report_file = write_workspace_report(
                    {"file": str(src), **probe, "tables": full_tables},
                    action="inspect_cross_page_tables",
                    report_dir=getattr(args, "report_dir", None),
                    context_path=src,
                )
                if report_file is not None:
                    probe["detail_report_path"] = str(report_file)
            data["cross_page_tables"] = probe

    summary = (
        f"Inspected {src.name} ({len(document.paragraphs)} paragraphs, "
        f"{len(document.tables)} tables, {len(document.sections)} sections; targets={','.join(targets)})."
    )
    payload = build_success(action="inspect", summary=summary, data=data)
    if "outline" in data:
        payload["_outline_offset"] = max(0, args.offset)
    _fit_inspect_to_budget(payload)
    payload.pop("_outline_offset", None)
    return payload


def register(subparsers: argparse._SubParsersAction) -> None:
    p = subparsers.add_parser(
        "inspect",
        help="Batch-inspect outline, styles, paginated/section paragraphs, keyword search, tables, sections, and cross-page tables",
    )
    p.add_argument("input", help="Path to .docx document")
    p.add_argument(
        "--targets",
        default="outline,styles,tables",
        help="Comma-separated targets: outline,styles,paragraphs,tables,sections,cross-page-tables (default: outline,styles,tables)",
    )
    p.add_argument("--section", help="Filter paragraphs to the section whose heading contains this text")
    p.add_argument("--query", help="Search keyword/phrase across body paragraphs and table cells")
    p.add_argument("--offset", type=int, default=0, help="Pagination offset for paragraphs/tables/styles (default: 0)")
    p.add_argument("--limit", type=int, default=20, help="Max items returned per target (default: 20)")
    p.add_argument("--include-empty", action="store_true", help="Include empty paragraphs in listing")
    p.add_argument("--all-styles", action="store_true", help="Include unused styles when inspecting styles")
    p.add_argument(
        "--detail",
        action="store_true",
        help="Write full per-table detail JSON for cross-page-tables even when no unsplit tables are found",
    )
    p.set_defaults(handler=handle_inspect, action_name="inspect")
