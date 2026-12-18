"""Template cleaning: preserve cover/margins/headers, strip example body/placeholders."""

from __future__ import annotations

import re
from typing import Any

from docx.document import Document as DocxDocument
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .cross_ref_ops import enable_update_fields_on_open
from .xml_utils import (
    paragraph_has_break,
    remove_elements,
    set_paragraph_text_preserving_style,
)

_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

_PLACEHOLDER_PATTERNS = (
    re.compile(r"[×xX]{3,}"),
    re.compile(r"[*＊]{3,}"),
    re.compile(r"（[^）]*(?:小\s*4|小四|小三|小五|三号|四号|宋体|黑体|楷体|Times\s*New\s*Roman|倍行间?距|放不下|前面校外|示例|范例|模板有规范|指导教师)[^）]*）"),
    re.compile(r"\([^)]*(?:示例|模板有规范|字数|放不下|设计实施过程中)[^)]*\)"),
)

_PARTIAL_HINT_PATTERNS = (
    re.compile(r"XXX方向[^\n]*"),
    re.compile(r"（[^）]*(?:放不下|前面校外|示例|范例|模板有规范)[^）]*）"),
    re.compile(r"张三\s+李四"),
)

# Inline formatting/instruction hints embedded in thesis templates (full-width or ASCII parens).
_INLINE_HINT_KEYWORDS = (
    r"宋体|黑体|楷体|仿宋|微软雅黑|Times\s*New\s*Roman|Arial|Cambria|Calibri|"
    r"小?[初一二三四五六七]号|小\s*[345]|倍行间?距|行距|字号|字体|"
    r"格式参照|目录格式|不少于|至少\s*\d+|不能成句|分号分隔|"
    r"注解示例|注释示例|标注示例|格式示例|在图的|在表的|"
    r"示例|范例|填写说明|填写要求|设计实施过程中|重点、典型|放不下|模板有规范|字数"
)
_INLINE_HINT_RE = re.compile(
    rf"(?:（[^）]*(?:{_INLINE_HINT_KEYWORDS})[^）]*）|\([^)]*(?:{_INLINE_HINT_KEYWORDS})[^)]*\))",
    re.IGNORECASE,
)
_PLACEHOLDER_RUN_RE = re.compile(r"[*＊]{3,}|[×xX]{3,}")
_SAMPLE_REF_LINE_RE = re.compile(r"^\s*\[\d+\]\s*[*＊×xX]{3,}")
_DUMMY_CAPTION_RE = re.compile(
    r"^\s*(?:图|表)\s*\d+(?:[-—.]\d+)?\s+.*(?:注解示例|注释示例|标注示例|格式示例|示例|范例)"
)
_DUMMY_CELL_RE = re.compile(
    r"^(?:我是表格|示例表格|表格示例|示例内容?|范例|测试数据?|[*＊×xX…\-\s]+)$"
)
_SKELETON_MARKER_RE = re.compile(
    r"^(?:声\s*明|目\s*录|摘\s*要|Abstract|前\s*言|绪\s*论|第[一二三123]章|参考文献|致\s*谢|附\s*录)\b",
    re.IGNORECASE,
)


def parse_index_ranges(spec: str | None) -> set[int]:
    """Parse '14-26,30-49' into a set of integer indices."""
    if not spec:
        return set()
    indices: set[int] = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            start_s, end_s = part.split("-", 1)
            start, end = int(start_s.strip()), int(end_s.strip())
            indices.update(range(min(start, end), max(start, end) + 1))
        else:
            indices.add(int(part))
    return indices


def parse_cell_specs(spec: str | None) -> list[tuple[int, int, int]]:
    """Parse '1:1:0,2:1:0' into [(table_idx, row_idx, col_idx), ...]."""
    if not spec:
        return []
    result: list[tuple[int, int, int]] = []
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        t_s, r_s, c_s = part.split(":")
        result.append((int(t_s), int(r_s), int(c_s)))
    return result


def _is_heading_paragraph(p) -> bool:
    name = (p.style.name or "").lower() if p.style else ""
    return name.startswith("heading") or "标题" in name


def detect_cover_end_paragraph(doc: DocxDocument) -> int:
    """Heuristically locate the paragraph index ending the cover page (first page/section break)."""
    for idx, p in enumerate(doc.paragraphs):
        if paragraph_has_break(p._p):
            return idx
    return -1


def _has_sect_pr(p_el) -> bool:
    ppr = p_el.find(qn("w:pPr"))
    return ppr is not None and ppr.find(qn("w:sectPr")) is not None


def _has_image(p_el) -> bool:
    return bool(p_el.findall(".//" + qn("w:pict")) or p_el.findall(".//" + qn("w:drawing")))


def _has_field(p_el) -> bool:
    return bool(
        p_el.findall(".//" + qn("w:fldChar"))
        or p_el.findall(".//" + qn("w:fldSimple"))
        or p_el.findall(".//" + qn("w:instrText"))
    )


def _is_underlined_run(r_el) -> bool:
    rpr = r_el.find(qn("w:rPr"))
    if rpr is None:
        return False
    u_el = rpr.find(qn("w:u"))
    if u_el is None:
        return False
    val = (u_el.get(qn("w:val")) or "single").lower()
    return val not in ("none", "0", "false")


def _is_dummy_example_table(tbl) -> bool:
    """Detect dummy placeholder tables (e.g., 2x3 '我是表格') without touching real form tables."""
    non_empty: list[str] = []
    seen_tcs: set[object] = set()
    for row in tbl.rows:
        for cell in row.cells:
            if cell._tc in seen_tcs:
                continue
            seen_tcs.add(cell._tc)
            txt = cell.text.strip()
            if txt:
                non_empty.append(txt)
    if not non_empty:
        return False
    if all(_DUMMY_CELL_RE.match(txt) for txt in non_empty):
        return True
    # Also catch repeated identical short dummy tokens across >= 4 cells (e.g., "示例"/"测试"/"表格")
    if len(non_empty) >= 4 and len(set(non_empty)) == 1 and len(non_empty[0]) <= 8:
        token = non_empty[0]
        if any(k in token for k in ("表格", "示例", "测试", "范例", "占位")):
            return True
    return False


def _is_thesis_skeleton_document(doc: DocxDocument, cover_end: int) -> bool:
    """Return True when the document is a multi-section or thesis skeleton template."""
    if len(doc.sections) >= 2:
        return True
    for p in doc.paragraphs:
        for instr in p._p.findall(".//" + qn("w:instrText")):
            if instr.text and "TOC" in instr.text.upper():
                return True
    markers = 0
    for idx, p in enumerate(doc.paragraphs):
        if idx <= cover_end:
            continue
        txt = p.text.strip()
        if txt and _SKELETON_MARKER_RE.match(txt):
            markers += 1
            if markers >= 2:
                return True
    return False


def _collect_toc_paragraph_roles(doc: DocxDocument) -> dict[object, str]:
    """Identify paragraphs inside native Word TOC fields: 'carrier' (begin/separate/end) or 'entry'."""
    roles: dict[object, str] = {}
    in_toc = False
    depth = 0
    for p in doc.paragraphs:
        p_el = p._p
        flds = p_el.findall(".//" + qn("w:fldChar"))
        instr_txt = " ".join((el.text or "") for el in p_el.findall(".//" + qn("w:instrText")))
        starts_toc = (not in_toc) and bool(flds) and bool(re.search(r"(?:^|\s)TOC(?:\s|$)", instr_txt))
        if starts_toc:
            in_toc = True
            depth = 0
            roles[p_el] = "carrier"
            for fc in flds:
                ftype = fc.get(qn("w:fldCharType"))
                if ftype == "begin":
                    depth += 1
                elif ftype == "end":
                    depth = max(0, depth - 1)
            if depth == 0:
                in_toc = False
            continue
        if in_toc:
            has_boundary = False
            for fc in flds:
                ftype = fc.get(qn("w:fldCharType"))
                if ftype == "begin":
                    depth += 1
                    has_boundary = True
                elif ftype == "separate":
                    has_boundary = True
                elif ftype == "end":
                    depth = max(0, depth - 1)
                    has_boundary = True
            roles[p_el] = "carrier" if has_boundary else "entry"
            if depth == 0:
                in_toc = False
    return roles


def _find_normal_style_id(doc: DocxDocument) -> str:
    for st in doc.styles.element.findall(qn("w:style")):
        if st.get(qn("w:type")) != "paragraph":
            continue
        nm = st.find(qn("w:name"))
        if nm is not None and (nm.get(qn("w:val")) or "").lower() == "normal":
            return st.get(qn("w:styleId")) or "Normal"
    return "Normal"


def _set_paragraph_style_id(p_el, style_id: str) -> None:
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p_el.insert(0, ppr)
    ps = ppr.find(qn("w:pStyle"))
    if ps is None:
        ps = OxmlElement("w:pStyle")
        ppr.insert(0, ps)
    ps.set(qn("w:val"), style_id)


def _strip_inline_hints_preserving_runs(
    p_el,
    *,
    preserve_underline_width: bool = True,
) -> tuple[bool, bool]:
    """Strip inline prompt hints & placeholder stars across runs.

    Returns (modified, preserved_underline).
    When stripped characters live inside an underlined run (<w:u>), they are replaced
    with equivalent-width spaces inside that underlined run so the visual underline bar
    keeps its exact length.
    """
    # Gather direct <w:r> text nodes (skip runs carrying fields or embedded drawings).
    char_map: list[tuple[object, object, int, bool]] = []
    t_chars: dict[object, list[str]] = {}
    t_to_run: dict[object, object] = {}
    full_chars: list[str] = []

    for r in p_el.findall(qn("w:r")):
        if (
            r.find(qn("w:fldChar")) is not None
            or r.find(qn("w:instrText")) is not None
            or r.find(qn("w:pict")) is not None
            or r.find(qn("w:drawing")) is not None
        ):
            continue
        underlined = _is_underlined_run(r)
        for t in r.findall(qn("w:t")):
            txt = t.text or ""
            chars = list(txt)
            t_chars[t] = chars
            t_to_run[t] = r
            for ci, ch in enumerate(chars):
                char_map.append((r, t, ci, underlined))
                full_chars.append(ch)

    if not full_chars:
        return False, False

    full_text = "".join(full_chars)
    spans: list[tuple[int, int]] = []
    for pat in (_INLINE_HINT_RE, _PLACEHOLDER_RUN_RE):
        for m in pat.finditer(full_text):
            spans.append((m.start(), m.end()))
    if not spans:
        return False, False

    # Merge overlapping spans
    spans.sort()
    merged: list[tuple[int, int]] = []
    for s, e in spans:
        if merged and s <= merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], e))
        else:
            merged.append((s, e))

    preserved_underline = False
    has_any_underlined = any(u for _, _, _, u in char_map)

    for s, e in merged:
        for idx in range(s, e):
            _r, t_el, local_ci, underlined = char_map[idx]
            orig_ch = t_chars[t_el][local_ci]
            if underlined and preserve_underline_width:
                t_chars[t_el][local_ci] = "  " if ord(orig_ch) > 127 else " "
                preserved_underline = True
            else:
                t_chars[t_el][local_ci] = ""

    # Apply updated text back to <w:t> elements
    for t_el, chars in t_chars.items():
        new_txt = "".join(chars)
        t_el.text = new_txt
        if new_txt.startswith(" ") or new_txt.endswith(" ") or "  " in new_txt:
            t_el.set(_XML_SPACE, "preserve")

    # Remove runs that became completely empty (unless underlined or carrying special nodes)
    for r in list(p_el.findall(qn("w:r"))):
        if _is_underlined_run(r):
            continue
        has_special = any(
            child.tag in (qn("w:br"), qn("w:pict"), qn("w:drawing"), qn("w:fldChar"), qn("w:instrText"), qn("w:tab"))
            for child in r
        )
        if has_special:
            continue
        ts = r.findall(qn("w:t"))
        if ts and all(not (t.text or "") for t in ts):
            p_el.remove(r)

    # For non-underlined paragraphs, tidy leftover trailing spaces or placeholder-only punctuation
    if not has_any_underlined:
        rem = "".join(t.text or "" for t in p_el.findall(".//" + qn("w:t")))
        if not rem.strip() or rem.strip() in (";", "；", ".", "。"):
            # Clear all text runs cleanly while keeping pPr and any special nodes (like <w:br>)
            for r in list(p_el.findall(qn("w:r"))):
                has_special = any(
                    child.tag in (qn("w:br"), qn("w:pict"), qn("w:drawing"), qn("w:fldChar"), qn("w:instrText"))
                    for child in r
                )
                if has_special:
                    for t in list(r.findall(qn("w:t"))):
                        r.remove(t)
                else:
                    p_el.remove(r)
        else:
            # Trim trailing whitespace from the final text run(s)
            all_ts = [t for r in p_el.findall(qn("w:r")) for t in r.findall(qn("w:t"))]
            for t in reversed(all_ts):
                txt = t.text or ""
                if not txt:
                    continue
                stripped = txt.rstrip(" \t\u3000")
                t.text = stripped
                if stripped.startswith(" ") or stripped.endswith(" ") or "  " in stripped:
                    t.set(_XML_SPACE, "preserve")
                if stripped:
                    break

    return True, preserved_underline


def _clean_thesis_skeleton(
    doc: DocxDocument,
    *,
    cover_end: int,
) -> dict[str, Any]:
    """Clean a full-thesis skeleton template without damaging cover, sections, TOC, or underlines."""
    removed_paragraphs = 0
    removed_tables: list[str] = []
    stripped_hint_paragraphs = 0
    preserved_underlined_paragraphs = 0
    cleaned_toc_entries = 0
    rebound_paragraphs = 0

    normal_id = _find_normal_style_id(doc)
    toc_roles = _collect_toc_paragraph_roles(doc)

    # Map each paragraph element to its section index (0 = cover, 1 = front matter, >=2 = body)
    p_sec_idx: dict[object, int] = {}
    cur_sec = 0
    for p in doc.paragraphs:
        p_sec_idx[p._p] = cur_sec
        if _has_sect_pr(p._p):
            cur_sec += 1

    # 1. Remove dummy placeholder tables (e.g., "我是表格")
    for t_idx, tbl in enumerate(list(doc.tables)):
        if _is_dummy_example_table(tbl):
            parent = tbl._tbl.getparent()
            if parent is not None:
                parent.remove(tbl._tbl)
                removed_tables.append(f"tbl_{t_idx}")

    # 2. Identify dummy example captions & adjacent body example images (never touch Sec 0 cover logo)
    to_remove: list[object] = []
    to_remove_set: set[object] = set()
    paragraphs = list(doc.paragraphs)

    def _mark_remove(el) -> None:
        if el not in to_remove_set and not _has_sect_pr(el):
            to_remove.append(el)
            to_remove_set.add(el)

    for idx, p in enumerate(paragraphs):
        p_el = p._p
        sec_idx = p_sec_idx.get(p_el, 0)
        if sec_idx == 0 or p_el in toc_roles:
            continue
        txt = p.text.strip()
        if txt and _DUMMY_CAPTION_RE.match(txt):
            _mark_remove(p_el)
            # If this is a dummy figure caption ("图...示例"), also remove the dummy body figure right above it
            if txt.startswith("图"):
                for back in range(idx - 1, max(-1, idx - 3), -1):
                    prev_el = paragraphs[back]._p
                    if p_sec_idx.get(prev_el, 0) == 0 or _has_sect_pr(prev_el):
                        break
                    prev_txt = paragraphs[back].text.strip()
                    if _has_image(prev_el) and not prev_txt:
                        _mark_remove(prev_el)
                        break
                    if prev_txt:
                        break

    # 3. Clean stale placeholder entries inside TOC cached display (preserve begin/separate/end carriers)
    has_toc = bool(toc_roles)
    for p in paragraphs:
        p_el = p._p
        if toc_roles.get(p_el) == "entry":
            txt = p.text.strip()
            if txt and _PLACEHOLDER_RUN_RE.search(txt):
                _mark_remove(p_el)
                cleaned_toc_entries += 1
    if has_toc:
        enable_update_fields_on_open(doc)

    # 4. Run-aware, underline-preserving inline hint & placeholder stripping on all non-TOC paragraphs
    seen_sample_ref = False
    for idx, p in enumerate(paragraphs):
        p_el = p._p
        if p_el in to_remove_set or p_el in toc_roles:
            continue
        orig_txt = p.text
        stripped_txt = orig_txt.strip()

        # Sample reference lines like "[1] ************（宋体、小四...）;"
        if stripped_txt and _SAMPLE_REF_LINE_RE.match(stripped_txt):
            if not seen_sample_ref:
                seen_sample_ref = True
                # Clear into a single clean empty paragraph ready for user's first reference
                for r in list(p_el.findall(qn("w:r"))):
                    p_el.remove(r)
                _set_paragraph_style_id(p_el, normal_id)
                stripped_hint_paragraphs += 1
                rebound_paragraphs += 1
            else:
                _mark_remove(p_el)
            continue

        # Standalone parenthetical instruction paragraph (e.g., "(设计实施过程中的重点、典型编码等)")
        if (
            stripped_txt
            and p_sec_idx.get(p_el, 0) >= 1
            and not _has_image(p_el)
            and not paragraph_has_break(p_el)
            and not _PLACEHOLDER_RUN_RE.search(stripped_txt)
        ):
            without_hints = _INLINE_HINT_RE.sub("", stripped_txt).strip()
            if not without_hints:
                _mark_remove(p_el)
                stripped_hint_paragraphs += 1
                continue

        modified, preserved_u = _strip_inline_hints_preserving_runs(
            p_el, preserve_underline_width=True
        )
        if modified:
            stripped_hint_paragraphs += 1
            if preserved_u:
                preserved_underlined_paragraphs += 1

    removed_paragraphs += remove_elements(to_remove)

    # 5. Fix misplaced heading/Title styles on empty paragraphs or Keywords lines,
    #    and ensure standalone structural headings (目 录 / 参考文献) begin on a fresh page.
    heading_like_names = {"heading 1", "heading 2", "heading 3", "heading 4", "title", "标题1", "标题2", "标题3"}
    for p in doc.paragraphs:
        p_el = p._p
        if p_el in toc_roles:
            continue
        sname = (p.style.name or "").lower() if p.style else ""
        txt = p.text.strip()
        if re.match(r"^(?:参考文献\s*[:：]?|目\s*录)$", txt) and not paragraph_has_break(p_el):
            ppr = p_el.find(qn("w:pPr"))
            if ppr is None:
                ppr = OxmlElement("w:pPr")
                p_el.insert(0, ppr)
            if ppr.find(qn("w:pageBreakBefore")) is None:
                ppr.append(OxmlElement("w:pageBreakBefore"))
        if sname not in heading_like_names:
            continue
        if not txt and not _has_image(p_el):
            _set_paragraph_style_id(p_el, normal_id)
            rebound_paragraphs += 1
        elif re.match(r"^(?:关键词|keywords)\s*[:：]", txt, re.IGNORECASE):
            _set_paragraph_style_id(p_el, normal_id)
            rebound_paragraphs += 1

    # 6. Collapse consecutive blank spacer paragraphs across the document:
    #    - Sec 0/1 (cover & declaration): convert >=2 blank spacer lines into equivalent spaceBefore
    #      on the following paragraph (or 0 spacer lines before pageBreakBefore '目 录'), keeping
    #      vertical layout faithful without leaving multi-line blank filler paragraphs.
    #    - Sec >= 2 (body/back-matter): collapse multiple blanks to 1 clean ready-to-type line.
    body_children = list(doc.element.body)
    collapse_remove: list[object] = []
    empty_run: list[object] = []
    cur_sec = 0
    _MARKER_TAGS = {
        qn("w:bookmarkStart"),
        qn("w:bookmarkEnd"),
        qn("w:permStart"),
        qn("w:permEnd"),
    }

    def _is_collapsible_empty(el) -> bool:
        if el.tag != qn("w:p"):
            return False
        if el in toc_roles or _has_sect_pr(el) or _has_image(el) or _has_field(el):
            return False
        if paragraph_has_break(el):
            return False
        if any(_is_underlined_run(r) for r in el.findall(qn("w:r"))):
            return False
        txt = "".join(t.text or "" for t in el.findall(".//" + qn("w:t"))).strip()
        return not txt

    def _estimate_blank_run_twips(run_els: list[object]) -> int:
        total = 0
        for el in run_els:
            ppr = el.find(qn("w:pPr"))
            sp = ppr.find(qn("w:spacing")) if ppr is not None else None
            line_twips = 320
            if sp is not None:
                rule = sp.get(qn("w:lineRule")) or "auto"
                raw_line = sp.get(qn("w:line"))
                if raw_line and raw_line.isdigit():
                    val = int(raw_line)
                    line_twips = val if rule in ("exact", "atLeast") else max(240, int(round(val * 1.15)))
            total += line_twips
        return total

    def _add_space_before_twips(el, delta_twips: int) -> None:
        if delta_twips <= 0 or el.tag != qn("w:p"):
            return
        ppr = el.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            el.insert(0, ppr)
        sp = ppr.find(qn("w:spacing"))
        if sp is None:
            sp = OxmlElement("w:spacing")
            ppr.append(sp)
        existing = sp.get(qn("w:before"))
        cur = int(existing) if (existing and existing.isdigit()) else 0
        sp.set(qn("w:before"), str(cur + delta_twips))

    for idx, child in enumerate(body_children):
        if child.tag in _MARKER_TAGS:
            continue
        if child.tag == qn("w:p") and _is_collapsible_empty(child):
            empty_run.append(child)
        else:
            if empty_run:
                if cur_sec <= 1:
                    if len(empty_run) >= 2:
                        next_txt = "".join(t.text or "" for t in child.findall(".//" + qn("w:t"))).strip() if child.tag == qn("w:p") else ""
                        next_ppr = child.find(qn("w:pPr")) if child.tag == qn("w:p") else None
                        next_pb = next_ppr is not None and next_ppr.find(qn("w:pageBreakBefore")) is not None
                        if re.match(r"^目\s*录$", next_txt) or next_pb:
                            # Page break handles pagination cleanly; drop all trailing spacer blanks.
                            collapse_remove.extend(empty_run)
                        else:
                            # Replace multi-line vertical filler with exact spaceBefore on next element.
                            _add_space_before_twips(child, _estimate_blank_run_twips(empty_run))
                            collapse_remove.extend(empty_run)
                else:
                    # Keep at most 1 clean ready-to-type empty paragraph under headings/sections
                    if len(empty_run) > 1:
                        collapse_remove.extend(empty_run[1:])
                empty_run = []
            if child.tag == qn("w:p") and _has_sect_pr(child):
                cur_sec += 1

    # Keep 1 clean ready-to-type paragraph at end of final section (e.g. under 附 录), drop excess trailing blanks
    if len(empty_run) > 1:
        collapse_remove.extend(empty_run[1:])

    removed_paragraphs += remove_elements(collapse_remove)

    return {
        "removed_paragraphs": removed_paragraphs,
        "removed_tables": removed_tables,
        "stripped_hint_paragraphs": stripped_hint_paragraphs,
        "preserved_underlined_paragraphs": preserved_underlined_paragraphs,
        "cleaned_toc_entries": cleaned_toc_entries,
        "rebound_paragraphs": rebound_paragraphs,
    }


def clean_template_document(
    doc: DocxDocument,
    *,
    mode: str = "auto",
    keep_before_paragraph: int | None = None,
    keep_headings: bool = False,
    drop_paragraphs: set[int] | None = None,
    clear_cells: list[tuple[int, int, int]] | None = None,
    clear_placeholder_cells: bool = True,
) -> dict[str, Any]:
    """Clean sample text/instructions while preserving cover, margins, headers/footers."""
    removed_paragraphs = 0
    cleared_cells: list[str] = []
    skeleton_stats: dict[str, Any] = {}
    detected_archetype = mode

    if drop_paragraphs:
        targets = [
            doc.paragraphs[idx]._p
            for idx in sorted(drop_paragraphs)
            if 0 <= idx < len(doc.paragraphs) and not _has_sect_pr(doc.paragraphs[idx]._p)
        ]
        removed_paragraphs += remove_elements(targets)
    elif mode == "clear-body":
        cover_end = (
            keep_before_paragraph
            if keep_before_paragraph is not None
            else detect_cover_end_paragraph(doc)
        )
        to_remove = []
        for idx, p in enumerate(doc.paragraphs):
            if idx <= cover_end or _has_sect_pr(p._p):
                continue
            if keep_headings and _is_heading_paragraph(p):
                continue
            to_remove.append(p._p)
        removed_paragraphs += remove_elements(to_remove)
    elif mode == "skeleton":
        cover_end = (
            keep_before_paragraph
            if keep_before_paragraph is not None
            else detect_cover_end_paragraph(doc)
        )
        detected_archetype = "thesis-skeleton"
        skeleton_stats = _clean_thesis_skeleton(doc, cover_end=cover_end)
        removed_paragraphs += skeleton_stats["removed_paragraphs"]
    elif mode == "auto":
        # Auto mode: distinguish structured form-table templates (>=2 real tables),
        # full-thesis skeleton templates, and simple cover-only documents.
        cover_end = (
            keep_before_paragraph
            if keep_before_paragraph is not None
            else detect_cover_end_paragraph(doc)
        )
        real_tables = [tbl for tbl in doc.tables if not _is_dummy_example_table(tbl)]
        if len(real_tables) >= 2:
            detected_archetype = "form-table"
            # Structured form template: remove instruction block & trailing appendix examples.
            to_remove = []
            in_removable = False
            for idx, p in enumerate(doc.paragraphs):
                if idx <= cover_end or _has_sect_pr(p._p):
                    continue
                txt = p.text.strip()
                if any(k in txt for k in ("填写要求", "填写说明", "附件：", "附件:", "参考文献注释格式")):
                    in_removable = True
                elif paragraph_has_break(p._p) and txt:
                    in_removable = False
                if in_removable:
                    to_remove.append(p._p)
            removed_paragraphs += remove_elements(to_remove)
        elif _is_thesis_skeleton_document(doc, cover_end):
            detected_archetype = "thesis-skeleton"
            skeleton_stats = _clean_thesis_skeleton(doc, cover_end=cover_end)
            removed_paragraphs += skeleton_stats["removed_paragraphs"]
        else:
            detected_archetype = "clear-body"
            to_remove = [
                p._p
                for idx, p in enumerate(doc.paragraphs)
                if idx > cover_end
                and not _has_sect_pr(p._p)
                and not (keep_headings and _is_heading_paragraph(p))
            ]
            removed_paragraphs += remove_elements(to_remove)

    # Clear explicitly specified table cells (preserving paragraph/run formatting).
    explicit_set = set(clear_cells or [])
    for t_idx, r_idx, c_idx in sorted(explicit_set):
        if 0 <= t_idx < len(doc.tables):
            tbl = doc.tables[t_idx]
            if 0 <= r_idx < len(tbl.rows) and 0 <= c_idx < len(tbl.rows[r_idx].cells):
                cell = tbl.rows[r_idx].cells[c_idx]
                _clear_cell_preserving_style(cell)
                cleared_cells.append(f"tbl_{t_idx}_r{r_idx}_c{c_idx}")

    # Auto-clear placeholder text inside table cells (e.g., ××××... instructions).
    if clear_placeholder_cells:
        for t_idx, tbl in enumerate(doc.tables):
            seen_tcs: set[object] = set()
            for r_idx, row in enumerate(tbl.rows):
                for c_idx, cell in enumerate(row.cells):
                    tc = cell._tc
                    if tc in seen_tcs or (t_idx, r_idx, c_idx) in explicit_set:
                        continue
                    seen_tcs.add(tc)
                    txt = cell.text.strip()
                    if not txt:
                        continue
                    if any(pat.search(txt) for pat in _PLACEHOLDER_PATTERNS):
                        # If cell has real label prefix (e.g. "软件工程\nXXX方向...") strip only hint lines/fragments.
                        if t_idx == 0 and any(p.search(txt) for p in _PARTIAL_HINT_PATTERNS):
                            _strip_hint_fragments_in_cell(cell)
                        else:
                            _clear_cell_preserving_style(cell)
                        cleared_cells.append(f"tbl_{t_idx}_r{r_idx}_c{c_idx}")

    # Deduplicate consecutive page breaks (e.g., an empty break paragraph immediately followed
    # by another break-bearing paragraph after removing an instruction page -> avoids blank pages).
    removed_paragraphs += _dedupe_consecutive_page_breaks(doc)

    # Trim stray completely-empty trailing phantom columns created by legacy .doc table conversion.
    trimmed_tables = _trim_empty_trailing_columns(doc)

    # Clamp oversized single-page form table row heights so they never spill onto an extra blank page.
    clamped_tables = _clamp_oversized_form_tables(doc)

    return {
        "mode": mode,
        "archetype": detected_archetype,
        "removed_paragraphs": removed_paragraphs,
        "removed_tables": skeleton_stats.get("removed_tables", []),
        "stripped_hint_paragraphs": skeleton_stats.get("stripped_hint_paragraphs", 0),
        "preserved_underlined_paragraphs": skeleton_stats.get("preserved_underlined_paragraphs", 0),
        "cleaned_toc_entries": skeleton_stats.get("cleaned_toc_entries", 0),
        "rebound_paragraphs": skeleton_stats.get("rebound_paragraphs", 0),
        "cleared_cells": cleared_cells,
        "trimmed_phantom_columns": trimmed_tables,
        "clamped_form_tables": clamped_tables,
        "remaining_paragraphs": len(doc.paragraphs),
        "remaining_tables": len(doc.tables),
    }


def _dedupe_consecutive_page_breaks(doc: DocxDocument) -> int:
    """Remove empty page-break paragraphs immediately preceding another page-break paragraph."""
    from docx.oxml.ns import qn

    to_remove = []
    children = list(doc.element.body)
    for idx in range(len(children) - 1):
        cur = children[idx]
        nxt = children[idx + 1]
        if cur.tag != qn("w:p") or nxt.tag != qn("w:p"):
            continue
        cur_txt = "".join(t.text or "" for t in cur.findall(".//" + qn("w:t"))).strip()
        if cur_txt:
            continue
        # Never remove a paragraph carrying a section break (sectPr)
        if cur.find(".//" + qn("w:sectPr")) is not None:
            continue
        if paragraph_has_break(cur) and paragraph_has_break(nxt):
            to_remove.append(cur)
    return remove_elements(to_remove)


def _trim_empty_trailing_columns(doc: DocxDocument) -> list[str]:
    """Remove completely empty phantom trailing column in form tables (common in .doc conversions)."""
    from docx.oxml.ns import qn

    trimmed: list[str] = []
    for t_idx, tbl in enumerate(doc.tables):
        if t_idx == 0:
            # Never alter cover metadata table column grid
            continue
        tbl_el = tbl._tbl
        grid = tbl_el.find(qn("w:tblGrid"))
        if grid is None:
            continue
        grid_cols = grid.findall(qn("w:gridCol"))
        if len(grid_cols) < 2:
            continue

        tr_list = tbl_el.findall(qn("w:tr"))
        if not tr_list:
            continue

        # Check if the rightmost cell of every row is either merged via gridSpan or completely empty
        all_right_empty = True
        has_unmerged_empty_right = False
        for tr in tr_list:
            tcs = tr.findall(qn("w:tc"))
            if not tcs:
                continue
            if len(tcs) == len(grid_cols):
                last_tc = tcs[-1]
                txt = "".join(t.text or "" for t in last_tc.findall(".//" + qn("w:t"))).strip()
                if txt:
                    all_right_empty = False
                    break
                has_unmerged_empty_right = True
            elif len(tcs) < len(grid_cols):
                # Row spans across columns via gridSpan; check total span
                pass
            else:
                all_right_empty = False
                break

        if all_right_empty and has_unmerged_empty_right:
            grid.remove(grid_cols[-1])
            for tr in tr_list:
                tcs = tr.findall(qn("w:tc"))
                if len(tcs) == len(grid_cols):
                    tr.remove(tcs[-1])
                elif tcs:
                    tc_pr = tcs[-1].find(qn("w:tcPr"))
                    gs = tc_pr.find(qn("w:gridSpan")) if tc_pr is not None else None
                    if gs is not None and gs.get(qn("w:val")):
                        new_span = max(1, int(gs.get(qn("w:val"))) - 1)
                        if new_span == 1:
                            tc_pr.remove(gs)
                        else:
                            gs.set(qn("w:val"), str(new_span))
            trimmed.append(f"tbl_{t_idx}")
    return trimmed


def _clamp_oversized_form_tables(doc: DocxDocument) -> list[str]:
    """Ensure 2-row full-page form tables fit cleanly inside usable page height without spilling."""
    from docx.oxml.ns import qn
    from .page_layout import EMU_PER_CM, EMU_PER_TWIP, get_section_content_box

    box = get_section_content_box(doc, 0)
    # Leave ~3.8 cm headroom for the page banner title and mandatory trailing paragraph after last table
    max_tbl_twips = int(round((box.content_height_emu - int(3.8 * EMU_PER_CM)) / EMU_PER_TWIP))
    clamped: list[str] = []

    for t_idx, tbl in enumerate(doc.tables):
        if t_idx == 0 or len(tbl.rows) != 2:
            continue
        trs = tbl._tbl.findall(qn("w:tr"))
        heights: list[tuple[object, int]] = []
        total_twips = 0
        for tr in trs:
            tr_pr = tr.find(qn("w:trPr"))
            tr_h = tr_pr.find(qn("w:trHeight")) if tr_pr is not None else None
            val = int(tr_h.get(qn("w:val"))) if tr_h is not None and tr_h.get(qn("w:val")) else 0
            heights.append((tr_h, val))
            total_twips += val
        if total_twips > max_tbl_twips and heights[1][0] is not None and heights[1][1] > 0:
            new_body_twips = max(2000, max_tbl_twips - heights[0][1])
            heights[1][0].set(qn("w:val"), str(new_body_twips))
            clamped.append(f"tbl_{t_idx}")
        # Trim excessive empty vertical-spacer paragraphs inside signature/form cells so
        # larger body font sizes (e.g., 10.5pt -> 12pt) never push the box past trHeight.
        body_cell = tbl.rows[1].cells[0]
        leading_empty = []
        for p in body_cell.paragraphs:
            if not p.text.strip():
                leading_empty.append(p._p)
            else:
                break
        if len(leading_empty) > 16:
            remove_elements(leading_empty[16:])
    return clamped


def _clear_cell_preserving_style(cell) -> None:
    """Empty a table cell's text while keeping its first paragraph's style & run formatting."""
    if not cell.paragraphs:
        return
    first_p = cell.paragraphs[0]._p
    set_paragraph_text_preserving_style(first_p, "")
    extras = [p._p for p in cell.paragraphs[1:]]
    remove_elements(extras)


def _strip_hint_fragments_in_cell(cell) -> None:
    """Strip inline template hint strings from cover cells while preserving real text & formatting."""
    kept_paragraphs = []
    for p in cell.paragraphs:
        cleaned = p.text
        for pat in _PARTIAL_HINT_PATTERNS:
            cleaned = pat.sub("", cleaned)
        cleaned = cleaned.strip()
        if cleaned:
            set_paragraph_text_preserving_style(p._p, cleaned)
            kept_paragraphs.append(p._p)
        else:
            set_paragraph_text_preserving_style(p._p, "")
    if kept_paragraphs:
        extras = [p._p for p in cell.paragraphs if p._p not in kept_paragraphs]
        remove_elements(extras)
    elif len(cell.paragraphs) > 1:
        remove_elements([p._p for p in cell.paragraphs[1:]])
