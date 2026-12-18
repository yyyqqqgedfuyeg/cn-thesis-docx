"""Render a .docx file into a clean, self-contained HTML preview for the Eval Viewer."""

from __future__ import annotations

import html
from pathlib import Path

import docx
from docx.oxml.ns import qn


def _has_page_break(p_el) -> bool:
    ppr = p_el.find(qn("w:pPr"))
    if ppr is not None and (ppr.find(qn("w:pageBreakBefore")) is not None or ppr.find(qn("w:sectPr")) is not None):
        return True
    for br in p_el.findall(".//" + qn("w:br")):
        if br.get(qn("w:type")) in (None, "page"):
            return True
    return False


def _para_align(p_el) -> str:
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        return ""
    jc = ppr.find(qn("w:jc"))
    if jc is None:
        return ""
    val = (jc.get(qn("w:val")) or "").lower()
    if val in ("center", "right", "both", "justify"):
        return "justify" if val == "both" else val
    return ""


def _render_paragraph(p, *, in_table: bool = False) -> str:
    txt = html.escape(p.text or "")
    style_name = (p.style.name if p.style else "") or ""
    align = _para_align(p._p)
    style_attr = f' style="text-align:{align};"' if align else ""

    parts: list[str] = []
    if not in_table and _has_page_break(p._p):
        parts.append('<div class="docx-page-break"><span>分页符 / Page Break</span></div>')

    if not txt.strip():
        if in_table:
            return ""
        return "".join(parts) + '<p class="docx-p docx-empty">&nbsp;</p>'

    lower = style_name.lower()
    if lower.startswith("heading 1") or "标题 1" in style_name:
        parts.append(f'<h2 class="docx-h1"{style_attr}>{txt}</h2>')
    elif lower.startswith("heading 2") or "标题 2" in style_name:
        parts.append(f'<h3 class="docx-h2"{style_attr}>{txt}</h3>')
    elif lower.startswith("heading 3") or "标题 3" in style_name:
        parts.append(f'<h4 class="docx-h3"{style_attr}>{txt}</h4>')
    else:
        cls = "docx-cell-p" if in_table else "docx-p"
        parts.append(f'<p class="{cls}"{style_attr}>{txt}</p>')
    return "".join(parts)


def _render_table(tbl) -> str:
    rows_html: list[str] = []
    for row in tbl.rows:
        cells_html: list[str] = []
        seen: set[object] = set()
        for cell in row.cells:
            tc = cell._tc
            if tc in seen:
                continue
            seen.add(tc)
            tcpr = tc.find(qn("w:tcPr"))
            colspan = 1
            if tcpr is not None:
                gs = tcpr.find(qn("w:gridSpan"))
                if gs is not None and gs.get(qn("w:val")):
                    try:
                        colspan = max(1, int(gs.get(qn("w:val"))))
                    except ValueError:
                        colspan = 1
            span_attr = f' colspan="{colspan}"' if colspan > 1 else ""
            inner = "".join(_render_paragraph(p, in_table=True) for p in cell.paragraphs) or "&nbsp;"
            cells_html.append(f"<td{span_attr}>{inner}</td>")
        rows_html.append(f"<tr>{''.join(cells_html)}</tr>")
    return f'<table class="docx-tbl"><tbody>{"".join(rows_html)}</tbody></table>'


def render_docx_to_html(path: Path) -> str:
    """Convert a .docx file into a lightweight HTML preview fragment."""
    try:
        doc = docx.Document(str(path))
    except Exception as exc:
        return f'<div class="docx-err">无法解析 DOCX 预览：{html.escape(str(exc))}</div>'

    sec0 = doc.sections[0] if doc.sections else None
    margin_info = ""
    if sec0 and sec0.top_margin and sec0.left_margin:
        margin_info = (
            f"页边距：上 {sec0.top_margin.cm:.2f}cm / 下 {sec0.bottom_margin.cm:.2f}cm / "
            f"左 {sec0.left_margin.cm:.2f}cm / 右 {sec0.right_margin.cm:.2f}cm"
        )

    header_bar = (
        f'<div class="docx-meta-bar">'
        f"<span>段落：{len(doc.paragraphs)}</span>"
        f"<span>表格：{len(doc.tables)}</span>"
        f"<span>节：{len(doc.sections)}</span>"
        + (f"<span>{margin_info}</span>" if margin_info else "")
        + "</div>"
    )

    body_blocks: list[str] = []
    p_idx = 0
    t_idx = 0
    for child in doc.element.body:
        tag = child.tag.split("}")[-1]
        if tag == "p" and p_idx < len(doc.paragraphs):
            body_blocks.append(_render_paragraph(doc.paragraphs[p_idx]))
            p_idx += 1
        elif tag == "tbl" and t_idx < len(doc.tables):
            body_blocks.append(_render_table(doc.tables[t_idx]))
            t_idx += 1

    return f'<div class="docx-paper">{header_bar}<div class="docx-body">{"".join(body_blocks)}</div></div>'
