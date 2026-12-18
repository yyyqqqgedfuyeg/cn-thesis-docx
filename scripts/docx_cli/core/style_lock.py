"""Explicit cross-software style locking (MS Office <-> WPS anti-drift)."""

from __future__ import annotations

from dataclasses import dataclass
import re
from typing import Any

from docx.document import Document as DocxDocument
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .xml_utils import THEME_FONT_ATTRS


_CN_SIZE_MAP: dict[str, float] = {
    "小初号": 36.0,
    "小一号": 24.0,
    "小二号": 18.0,
    "小三号": 15.0,
    "小四号": 12.0,
    "小五号": 9.0,
    "小初": 36.0,
    "小一": 24.0,
    "小二": 18.0,
    "小三": 15.0,
    "小四": 12.0,
    "小4": 12.0,
    "小五": 9.0,
    "小5": 9.0,
    "初号": 42.0,
    "一号": 26.0,
    "二号": 22.0,
    "三号": 16.0,
    "四号": 14.0,
    "五号": 10.5,
    "六号": 7.5,
}
_CN_FONT_CANDIDATES = ("仿宋_GB2312", "楷体_GB2312", "微软雅黑", "宋体", "黑体", "楷体", "仿宋")


@dataclass(frozen=True)
class StyleLockProfile:
    cn_font: str = "宋体"
    en_font: str = "Times New Roman"
    heading_cn_font: str = "黑体"
    heading_en_font: str = "Times New Roman"
    body_size_pt: float = 12.0  # 小四 = 12pt
    line_spacing_multiple: float = 1.5  # 1.5倍行距 = 360/240
    first_line_indent_chars: int = 200  # 2字符 = 200 (1/100 char units)


@dataclass(frozen=True)
class ExtractedStyleSpec:
    style_id: str
    name: str
    cn_font: str
    en_font: str
    size_pt: float
    bold: bool = False
    alignment: str | None = None
    line_multiple: float = 1.5
    space_before_pt: float = 0.0
    space_after_pt: float = 0.0
    first_line_chars: int = 0
    hanging_twips: int = 0
    keep_next: bool = False
    outline_lvl: int | None = None


def _get_or_add(parent, tag: str):
    node = parent.find(qn(tag))
    if node is None:
        node = OxmlElement(tag)
        parent.append(node)
    return node


def _strip_theme_attrs(rfonts) -> int:
    stripped = 0
    for attr in THEME_FONT_ATTRS:
        if attr in rfonts.attrib:
            del rfonts.attrib[attr]
            stripped += 1
    return stripped


def _apply_explicit_rpr(
    rpr,
    *,
    cn_font: str,
    en_font: str,
    size_pt: float | None = None,
    bold: bool | None = None,
) -> int:
    rfonts = _get_or_add(rpr, "w:rFonts")
    stripped = _strip_theme_attrs(rfonts)
    rfonts.set(qn("w:ascii"), en_font)
    rfonts.set(qn("w:hAnsi"), en_font)
    rfonts.set(qn("w:eastAsia"), cn_font)
    rfonts.set(qn("w:cs"), en_font)
    rfonts.set(qn("w:hint"), "eastAsia")

    if size_pt is not None:
        half_pts = str(int(round(size_pt * 2)))
        sz = _get_or_add(rpr, "w:sz")
        sz.set(qn("w:val"), half_pts)
        sz_cs = _get_or_add(rpr, "w:szCs")
        sz_cs.set(qn("w:val"), half_pts)

    if bold is not None:
        b = _get_or_add(rpr, "w:b")
        b_cs = _get_or_add(rpr, "w:bCs")
        if bold:
            b.attrib.pop(qn("w:val"), None)
            b_cs.attrib.pop(qn("w:val"), None)
        else:
            b.set(qn("w:val"), "0")
            b_cs.set(qn("w:val"), "0")
    return stripped


def _apply_explicit_ppr(
    ppr,
    *,
    line_multiple: float,
    space_before_pt: float = 0.0,
    space_after_pt: float = 0.0,
    first_line_chars: int | None = None,
    hanging_twips: int = 0,
    alignment: str | None = None,
    keep_next: bool = False,
    outline_lvl: int | None = None,
) -> None:
    spacing = _get_or_add(ppr, "w:spacing")
    spacing.set(qn("w:before"), str(int(round(space_before_pt * 20))))
    spacing.set(qn("w:after"), str(int(round(space_after_pt * 20))))
    spacing.set(qn("w:line"), str(int(round(line_multiple * 240))))
    spacing.set(qn("w:lineRule"), "auto")

    if alignment:
        jc = _get_or_add(ppr, "w:jc")
        jc.set(qn("w:val"), alignment)

    if hanging_twips > 0:
        ind = _get_or_add(ppr, "w:ind")
        ind.attrib.pop(qn("w:firstLine"), None)
        ind.attrib.pop(qn("w:firstLineChars"), None)
        ind.set(qn("w:left"), str(hanging_twips))
        ind.set(qn("w:hanging"), str(hanging_twips))
    elif first_line_chars is not None:
        ind = _get_or_add(ppr, "w:ind")
        ind.set(qn("w:firstLineChars"), str(first_line_chars))
        if first_line_chars == 0:
            ind.set(qn("w:firstLine"), "0")
        else:
            # Also set fallback twips (~240 twips per 12pt char -> 480 twips for 2 chars)
            ind.set(qn("w:firstLine"), str(int(round(first_line_chars * 2.4))))

    if keep_next:
        _get_or_add(ppr, "w:keepNext")

    if outline_lvl is not None:
        ol = _get_or_add(ppr, "w:outlineLvl")
        ol.set(qn("w:val"), str(outline_lvl))


def _set_quick_style(style_el, *, visible: bool) -> None:
    for tag in ("w:qFormat", "w:semiHidden", "w:unhideWhenUsed"):
        node = style_el.find(qn(tag))
        if node is not None:
            style_el.remove(node)
    if visible:
        style_el.append(OxmlElement("w:qFormat"))
    else:
        style_el.append(OxmlElement("w:semiHidden"))
        style_el.append(OxmlElement("w:unhideWhenUsed"))


def _find_style_by_id_or_name(styles_root, style_id: str, name: str, *, preferred_ids: set[str] | None = None):
    """Find an existing paragraph style, preferring styles referenced in body or pinned in qFormat."""
    target_name = name.lower()
    matches = []
    for st in styles_root.findall(qn("w:style")):
        if st.get(qn("w:type")) != "paragraph":
            continue
        sid = st.get(qn("w:styleId")) or ""
        nm = st.find(qn("w:name"))
        sname = (nm.get(qn("w:val")) or "").lower() if nm is not None else ""
        if sname == target_name or sid == style_id:
            score = 0
            if preferred_ids and sid in preferred_ids:
                score += 4
            if st.find(qn("w:qFormat")) is not None:
                score += 2
            if sid == style_id:
                score += 1
            matches.append((score, st))
    if not matches:
        return None
    matches.sort(key=lambda pair: pair[0], reverse=True)
    return matches[0][1]


def _ensure_style_element(
    styles_root,
    style_id: str,
    name: str,
    *,
    based_on: str | None = None,
    preferred_ids: set[str] | None = None,
):
    existing = _find_style_by_id_or_name(styles_root, style_id, name, preferred_ids=preferred_ids)
    if existing is not None:
        return existing
    st = OxmlElement("w:style")
    st.set(qn("w:type"), "paragraph")
    st.set(qn("w:styleId"), style_id)
    nm = OxmlElement("w:name")
    nm.set(qn("w:val"), name)
    st.append(nm)
    if based_on:
        bo = OxmlElement("w:basedOn")
        bo.set(qn("w:val"), based_on)
        st.append(bo)
    styles_root.append(st)
    return st


def _parse_hint_font_size(text: str) -> tuple[str | None, str | None, float | None]:
    """Extract (cn_font, en_font, size_pt) from Chinese format hints such as '（小三号 楷体）'."""
    cn_font: str | None = None
    en_font: str | None = None
    size_pt: float | None = None
    for cand in _CN_FONT_CANDIDATES:
        if cand in text:
            cn_font = cand.split("_")[0]
            break
    if re.search(r"Times\s*New\s*Roman", text, re.IGNORECASE):
        en_font = "Times New Roman"
    elif re.search(r"\bArial\b", text, re.IGNORECASE):
        en_font = "Arial"
    # Match longer keys first so "小三号"/"小四"/"小五" are never shadowed by "三号"/"四号"/"五号"
    for key in sorted(_CN_SIZE_MAP.keys(), key=len, reverse=True):
        if key in text:
            size_pt = _CN_SIZE_MAP[key]
            break
    return cn_font, en_font, size_pt


def _dominant_run_props(p_el) -> tuple[str | None, str | None, float | None, bool, str | None]:
    """Inspect dominant run <w:rPr> and paragraph <w:jc> -> (cn_font, en_font, size_pt, bold, align)."""
    cn_font: str | None = None
    en_font: str | None = None
    size_pt: float | None = None
    bold = False
    align: str | None = None

    ppr = p_el.find(qn("w:pPr"))
    if ppr is not None:
        jc = ppr.find(qn("w:jc"))
        if jc is not None:
            align = jc.get(qn("w:val"))

    for r in p_el.findall(qn("w:r")):
        txt = "".join(t.text or "" for t in r.findall(qn("w:t"))).strip()
        if not txt:
            continue
        rpr = r.find(qn("w:rPr"))
        if rpr is None:
            continue
        rf = rpr.find(qn("w:rFonts"))
        if rf is not None:
            ea = rf.get(qn("w:eastAsia"))
            asc = rf.get(qn("w:ascii"))
            if ea and not cn_font:
                cn_font = ea.split("_")[0]
            elif asc and any(f in asc for f in _CN_FONT_CANDIDATES) and not cn_font:
                cn_font = asc.split("_")[0]
            elif asc and not en_font:
                en_font = asc
        sz = rpr.find(qn("w:sz"))
        if sz is not None and sz.get(qn("w:val")) and size_pt is None:
            try:
                size_pt = int(sz.get(qn("w:val"))) / 2.0
            except ValueError:
                pass
        b = rpr.find(qn("w:b"))
        if b is not None and b.get(qn("w:val")) not in ("0", "false"):
            bold = True
        if cn_font and size_pt is not None:
            break

    return cn_font, en_font, size_pt, bold, align


def discover_template_styles(
    doc: DocxDocument,
    profile: StyleLockProfile | None = None,
) -> list[ExtractedStyleSpec]:
    """Scan a template BEFORE cleaning to extract semantic zone font styles for the Style Gallery."""
    prof = profile or StyleLockProfile()
    specs: dict[str, ExtractedStyleSpec] = {}

    cur_sec = 0
    for p in doc.paragraphs:
        p_el = p._p
        txt = p.text.strip()
        ppr = p_el.find(qn("w:pPr"))
        has_sect = ppr is not None and ppr.find(qn("w:sectPr")) is not None

        if txt:
            r_cn, r_en, r_sz, r_bold, r_align = _dominant_run_props(p_el)
            h_cn, h_en, h_sz = _parse_hint_font_size(txt)

            # Sec 0 (Cover) roles
            if cur_sec == 0:
                if "CoverTitle" not in specs and (r_sz or 0) >= 20.0 and r_align == "center":
                    specs["CoverTitle"] = ExtractedStyleSpec(
                        style_id="CoverTitle",
                        name="封面主标题",
                        cn_font=r_cn or prof.cn_font,
                        en_font=r_en or prof.en_font,
                        size_pt=r_sz or 26.0,
                        bold=r_bold,
                        alignment="center",
                        line_multiple=1.2,
                        first_line_chars=0,
                    )
                elif "CoverThesisTitle" not in specs and re.match(r"^(?:题目|论文题目|课题名称)\s*[:：]", txt):
                    specs["CoverThesisTitle"] = ExtractedStyleSpec(
                        style_id="CoverThesisTitle",
                        name="封面题目",
                        cn_font=h_cn or r_cn or prof.heading_cn_font,
                        en_font=h_en or prof.en_font,
                        size_pt=h_sz or r_sz or 16.0,
                        bold=True,
                        alignment="left",
                        line_multiple=1.2,
                        first_line_chars=0,
                    )
                elif "CoverInfo" not in specs and re.match(r"^(?:姓\s*名|学\s*号|所在学院|专业班级|指导教师)\s*[:：]", txt):
                    specs["CoverInfo"] = ExtractedStyleSpec(
                        style_id="CoverInfo",
                        name="封面信息",
                        cn_font=h_cn or r_cn or "楷体",
                        en_font=h_en or prof.en_font,
                        size_pt=h_sz or 15.0,
                        bold=False,
                        alignment="left",
                        line_multiple=1.2,
                        first_line_chars=0,
                    )

            # Front matter & body roles
            if "DeclarationTitle" not in specs and re.match(r"^(?:声\s*明|原创性声明)$", txt):
                specs["DeclarationTitle"] = ExtractedStyleSpec(
                    style_id="DeclarationTitle",
                    name="声明标题",
                    cn_font=r_cn or prof.heading_cn_font,
                    en_font=r_en or prof.en_font,
                    size_pt=r_sz or 22.0,
                    bold=r_bold,
                    alignment="center",
                    line_multiple=1.5,
                    first_line_chars=0,
                )
            elif "DeclarationBody" not in specs and ("本人郑重声明" in txt or "独创性声明" in txt):
                specs["DeclarationBody"] = ExtractedStyleSpec(
                    style_id="DeclarationBody",
                    name="声明正文",
                    cn_font=r_cn or prof.cn_font,
                    en_font=r_en or prof.en_font,
                    size_pt=r_sz or 16.0,
                    bold=False,
                    alignment="both",
                    line_multiple=1.5,
                    first_line_chars=200,
                )
            elif "TocTitle" not in specs and re.match(r"^目\s*录$", txt):
                specs["TocTitle"] = ExtractedStyleSpec(
                    style_id="TocTitle",
                    name="目录标题",
                    cn_font=r_cn or prof.cn_font,
                    en_font=r_en or prof.en_font,
                    size_pt=r_sz or 18.0,
                    bold=r_bold or True,
                    alignment="center",
                    line_multiple=1.5,
                    first_line_chars=0,
                )
            elif "AbstractTitle" not in specs and re.match(r"^(?:中文论题|英文论题|论文题目)$", txt):
                specs["AbstractTitle"] = ExtractedStyleSpec(
                    style_id="AbstractTitle",
                    name="中英文论题",
                    cn_font=r_cn or prof.heading_cn_font,
                    en_font=r_en or prof.en_font,
                    size_pt=r_sz or 15.0,
                    bold=r_bold,
                    alignment="center",
                    line_multiple=1.5,
                    space_after_pt=6.0,
                    first_line_chars=0,
                )
            elif "AbstractBody" not in specs and re.match(r"^(?:摘\s*要|关键词|Abstract|Keywords)\s*[:：]", txt, re.IGNORECASE):
                specs["AbstractBody"] = ExtractedStyleSpec(
                    style_id="AbstractBody",
                    name="摘要与关键词",
                    cn_font=h_cn or prof.cn_font,
                    en_font=h_en or prof.en_font,
                    size_pt=h_sz or prof.body_size_pt,
                    bold=False,
                    alignment="both",
                    line_multiple=prof.line_spacing_multiple,
                    first_line_chars=0,
                )
            elif "FigureTableCaption" not in specs and re.match(r"^(?:图|表)\s*\d+(?:[-—.]\d+)?\s+", txt):
                specs["FigureTableCaption"] = ExtractedStyleSpec(
                    style_id="FigureTableCaption",
                    name="图表题注",
                    cn_font=h_cn or r_cn or prof.cn_font,
                    en_font=h_en or prof.en_font,
                    size_pt=h_sz or r_sz or 9.0,
                    bold=False,
                    alignment="center",
                    line_multiple=1.0,
                    space_before_pt=3.0,
                    space_after_pt=3.0,
                    first_line_chars=0,
                )
            elif "ReferenceEntry" not in specs and re.match(r"^\[\d+\]\s*", txt):
                specs["ReferenceEntry"] = ExtractedStyleSpec(
                    style_id="ReferenceEntry",
                    name="参考文献条目",
                    cn_font=h_cn or r_cn or prof.cn_font,
                    en_font=h_en or prof.en_font,
                    size_pt=h_sz or r_sz or prof.body_size_pt,
                    bold=False,
                    alignment="both",
                    line_multiple=prof.line_spacing_multiple,
                    first_line_chars=0,
                    hanging_twips=420,
                )

        if has_sect:
            cur_sec += 1

    # Preserve a clean logical order in the Quick Style Gallery
    ordered_keys = (
        "CoverTitle",
        "CoverThesisTitle",
        "CoverInfo",
        "DeclarationTitle",
        "DeclarationBody",
        "TocTitle",
        "AbstractTitle",
        "AbstractBody",
        "FigureTableCaption",
        "ReferenceEntry",
    )
    return [specs[k] for k in ordered_keys if k in specs]


def _get_normal_original_sz(doc: DocxDocument) -> str | None:
    """Return original Normal style's w:sz half-point string (e.g., '21' for 10.5pt) if present."""
    st = _find_style_by_id_or_name(doc.styles.element, "Normal", "Normal")
    if st is None:
        return None
    rpr = st.find(qn("w:rPr"))
    if rpr is not None:
        sz = rpr.find(qn("w:sz"))
        if sz is not None and sz.get(qn("w:val")):
            return sz.get(qn("w:val"))
    return None


def _shield_paragraph_from_normal_drift(
    p_el,
    *,
    preserve_spacing: bool = True,
    preserve_empty_sz: str | None = None,
) -> None:
    """Pin explicit zero first-line indent (and spacing/empty-line size if missing) so locking Normal won't shift layout."""
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p_el.insert(0, ppr)

    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    if qn("w:firstLine") not in ind.attrib and qn("w:firstLineChars") not in ind.attrib and qn("w:hanging") not in ind.attrib:
        ind.set(qn("w:firstLine"), "0")
        ind.set(qn("w:firstLineChars"), "0")

    if preserve_spacing and ppr.find(qn("w:spacing")) is None:
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:before"), "0")
        sp.set(qn("w:after"), "0")
        sp.set(qn("w:line"), "240")
        sp.set(qn("w:lineRule"), "auto")
        ppr.append(sp)

    # Preserve original empty spacer height (e.g. 10.5pt) so upgrading Normal to 12pt does not
    # expand blank spacer lines in cover/declaration pages and cause pagination overflow.
    if preserve_empty_sz:
        txt = "".join(t.text or "" for t in p_el.findall(".//" + qn("w:t"))).strip()
        if not txt:
            p_rpr = ppr.find(qn("w:rPr"))
            if p_rpr is None:
                p_rpr = OxmlElement("w:rPr")
                ppr.append(p_rpr)
            if p_rpr.find(qn("w:sz")) is None:
                sz = OxmlElement("w:sz")
                sz.set(qn("w:val"), preserve_empty_sz)
                p_rpr.append(sz)
            if p_rpr.find(qn("w:szCs")) is None:
                sz_cs = OxmlElement("w:szCs")
                sz_cs.set(qn("w:val"), preserve_empty_sz)
                p_rpr.append(sz_cs)


def _shield_layout_zones(doc: DocxDocument) -> int:
    """Protect cover, front-matter (declaration/TOC), centered titles, headers/footers, and form tables."""
    shielded = 0
    orig_normal_sz = _get_normal_original_sz(doc)

    # Detect whether Sec 1 (the section right after cover) is a front-matter section (Declaration/TOC)
    sec1_is_front_matter = False
    if len(doc.sections) >= 2:
        sec_idx = 0
        for p in doc.paragraphs:
            if sec_idx == 1:
                txt = p.text.strip()
                has_toc = any("TOC" in (el.text or "").upper() for el in p._p.findall(".//" + qn("w:instrText")))
                if has_toc or re.match(r"^(?:声\s*明|目\s*录|原创性声明)", txt):
                    sec1_is_front_matter = True
                    break
            ppr = p._p.find(qn("w:pPr"))
            if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
                sec_idx += 1
                if sec_idx > 1:
                    break

    # 1. Protect cover zone (Sec 0), front-matter (Sec 1 if declaration/TOC), centered paragraphs, and banners
    in_cover = True
    cur_sec = 0
    children = list(doc.element.body)
    for idx, child in enumerate(children):
        tag = child.tag.split("}")[-1]
        if tag == "p":
            ppr = child.find(qn("w:pPr"))
            has_sect = bool(ppr is not None and ppr.find(qn("w:sectPr")) is not None)
            has_br = bool(child.findall(".//" + qn("w:br")) or has_sect)
            has_pb = bool(ppr is not None and ppr.find(qn("w:pageBreakBefore")) is not None)
            jc = ppr.find(qn("w:jc")) if ppr is not None else None
            is_centered = jc is not None and jc.get(qn("w:val")) == "center"
            next_is_tbl = idx + 1 < len(children) and children[idx + 1].tag.split("}")[-1] == "tbl"

            in_front = cur_sec == 1 and sec1_is_front_matter
            if in_cover and (has_br or has_pb):
                in_cover = False
                _shield_paragraph_from_normal_drift(
                    child, preserve_spacing=True, preserve_empty_sz=orig_normal_sz
                )
                shielded += 1
            elif in_cover or in_front:
                _shield_paragraph_from_normal_drift(
                    child, preserve_spacing=True, preserve_empty_sz=orig_normal_sz
                )
                shielded += 1
            elif has_br or has_pb or next_is_tbl:
                _shield_paragraph_from_normal_drift(child, preserve_spacing=True)
                shielded += 1
            elif is_centered:
                _shield_paragraph_from_normal_drift(child, preserve_spacing=False)
                shielded += 1

            if has_sect:
                cur_sec += 1
        elif tag == "tbl" and in_cover:
            # Cover table (before first page break): shield all cells
            for p_el in child.findall(".//" + qn("w:p")):
                _shield_paragraph_from_normal_drift(p_el, preserve_spacing=True)
                shielded += 1

    # 2. Protect headers and footers across all sections
    for sec in doc.sections:
        for hf in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            if hf is not None:
                for p in hf.paragraphs:
                    _shield_paragraph_from_normal_drift(p._p, preserve_spacing=True)
                    shielded += 1

    # 3. Protect table header rows (row 0) and empty spacer paragraphs inside signature/form cells
    for tbl in doc.tables[1:]:
        if tbl.rows:
            seen: set[object] = set()
            for cell in tbl.rows[0].cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                for p in cell.paragraphs:
                    _shield_paragraph_from_normal_drift(p._p, preserve_spacing=False)
                    shielded += 1
        # If any body cell uses many empty paragraphs as vertical spacers (e.g. advisor signature box),
        # preserve their single-line spacing so 1.5x body spacing does not overflow the form onto an extra page.
        for row in tbl.rows[1:]:
            seen_b: set[object] = set()
            for cell in row.cells:
                if cell._tc in seen_b:
                    continue
                seen_b.add(cell._tc)
                empty_ps = [p for p in cell.paragraphs if not p.text.strip()]
                if len(empty_ps) >= 6:
                    for p in cell.paragraphs:
                        _shield_paragraph_from_normal_drift(p._p, preserve_spacing=True)
                        shielded += 1

    return shielded


def _lock_theme_part_fonts(doc: DocxDocument, prof: StyleLockProfile) -> bool:
    """If word/theme/theme1.xml exists, align majorFont/minorFont latin & ea to locked profile."""
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    for rel in doc.part.rels.values():
        if "theme" in str(rel.reltype).lower():
            try:
                from lxml import etree
                theme_part = rel.target_part
                root = etree.fromstring(theme_part.blob)
                for tag_name, en_f, cn_f in (
                    ("majorFont", prof.heading_en_font, prof.heading_cn_font),
                    ("minorFont", prof.en_font, prof.cn_font),
                ):
                    node = root.find(f".//{{{a_ns}}}{tag_name}")
                    if node is None:
                        continue
                    latin = node.find(f"{{{a_ns}}}latin")
                    if latin is not None:
                        latin.set("typeface", en_f)
                    ea = node.find(f"{{{a_ns}}}ea")
                    if ea is not None:
                        ea.set("typeface", cn_f)
                    for font_el in node.findall(f"{{{a_ns}}}font"):
                        if font_el.get("script") in ("Hans", "Hant"):
                            font_el.set("typeface", cn_f)
                theme_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                return True
            except Exception:
                return False
    return False


_BUILTIN_LATENT_QUICK_STYLES: tuple[str, ...] = (
    "Normal",
    "heading 1",
    "heading 2",
    "heading 3",
    "heading 4",
    "heading 5",
    "heading 6",
    "heading 7",
    "heading 8",
    "heading 9",
    "caption",
    "Title",
    "Subtitle",
    "Strong",
    "Emphasis",
    "No Spacing",
    "List Paragraph",
    "Quote",
    "Intense Quote",
    "Subtle Emphasis",
    "Intense Emphasis",
    "Subtle Reference",
    "Intense Reference",
    "Book Title",
    "TOC Heading",
)

_PROTECTED_INFRA_STYLE_NAMES: set[str] = {
    "normal",
    "default paragraph font",
    "normal table",
    "no list",
    "header",
    "footer",
    "toc 1",
    "toc 2",
    "toc 3",
    "toc 4",
    "hyperlink",
    "followedhyperlink",
    "footnote text",
    "footnote reference",
    "endnote text",
    "endnote reference",
    "balloon text",
    "annotation text",
    "annotation reference",
    "heading 1",
    "heading 2",
    "heading 3",
    "body text",
    "body text indent",
}


def _collect_referenced_style_ids(doc: DocxDocument, seed_ids: set[str]) -> set[str]:
    """Collect every styleId referenced by body/tables/headers/footers plus transitive basedOn/next/link."""
    used: set[str] = set(seed_ids)

    def _scan_container(el) -> None:
        for tag in ("w:pStyle", "w:rStyle", "w:tblStyle"):
            for node in el.findall(".//" + qn(tag)):
                val = node.get(qn("w:val"))
                if val:
                    used.add(val)

    _scan_container(doc.element.body)
    for sec in doc.sections:
        for hf in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            if hf is not None:
                _scan_container(hf._element)

    # Transitively include basedOn / next / link chains from styles.xml
    styles_by_id: dict[str, object] = {}
    for st in doc.styles.element.findall(qn("w:style")):
        sid = st.get(qn("w:styleId"))
        if sid:
            styles_by_id[sid] = st

    queue = list(used)
    while queue:
        sid = queue.pop()
        st = styles_by_id.get(sid)
        if st is None:
            continue
        for rel_tag in ("w:basedOn", "w:next", "w:link"):
            rel_el = st.find(qn(rel_tag))
            if rel_el is not None:
                target = rel_el.get(qn("w:val"))
                if target and target not in used:
                    used.add(target)
                    queue.append(target)
    return used


def sync_quick_style_gallery(
    doc: DocxDocument,
    *,
    allowed_style_ids: list[str],
    prune_unused_custom: bool = True,
) -> dict[str, Any]:
    """Synchronize Word/WPS Quick Style Gallery so ONLY allowed_style_ids appear (suppresses built-in latentStyles)."""
    styles_root = doc.styles.element
    allowed_ordered: list[str] = []
    for sid in allowed_style_ids:
        if sid and sid not in allowed_ordered:
            allowed_ordered.append(sid)
    allowed_id_set = set(allowed_ordered)
    rank_by_id = {sid: idx + 1 for idx, sid in enumerate(allowed_ordered)}

    # Collect allowed display names (case-insensitive) for latentStyles sync
    allowed_name_rank: dict[str, int] = {}
    for st in styles_root.findall(qn("w:style")):
        sid = st.get(qn("w:styleId")) or ""
        if sid in rank_by_id:
            nm = st.find(qn("w:name"))
            if nm is not None and nm.get(qn("w:val")):
                allowed_name_rank[nm.get(qn("w:val")).lower()] = rank_by_id[sid]

    referenced_ids = _collect_referenced_style_ids(doc, allowed_id_set) if prune_unused_custom else set()

    hidden_defined = 0
    pruned_styles: list[str] = []
    pinned_styles: list[str] = []

    for st in list(styles_root.findall(qn("w:style"))):
        sid = st.get(qn("w:styleId")) or ""
        stype = st.get(qn("w:type")) or ""
        nm = st.find(qn("w:name"))
        sname = (nm.get(qn("w:val")) or "") if nm is not None else ""
        sname_low = sname.lower()

        if sid in allowed_id_set:
            _set_quick_style(st, visible=True)
            pri = _get_or_add(st, "w:uiPriority")
            pri.set(qn("w:val"), str(rank_by_id[sid]))
            pinned_styles.append(f"{sid}({sname})" if sname else sid)
            continue

        # Prune unreferenced non-infrastructure custom/junk styles (e.g. WPS clutter)
        if (
            prune_unused_custom
            and stype in ("paragraph", "character")
            and sid not in referenced_ids
            and sname_low not in _PROTECTED_INFRA_STYLE_NAMES
        ):
            styles_root.remove(st)
            pruned_styles.append(f"{sid}({sname})" if sname else sid)
            continue

        # Hide every non-allowed style from the Quick Style Gallery
        was_visible = st.find(qn("w:qFormat")) is not None or st.find(qn("w:semiHidden")) is None
        _set_quick_style(st, visible=False)
        pri = _get_or_add(st, "w:uiPriority")
        pri.set(qn("w:val"), "99")
        if was_visible and stype == "paragraph":
            hidden_defined += 1

    # Synchronize <w:latentStyles> so Microsoft Word NEVER renders built-in default Quick Styles
    # (Subtitle, Quote, Emphasis, Strong, Heading 4-9, No Spacing, List Paragraph, etc.)
    ls = styles_root.find(qn("w:latentStyles"))
    if ls is None:
        ls = OxmlElement("w:latentStyles")
        doc_def = styles_root.find(qn("w:docDefaults"))
        if doc_def is not None:
            doc_def.addnext(ls)
        else:
            styles_root.insert(0, ls)

    ls.set(qn("w:defLockedState"), "0")
    ls.set(qn("w:defUIPriority"), "99")
    ls.set(qn("w:defSemiHidden"), "1")
    ls.set(qn("w:defUnhideWhenUsed"), "1")
    ls.set(qn("w:defQFormat"), "0")

    latent_suppressed = 0
    seen_exc_lower: set[str] = set()
    for exc in ls.findall(qn("w:lsdException")):
        exc_name = exc.get(qn("w:name")) or ""
        exc_low = exc_name.lower()
        seen_exc_lower.add(exc_low)
        if exc_low in allowed_name_rank:
            exc.set(qn("w:qFormat"), "1")
            exc.set(qn("w:semiHidden"), "0")
            exc.set(qn("w:unhideWhenUsed"), "0")
            exc.set(qn("w:uiPriority"), str(allowed_name_rank[exc_low]))
        else:
            if exc.get(qn("w:qFormat")) in ("1", "true") or exc.get(qn("w:semiHidden")) in (None, "0", "false"):
                latent_suppressed += 1
            exc.set(qn("w:qFormat"), "0")
            exc.set(qn("w:semiHidden"), "1")
            exc.set(qn("w:unhideWhenUsed"), "1")
            exc.set(qn("w:uiPriority"), "99")

    # Ensure every standard Word built-in Quick Style name has an explicit exception
    for builtin_name in _BUILTIN_LATENT_QUICK_STYLES:
        low = builtin_name.lower()
        if low in seen_exc_lower:
            continue
        exc = OxmlElement("w:lsdException")
        exc.set(qn("w:name"), builtin_name)
        if low in allowed_name_rank:
            exc.set(qn("w:qFormat"), "1")
            exc.set(qn("w:semiHidden"), "0")
            exc.set(qn("w:unhideWhenUsed"), "0")
            exc.set(qn("w:uiPriority"), str(allowed_name_rank[low]))
        else:
            exc.set(qn("w:qFormat"), "0")
            exc.set(qn("w:semiHidden"), "1")
            exc.set(qn("w:unhideWhenUsed"), "1")
            exc.set(qn("w:uiPriority"), "99")
            latent_suppressed += 1
        ls.append(exc)

    return {
        "gallery_count": len(pinned_styles),
        "pinned_styles": pinned_styles,
        "hidden_defined_styles": hidden_defined,
        "latent_suppressed": latent_suppressed,
        "pruned_styles": pruned_styles,
    }


def _rebind_legacy_and_zone_styles(
    doc: DocxDocument,
    *,
    canonical_ids: dict[str, str],
    extracted_map: dict[str, str],
) -> int:
    """Rebind retained paragraphs from legacy WPS junk / implicit Normal onto locked canonical/extracted styles."""
    rebound = 0
    normal_id = canonical_ids.get("Normal", "Normal")
    h1_id = canonical_ids.get("Heading1", "Heading1")
    h2_id = canonical_ids.get("Heading2", "Heading2")
    h3_id = canonical_ids.get("Heading3", "Heading3")

    legacy_name_map = {
        "标题1": h1_id,
        "title": h1_id,
        "标题2": h2_id,
        "标题3": h3_id,
        "正文。": normal_id,
        "正文1": normal_id,
        "ordinary-output": normal_id,
    }

    def _set_sid(p_el, sid: str) -> None:
        nonlocal rebound
        ppr = p_el.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            p_el.insert(0, ppr)
        ps = ppr.find(qn("w:pStyle"))
        if ps is None:
            ps = OxmlElement("w:pStyle")
            ppr.insert(0, ps)
        if ps.get(qn("w:val")) != sid:
            ps.set(qn("w:val"), sid)
            rebound += 1

    cur_sec = 0
    prev_was_refs = False
    prev_was_cover_topic = False
    for p in doc.paragraphs:
        p_el = p._p
        ppr = p_el.find(qn("w:pPr"))
        has_sect = ppr is not None and ppr.find(qn("w:sectPr")) is not None

        # Never rebind paragraphs inside TOC fields
        if p_el.findall(".//" + qn("w:fldChar")) or p_el.findall(".//" + qn("w:instrText")):
            prev_was_refs = False
            prev_was_cover_topic = False
            if has_sect:
                cur_sec += 1
            continue

        txt = p.text.strip()
        sname = (p.style.name or "").lower() if p.style else ""

        # Bind Sec 0 (Cover) semantic paragraphs
        if cur_sec == 0:
            compact_txt = re.sub(r"\s+", "", txt)
            has_underline = any(
                (r.find(qn("w:rPr")) is not None and r.find(qn("w:rPr")).find(qn("w:u")) is not None)
                for r in p_el.findall(qn("w:r"))
            )
            if "CoverTitle" in extracted_map and compact_txt and ("毕业设计" in compact_txt or "毕业论文" in compact_txt) and "题目" not in compact_txt:
                _set_sid(p_el, extracted_map["CoverTitle"])
                prev_was_cover_topic = False
                if has_sect:
                    cur_sec += 1
                continue
            if "CoverThesisTitle" in extracted_map and re.match(r"^(?:题目|论文题目|课题名称)\s*[:：]", txt):
                _set_sid(p_el, extracted_map["CoverThesisTitle"])
                prev_was_cover_topic = True
                if has_sect:
                    cur_sec += 1
                continue
            if prev_was_cover_topic and not txt:
                if has_underline and "CoverThesisTitle" in extracted_map:
                    _set_sid(p_el, extracted_map["CoverThesisTitle"])
                    prev_was_cover_topic = False
                if has_sect:
                    cur_sec += 1
                continue
            prev_was_cover_topic = False
            if "CoverInfo" in extracted_map and (
                re.match(r"^(?:姓\s*名|学\s*号|所在学院|专业班级|指导教师)\s*[:：]", txt)
                or compact_txt == "年月日"
            ):
                _set_sid(p_el, extracted_map["CoverInfo"])
                if has_sect:
                    cur_sec += 1
                continue
            if has_sect:
                cur_sec += 1
            continue

        # Bind Sec 1 (Declaration & TOC title) semantic paragraphs
        if cur_sec == 1:
            if "DeclarationTitle" in extracted_map and re.match(r"^(?:声\s*明|原创性声明)$", txt):
                _set_sid(p_el, extracted_map["DeclarationTitle"])
                if has_sect:
                    cur_sec += 1
                continue
            if "DeclarationBody" in extracted_map and (
                "本人郑重声明" in txt
                or "独创性声明" in txt
                or re.match(r"^(?:本人签名|日\s*期)\s*[:：]", txt)
            ):
                _set_sid(p_el, extracted_map["DeclarationBody"])
                if has_sect:
                    cur_sec += 1
                continue
            if "TocTitle" in extracted_map and re.match(r"^目\s*录$", txt):
                _set_sid(p_el, extracted_map["TocTitle"])
                if has_sect:
                    cur_sec += 1
                continue

        # Bind body & back-matter semantic zone paragraphs
        if "AbstractTitle" in extracted_map and re.match(r"^(?:中文论题|英文论题|论文题目)$", txt):
            _set_sid(p_el, extracted_map["AbstractTitle"])
            prev_was_refs = False
            if has_sect:
                cur_sec += 1
            continue
        if "AbstractBody" in extracted_map and re.match(r"^(?:关键词|Keywords)\s*[:：]", txt, re.IGNORECASE):
            _set_sid(p_el, extracted_map["AbstractBody"])
            prev_was_refs = False
            if has_sect:
                cur_sec += 1
            continue
        if prev_was_refs and not txt and "ReferenceEntry" in extracted_map:
            _set_sid(p_el, extracted_map["ReferenceEntry"])
            prev_was_refs = False
            if has_sect:
                cur_sec += 1
            continue

        # Map legacy duplicate styles onto canonical locked styles
        if sname in legacy_name_map:
            target = legacy_name_map[sname]
            _set_sid(p_el, target)

        prev_was_refs = bool(re.match(r"^参考文献\s*[:：]?$", txt))
        if has_sect:
            cur_sec += 1

    return rebound


def lock_document_styles(
    doc: DocxDocument,
    profile: StyleLockProfile | None = None,
    *,
    extra_styles: list[ExtractedStyleSpec] | None = None,
    rebind_legacy: bool = False,
) -> dict[str, Any]:
    """Explicitly lock fonts, sizes, spacing, indents, and Quick Style Gallery without breaking cover layout."""
    prof = profile or StyleLockProfile()
    styles_root = doc.styles.element
    theme_attrs_removed = 0

    # 0. Shield cover paragraphs, front-matter, centered titles, headers/footers, and table headers.
    shielded_paragraphs = _shield_layout_zones(doc)

    # 1. Strip theme font references everywhere in styles.xml so neither Word nor WPS drifts.
    for rfonts in styles_root.findall(".//" + qn("w:rFonts")):
        theme_attrs_removed += _strip_theme_attrs(rfonts)

    # 2. Lock docDefaults explicitly.
    doc_defaults = _get_or_add(styles_root, "w:docDefaults")
    rpr_def = _get_or_add(doc_defaults, "w:rPrDefault")
    rpr = _get_or_add(rpr_def, "w:rPr")
    theme_attrs_removed += _apply_explicit_rpr(
        rpr, cn_font=prof.cn_font, en_font=prof.en_font, size_pt=prof.body_size_pt
    )
    ppr_def = _get_or_add(doc_defaults, "w:pPrDefault")
    ppr = _get_or_add(ppr_def, "w:pPr")
    _apply_explicit_ppr(ppr, line_multiple=prof.line_spacing_multiple)

    # 3. Core thesis paragraph styles to lock (pin BodyText/BodyTextIndent only when not in curated skeleton mode).
    curated_skeleton_gallery = bool(extra_styles and rebind_legacy)
    core_specs = [
        ("Normal", "Normal", prof.cn_font, prof.en_font, prof.body_size_pt, False, 0.0, 0.0, prof.first_line_indent_chars, False, None, True),
        ("BodyText", "Body Text", prof.cn_font, prof.en_font, prof.body_size_pt, False, 0.0, 0.0, prof.first_line_indent_chars, False, None, not curated_skeleton_gallery),
        ("BodyTextIndent", "Body Text Indent", prof.cn_font, prof.en_font, prof.body_size_pt, False, 0.0, 0.0, prof.first_line_indent_chars, False, None, not curated_skeleton_gallery),
        ("Heading1", "heading 1", prof.heading_cn_font, prof.heading_en_font, 16.0, True, 12.0, 6.0, 0, True, 0, True),
        ("Heading2", "heading 2", prof.heading_cn_font, prof.heading_en_font, 14.0, True, 8.0, 4.0, 0, True, 1, True),
        ("Heading3", "heading 3", prof.heading_cn_font, prof.heading_en_font, 12.0, True, 6.0, 3.0, 0, True, 2, True),
    ]

    locked_ids: list[str] = []
    gallery_ordered_ids: list[str] = []
    canonical_ids: dict[str, str] = {}
    normal_el = _find_style_by_id_or_name(styles_root, "Normal", "Normal")
    normal_actual_id = normal_el.get(qn("w:styleId")) if normal_el is not None else "Normal"

    for style_id, name, cn_f, en_f, sz, bold, sb, sa, ind, keep_next, olvl, pin_in_gallery in core_specs:
        based = None if style_id == "Normal" else normal_actual_id
        st = _ensure_style_element(styles_root, style_id, name, based_on=based)
        actual_id = st.get(qn("w:styleId")) or style_id
        st_rpr = _get_or_add(st, "w:rPr")
        st_ppr = _get_or_add(st, "w:pPr")
        theme_attrs_removed += _apply_explicit_rpr(
            st_rpr, cn_font=cn_f, en_font=en_f, size_pt=sz, bold=bold
        )
        _apply_explicit_ppr(
            st_ppr,
            line_multiple=prof.line_spacing_multiple,
            space_before_pt=sb,
            space_after_pt=sa,
            first_line_chars=ind,
            keep_next=keep_next,
            outline_lvl=olvl,
        )
        _set_quick_style(st, visible=pin_in_gallery)
        locked_ids.append(f"{actual_id}({name})")
        canonical_ids[style_id] = actual_id
        if pin_in_gallery:
            gallery_ordered_ids.append(actual_id)

    # 3b. Register & pin extracted template-specific styles into the Quick Style Gallery.
    extracted_locked: list[str] = []
    extracted_map: dict[str, str] = {}
    for spec in extra_styles or []:
        st = _ensure_style_element(styles_root, spec.style_id, spec.name, based_on=normal_actual_id)
        actual_id = st.get(qn("w:styleId")) or spec.style_id
        st_rpr = _get_or_add(st, "w:rPr")
        st_ppr = _get_or_add(st, "w:pPr")
        theme_attrs_removed += _apply_explicit_rpr(
            st_rpr,
            cn_font=spec.cn_font,
            en_font=spec.en_font,
            size_pt=spec.size_pt,
            bold=spec.bold,
        )
        _apply_explicit_ppr(
            st_ppr,
            line_multiple=spec.line_multiple,
            space_before_pt=spec.space_before_pt,
            space_after_pt=spec.space_after_pt,
            first_line_chars=spec.first_line_chars,
            hanging_twips=spec.hanging_twips,
            alignment=spec.alignment,
            keep_next=spec.keep_next,
            outline_lvl=spec.outline_lvl,
        )
        _set_quick_style(st, visible=True)
        locked_ids.append(f"{actual_id}({spec.name})")
        extracted_locked.append(f"{actual_id}({spec.name})")
        gallery_ordered_ids.append(actual_id)
        extracted_map[spec.style_id] = actual_id

    # 3c. Rebind retained paragraphs from legacy duplicate styles to canonical/extracted styles if requested.
    rebound_styles = 0
    if rebind_legacy:
        rebound_styles = _rebind_legacy_and_zone_styles(
            doc,
            canonical_ids=canonical_ids,
            extracted_map=extracted_map,
        )

    # 4. Sync Quick Style Gallery: hide ALL non-whitelisted <w:style> AND Word default <w:latentStyles>,
    #    and prune unreferenced custom/WPS junk styles so ONLY curated template styles show up in Word/WPS.
    gallery_sync = sync_quick_style_gallery(
        doc,
        allowed_style_ids=gallery_ordered_ids,
        prune_unused_custom=rebind_legacy,
    )
    hidden_count = gallery_sync["hidden_defined_styles"]

    # 5. Strip theme font attributes from inline runs in document body + headers/footers & align theme1.xml.
    for rfonts in doc.element.body.findall(".//" + qn("w:rFonts")):
        theme_attrs_removed += _strip_theme_attrs(rfonts)
    for sec in doc.sections:
        for hf in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            if hf is not None:
                for rfonts in hf._element.findall(".//" + qn("w:rFonts")):
                    theme_attrs_removed += _strip_theme_attrs(rfonts)
    theme_locked = _lock_theme_part_fonts(doc, prof)

    return {
        "locked_styles": locked_ids,
        "extracted_styles": extracted_locked,
        "rebound_style_paragraphs": rebound_styles,
        "quick_gallery_hidden": hidden_count,
        "gallery_sync": gallery_sync,
        "theme_attrs_removed": theme_attrs_removed,
        "shielded_paragraphs": shielded_paragraphs,
        "theme_part_locked": theme_locked,
        "profile": {
            "cn_font": prof.cn_font,
            "en_font": prof.en_font,
            "heading_cn_font": prof.heading_cn_font,
            "body_size_pt": prof.body_size_pt,
            "line_spacing_multiple": prof.line_spacing_multiple,
            "first_line_indent_chars": prof.first_line_indent_chars,
        },
    }
