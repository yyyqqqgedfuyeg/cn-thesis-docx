"""Style library inspection, customization (fonts/spacing/indent/page-break/auto-numbering), and gallery sync."""

from __future__ import annotations

from typing import Any

from docx.document import Document as DocxDocument
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .numbering_ops import _ensure_numbering_root, _next_id
from .style_lock import (
    _apply_explicit_ppr,
    _apply_explicit_rpr,
    _ensure_style_element,
    _find_style_by_id_or_name,
    _get_or_add,
    _set_quick_style,
    _strip_theme_attrs,
    sync_quick_style_gallery,
)

# Built-in Word Quick Style names that Word renders even if absent from <w:style> unless suppressed in <w:latentStyles>.
BUILTIN_LATENT_QUICK_STYLES: tuple[str, ...] = (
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

_NUM_FMT_ALIASES: dict[str, str] = {
    "decimal": "decimal",
    "arabic": "decimal",
    "chinese": "chineseCountingThousand",
    "chinesecounting": "chineseCountingThousand",
    "chinesecountingthousand": "chineseCountingThousand",
    "chineselegal": "chineseLegalSimplified",
    "chineselegalsimplified": "chineseLegalSimplified",
    "upperroman": "upperRoman",
    "lowerroman": "lowerRoman",
    "upperletter": "upperLetter",
    "lowerletter": "lowerLetter",
    "bullet": "bullet",
    "none": "none",
}


def _read_numbering_map(doc: DocxDocument) -> dict[tuple[str, int], dict[str, Any]]:
    """Map (numId, ilvl) -> numbering definition metadata from word/numbering.xml."""
    try:
        num_root = doc.part.numbering_part.numbering_definitions._numbering
    except (NotImplementedError, AttributeError, KeyError):
        return {}

    abstract_levels: dict[str, dict[int, dict[str, Any]]] = {}
    for abs_el in num_root.findall(qn("w:abstractNum")):
        abs_id = abs_el.get(qn("w:abstractNumId"))
        if abs_id is None:
            continue
        lvls: dict[int, dict[str, Any]] = {}
        for lvl in abs_el.findall(qn("w:lvl")):
            ilvl_s = lvl.get(qn("w:ilvl"))
            if ilvl_s is None:
                continue
            try:
                ilvl = int(ilvl_s)
            except ValueError:
                continue
            start_el = lvl.find(qn("w:start"))
            fmt_el = lvl.find(qn("w:numFmt"))
            txt_el = lvl.find(qn("w:lvlText"))
            suff_el = lvl.find(qn("w:suff"))
            pstyle_el = lvl.find(qn("w:pStyle"))
            lvls[ilvl] = {
                "ilvl": ilvl,
                "start": int(start_el.get(qn("w:val"))) if (start_el is not None and start_el.get(qn("w:val"))) else 1,
                "num_fmt": fmt_el.get(qn("w:val")) if fmt_el is not None else "decimal",
                "lvl_text": txt_el.get(qn("w:val")) if txt_el is not None else "",
                "suffix": suff_el.get(qn("w:val")) if suff_el is not None else "tab",
                "bound_style_id": pstyle_el.get(qn("w:val")) if pstyle_el is not None else None,
            }
        abstract_levels[abs_id] = lvls

    result: dict[tuple[str, int], dict[str, Any]] = {}
    for num_el in num_root.findall(qn("w:num")):
        num_id = num_el.get(qn("w:numId"))
        abs_ref = num_el.find(qn("w:abstractNumId"))
        if num_id is None or abs_ref is None:
            continue
        abs_id = abs_ref.get(qn("w:val"))
        if abs_id not in abstract_levels:
            continue
        for ilvl, info in abstract_levels[abs_id].items():
            entry = dict(info)
            entry["num_id"] = int(num_id) if num_id.isdigit() else num_id
            entry["abstract_num_id"] = int(abs_id) if abs_id.isdigit() else abs_id
            result[(num_id, ilvl)] = entry
    return result


def _count_body_style_usage(doc: DocxDocument) -> dict[str, int]:
    counts: dict[str, int] = {}
    for p in doc.paragraphs:
        ppr = p._p.find(qn("w:pPr"))
        ps = ppr.find(qn("w:pStyle")) if ppr is not None else None
        sid = ps.get(qn("w:val")) if ps is not None else "Normal"
        counts[sid] = counts.get(sid, 0) + 1
    for tbl in doc.tables:
        for p_el in tbl._tbl.findall(".//" + qn("w:p")):
            ppr = p_el.find(qn("w:pPr"))
            ps = ppr.find(qn("w:pStyle")) if ppr is not None else None
            sid = ps.get(qn("w:val")) if ps is not None else "Normal"
            counts[sid] = counts.get(sid, 0) + 1
    return counts


def _read_doc_defaults(styles_root) -> dict[str, Any]:
    """Read effective defaults from <w:docDefaults> so Normal/inherited styles resolve cleanly."""
    res: dict[str, Any] = {
        "cn_font": None,
        "en_font": None,
        "size_pt": None,
        "line_rule": None,
        "line_spacing_multiple": None,
        "line_spacing_pt": None,
    }
    dd = styles_root.find(qn("w:docDefaults"))
    if dd is None:
        return res
    rpr = dd.find(qn("w:rPrDefault") + "/" + qn("w:rPr"))
    if rpr is not None:
        rf = rpr.find(qn("w:rFonts"))
        if rf is not None:
            res["cn_font"] = rf.get(qn("w:eastAsia"))
            res["en_font"] = rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi"))
        sz = rpr.find(qn("w:sz"))
        if sz is not None and sz.get(qn("w:val")) and sz.get(qn("w:val")).isdigit():
            res["size_pt"] = int(sz.get(qn("w:val"))) / 2.0
    ppr = dd.find(qn("w:pPrDefault") + "/" + qn("w:pPr"))
    if ppr is not None:
        sp = ppr.find(qn("w:spacing"))
        if sp is not None:
            lr = sp.get(qn("w:lineRule")) or "auto"
            lv = sp.get(qn("w:line"))
            if lv and lv.isdigit():
                res["line_rule"] = lr
                if lr == "auto":
                    res["line_spacing_multiple"] = round(int(lv) / 240.0, 3)
                else:
                    res["line_spacing_pt"] = round(int(lv) / 20.0, 2)
    return res


def _compact_dict(d: dict[str, Any]) -> dict[str, Any]:
    return {k: v for k, v in d.items() if v is not None}


def _parse_style_element(
    st,
    *,
    usage_counts: dict[str, int],
    num_map: dict[tuple[str, int], dict[str, Any]],
    doc_defaults: dict[str, Any] | None = None,
) -> dict[str, Any]:
    sid = st.get(qn("w:styleId")) or ""
    stype = st.get(qn("w:type")) or ""
    nm = st.find(qn("w:name"))
    name = nm.get(qn("w:val")) if nm is not None else ""
    based = st.find(qn("w:basedOn"))
    nxt = st.find(qn("w:next"))
    pri = st.find(qn("w:uiPriority"))
    in_gallery = st.find(qn("w:qFormat")) is not None
    semi_hidden = st.find(qn("w:semiHidden")) is not None

    rpr = st.find(qn("w:rPr"))
    ppr = st.find(qn("w:pPr"))

    cn_font = None
    en_font = None
    size_pt = None
    bold = None
    italic = None
    color = None
    theme_refs = 0

    if rpr is not None:
        rf = rpr.find(qn("w:rFonts"))
        if rf is not None:
            cn_font = rf.get(qn("w:eastAsia"))
            en_font = rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi"))
            for attr in (qn("w:asciiTheme"), qn("w:hAnsiTheme"), qn("w:eastAsiaTheme"), qn("w:csTheme")):
                if attr in rf.attrib:
                    theme_refs += 1
        sz = rpr.find(qn("w:sz"))
        if sz is not None and sz.get(qn("w:val")):
            try:
                size_pt = int(sz.get(qn("w:val"))) / 2.0
            except ValueError:
                pass
        b = rpr.find(qn("w:b"))
        if b is not None:
            bold = b.get(qn("w:val")) not in ("0", "false")
        it = rpr.find(qn("w:i"))
        if it is not None:
            italic = it.get(qn("w:val")) not in ("0", "false")
        col = rpr.find(qn("w:color"))
        if col is not None:
            color = col.get(qn("w:val"))

    alignment = None
    line_rule = None
    line_spacing_multiple = None
    line_spacing_pt = None
    space_before_pt = None
    space_after_pt = None
    first_line_chars = None
    first_line_pt = None
    hanging_pt = None
    left_indent_pt = None
    page_break_before = False
    keep_next = False
    keep_lines = False
    outline_level = None
    numbering_info = None

    if ppr is not None:
        jc = ppr.find(qn("w:jc"))
        if jc is not None:
            alignment = jc.get(qn("w:val"))
        sp = ppr.find(qn("w:spacing"))
        if sp is not None:
            line_rule = sp.get(qn("w:lineRule")) or "auto"
            line_val = sp.get(qn("w:line"))
            if line_val and line_val.isdigit():
                lv = int(line_val)
                if line_rule == "auto":
                    line_spacing_multiple = round(lv / 240.0, 3)
                else:
                    line_spacing_pt = round(lv / 20.0, 2)
            bef = sp.get(qn("w:before"))
            aft = sp.get(qn("w:after"))
            if bef and bef.isdigit():
                space_before_pt = round(int(bef) / 20.0, 2)
            if aft and aft.isdigit():
                space_after_pt = round(int(aft) / 20.0, 2)
        ind = ppr.find(qn("w:ind"))
        if ind is not None:
            flc = ind.get(qn("w:firstLineChars"))
            fl = ind.get(qn("w:firstLine"))
            hg = ind.get(qn("w:hanging"))
            lf = ind.get(qn("w:left"))
            if flc and flc.lstrip("-").isdigit():
                first_line_chars = int(flc)
            if fl and fl.lstrip("-").isdigit():
                first_line_pt = round(int(fl) / 20.0, 2)
            if hg and hg.lstrip("-").isdigit():
                hanging_pt = round(int(hg) / 20.0, 2)
            if lf and lf.lstrip("-").isdigit():
                left_indent_pt = round(int(lf) / 20.0, 2)

        pb = ppr.find(qn("w:pageBreakBefore"))
        if pb is not None:
            page_break_before = pb.get(qn("w:val")) not in ("0", "false")
        kn = ppr.find(qn("w:keepNext"))
        if kn is not None:
            keep_next = kn.get(qn("w:val")) not in ("0", "false")
        kl = ppr.find(qn("w:keepLines"))
        if kl is not None:
            keep_lines = kl.get(qn("w:val")) not in ("0", "false")
        ol = ppr.find(qn("w:outlineLvl"))
        if ol is not None and ol.get(qn("w:val")) and ol.get(qn("w:val")).isdigit():
            outline_level = int(ol.get(qn("w:val")))

        numpr = ppr.find(qn("w:numPr"))
        if numpr is not None:
            nid_el = numpr.find(qn("w:numId"))
            ilvl_el = numpr.find(qn("w:ilvl"))
            nid = nid_el.get(qn("w:val")) if nid_el is not None else None
            ilvl = int(ilvl_el.get(qn("w:val"))) if (ilvl_el is not None and ilvl_el.get(qn("w:val"))) else 0
            if nid and nid != "0":
                numbering_info = num_map.get((nid, ilvl)) or {"num_id": nid, "ilvl": ilvl}

    dd = doc_defaults or {}
    if cn_font is None:
        cn_font = dd.get("cn_font")
    if en_font is None:
        en_font = dd.get("en_font")
    if size_pt is None:
        size_pt = dd.get("size_pt")
    if line_spacing_multiple is None and line_spacing_pt is None:
        line_rule = dd.get("line_rule")
        line_spacing_multiple = dd.get("line_spacing_multiple")
        line_spacing_pt = dd.get("line_spacing_pt")

    font_obj = _compact_dict({
        "cn_font": cn_font,
        "en_font": en_font,
        "size_pt": size_pt,
        "bold": bold,
        "italic": italic,
        "color": color,
        "theme_refs": theme_refs if theme_refs else None,
    })
    para_obj = _compact_dict({
        "alignment": alignment,
        "line_rule": line_rule,
        "line_spacing_multiple": line_spacing_multiple,
        "line_spacing_pt": line_spacing_pt,
        "space_before_pt": space_before_pt,
        "space_after_pt": space_after_pt,
        "first_line_chars": first_line_chars,
        "first_line_pt": first_line_pt,
        "hanging_pt": hanging_pt,
        "left_indent_pt": left_indent_pt,
    })
    page_obj = _compact_dict({
        "page_break_before": page_break_before if page_break_before else None,
        "keep_next": keep_next if keep_next else None,
        "keep_lines": keep_lines if keep_lines else None,
        "outline_level": outline_level,
    })

    out: dict[str, Any] = {
        "style_id": sid,
        "name": name,
        "in_gallery": in_gallery,
        "ui_priority": int(pri.get(qn("w:val"))) if (pri is not None and pri.get(qn("w:val")) and pri.get(qn("w:val")).isdigit()) else None,
        "used_count": usage_counts.get(sid, 0),
        "font": font_obj,
        "paragraph": para_obj,
    }
    if page_obj:
        out["pagination"] = page_obj
    if numbering_info:
        out["numbering"] = numbering_info
    if based is not None and based.get(qn("w:val")):
        out["based_on"] = based.get(qn("w:val"))
    if nxt is not None and nxt.get(qn("w:val")):
        out["next_style"] = nxt.get(qn("w:val"))
    if semi_hidden:
        out["semi_hidden"] = True
    return out


def get_document_styles(
    doc: DocxDocument,
    *,
    scope: str = "gallery",
    name: str | None = None,
    style_id: str | None = None,
    style_type: str = "paragraph",
    offset: int = 0,
    limit: int = 50,
) -> dict[str, Any]:
    """Read full style definitions, numbering bindings, and Quick Style Gallery audit."""
    styles_root = doc.styles.element
    usage_counts = _count_body_style_usage(doc)
    num_map = _read_numbering_map(doc)
    doc_defaults = _read_doc_defaults(styles_root)

    # Audit latentStyles (Word built-in default gallery styles)
    ls = styles_root.find(qn("w:latentStyles"))
    latent_qformat_names: list[str] = []
    latent_def_semi_hidden = None
    if ls is not None:
        latent_def_semi_hidden = ls.get(qn("w:defSemiHidden"))
        for exc in ls.findall(qn("w:lsdException")):
            if exc.get(qn("w:qFormat")) in ("1", "true"):
                n = exc.get(qn("w:name"))
                if n:
                    latent_qformat_names.append(n)

    items: list[dict[str, Any]] = []
    total_defined = 0
    defined_qformat = 0
    theme_refs_total = 0

    for st in styles_root.findall(qn("w:style")):
        st_type = st.get(qn("w:type")) or ""
        if style_type != "all" and st_type != style_type:
            continue
        total_defined += 1
        parsed = _parse_style_element(
            st,
            usage_counts=usage_counts,
            num_map=num_map,
            doc_defaults=doc_defaults,
        )
        theme_refs_total += parsed["font"].get("theme_refs") or 0
        if parsed["in_gallery"]:
            defined_qformat += 1

        if style_id is not None and parsed["style_id"] != style_id:
            continue
        if name is not None and parsed["name"].lower() != name.lower():
            continue
        if style_id is None and name is None:
            if scope == "gallery" and not parsed["in_gallery"]:
                continue
            if scope == "used" and parsed["used_count"] == 0 and not parsed["in_gallery"]:
                continue
        items.append(parsed)

    # Sort gallery styles by ui_priority so display order matches Word's ribbon
    items.sort(key=lambda x: (x["ui_priority"] if x["ui_priority"] is not None else 999, x["style_id"]))
    total_matched = len(items)
    sliced = items[offset : offset + limit] if limit > 0 else items[offset:]

    return {
        "scope": scope,
        "offset": offset,
        "limit": limit,
        "total_matched": total_matched,
        "returned_count": len(sliced),
        "total_defined_styles": total_defined,
        "defined_gallery_count": defined_qformat,
        "latent_gallery_count": len(latent_qformat_names),
        "latent_gallery_names": latent_qformat_names,
        "latent_def_semi_hidden": latent_def_semi_hidden,
        "theme_refs_in_styles": theme_refs_total,
        "styles": sliced,
    }


def _set_bool_prop(parent, tag: str, value: bool) -> None:
    node = parent.find(qn(tag))
    if value:
        if node is None:
            node = OxmlElement(tag)
            parent.append(node)
        node.attrib.pop(qn("w:val"), None)
    else:
        if node is not None:
            parent.remove(node)


def _apply_custom_numbering_groups(
    doc: DocxDocument,
    style_numbering_specs: list[tuple[object, str, dict[str, Any]]],
) -> dict[str, int]:
    """Create shared or standalone word/numbering.xml lists and bind them onto styles."""
    if not style_numbering_specs:
        return {}

    num_root = _ensure_numbering_root(doc)
    groups: dict[str, list[tuple[object, str, dict[str, Any]]]] = {}
    for st_el, actual_sid, num_cfg in style_numbering_specs:
        grp = str(num_cfg.get("group") or f"_single_{actual_sid}")
        groups.setdefault(grp, []).append((st_el, actual_sid, num_cfg))

    group_num_ids: dict[str, int] = {}
    for grp_name, members in groups.items():
        abs_id = _next_id(num_root, "w:abstractNum", "w:abstractNumId")
        num_id = _next_id(num_root, "w:num", "w:numId")

        abs_el = OxmlElement("w:abstractNum")
        abs_el.set(qn("w:abstractNumId"), str(abs_id))
        mlt = OxmlElement("w:multiLevelType")
        mlt.set(qn("w:val"), "multilevel" if len(members) > 1 else "singleLevel")
        abs_el.append(mlt)

        # Sort levels ascending by ilvl
        sorted_members = sorted(members, key=lambda item: int(item[2].get("level", 0)))
        used_ilvls: set[int] = set()
        for idx, (st_el, actual_sid, cfg) in enumerate(sorted_members):
            ilvl = int(cfg.get("level", idx))
            while ilvl in used_ilvls:
                ilvl += 1
            used_ilvls.add(ilvl)

            raw_fmt = str(cfg.get("format") or cfg.get("num_fmt") or "decimal").lower()
            num_fmt = _NUM_FMT_ALIASES.get(raw_fmt, cfg.get("format") or "decimal")
            lvl_text = str(cfg.get("text") or cfg.get("lvl_text") or f"%{ilvl + 1}")
            start_val = int(cfg.get("start", 1))
            suffix = str(cfg.get("suffix") or "space")

            lvl = OxmlElement("w:lvl")
            lvl.set(qn("w:ilvl"), str(ilvl))

            st_node = OxmlElement("w:start")
            st_node.set(qn("w:val"), str(start_val))
            lvl.append(st_node)

            fmt_node = OxmlElement("w:numFmt")
            fmt_node.set(qn("w:val"), num_fmt)
            lvl.append(fmt_node)

            ps_node = OxmlElement("w:pStyle")
            ps_node.set(qn("w:val"), actual_sid)
            lvl.append(ps_node)

            txt_node = OxmlElement("w:lvlText")
            txt_node.set(qn("w:val"), lvl_text)
            lvl.append(txt_node)

            jc_node = OxmlElement("w:lvlJc")
            jc_node.set(qn("w:val"), "left")
            lvl.append(jc_node)

            suff_node = OxmlElement("w:suff")
            suff_node.set(qn("w:val"), suffix)
            lvl.append(suff_node)

            abs_el.append(lvl)

            # Bind <w:numPr> onto the style's <w:pPr>
            ppr = _get_or_add(st_el, "w:pPr")
            old_numpr = ppr.find(qn("w:numPr"))
            if old_numpr is not None:
                ppr.remove(old_numpr)
            numpr = OxmlElement("w:numPr")
            ilvl_el = OxmlElement("w:ilvl")
            ilvl_el.set(qn("w:val"), str(ilvl))
            nid_el = OxmlElement("w:numId")
            nid_el.set(qn("w:val"), str(num_id))
            numpr.append(ilvl_el)
            numpr.append(nid_el)
            ppr.append(numpr)

        num_el = OxmlElement("w:num")
        num_el.set(qn("w:numId"), str(num_id))
        ref_el = OxmlElement("w:abstractNumId")
        ref_el.set(qn("w:val"), str(abs_id))
        num_el.append(ref_el)

        num_root.append(abs_el)
        num_root.append(num_el)
        group_num_ids[grp_name] = num_id

    return group_num_ids


def apply_style_definitions(
    doc: DocxDocument,
    *,
    styles: list[dict[str, Any]],
    sync_gallery: bool = False,
    keep_gallery_styles: list[str] | None = None,
    prune_unused_custom: bool = False,
    delete_styles: list[str] | None = None,
    hide_styles: list[str] | None = None,
) -> dict[str, Any]:
    """Create or update styles (fonts, spacing, indents, pageBreakBefore, auto-numbering) and sync gallery."""
    styles_root = doc.styles.element
    normal_el = _find_style_by_id_or_name(styles_root, "Normal", "Normal")
    normal_id = normal_el.get(qn("w:styleId")) if normal_el is not None else "Normal"

    updated_styles: list[str] = []
    updated_gallery_ids: list[str] = []
    numbering_queue: list[tuple[object, str, dict[str, Any]]] = []
    theme_attrs_removed = 0

    for spec in styles:
        name = str(spec.get("name") or spec.get("style_id") or "").strip()
        if not name:
            continue
        style_id = str(spec.get("style_id") or name.replace(" ", ""))
        based_on = spec.get("based_on")
        if based_on is None and name.lower() != "normal" and style_id != normal_id:
            based_on = normal_id

        st = _ensure_style_element(styles_root, style_id, name, based_on=based_on)
        actual_sid = st.get(qn("w:styleId")) or style_id

        # Update display name if explicitly provided
        nm = st.find(qn("w:name"))
        if nm is None:
            nm = OxmlElement("w:name")
            st.insert(0, nm)
        nm.set(qn("w:val"), name)

        if spec.get("next_style"):
            nxt = _get_or_add(st, "w:next")
            nxt.set(qn("w:val"), str(spec["next_style"]))

        # --- Run properties (font, size, bold, italic, color) ---
        rpr = _get_or_add(st, "w:rPr")
        cn_font = spec.get("cn_font")
        en_font = spec.get("en_font")
        size_pt = spec.get("size_pt")
        bold = spec.get("bold")
        italic = spec.get("italic")
        color = spec.get("color")

        if cn_font or en_font or size_pt is not None or bold is not None:
            # Fill missing counterpart font from existing rFonts or sensible default
            existing_rf = rpr.find(qn("w:rFonts"))
            cur_cn = cn_font or (existing_rf.get(qn("w:eastAsia")) if existing_rf is not None else None) or "宋体"
            cur_en = en_font or (existing_rf.get(qn("w:ascii")) if existing_rf is not None else None) or "Times New Roman"
            theme_attrs_removed += _apply_explicit_rpr(
                rpr,
                cn_font=cur_cn,
                en_font=cur_en,
                size_pt=float(size_pt) if size_pt is not None else None,
                bold=bool(bold) if bold is not None else None,
            )
        else:
            existing_rf = rpr.find(qn("w:rFonts"))
            if existing_rf is not None:
                theme_attrs_removed += _strip_theme_attrs(existing_rf)

        if italic is not None:
            it_el = _get_or_add(rpr, "w:i")
            it_cs = _get_or_add(rpr, "w:iCs")
            if bool(italic):
                it_el.attrib.pop(qn("w:val"), None)
                it_cs.attrib.pop(qn("w:val"), None)
            else:
                it_el.set(qn("w:val"), "0")
                it_cs.set(qn("w:val"), "0")

        if color:
            col_el = _get_or_add(rpr, "w:color")
            col_el.set(qn("w:val"), str(color).lstrip("#").upper())

        # --- Paragraph properties (line spacing, paragraph spacing, alignment, indent, breaks, outline) ---
        ppr = _get_or_add(st, "w:pPr")
        line_spacing = spec.get("line_spacing")
        line_spacing_pt = spec.get("line_spacing_pt")
        line_rule = spec.get("line_rule")
        space_before_pt = spec.get("space_before_pt")
        space_after_pt = spec.get("space_after_pt")
        alignment = spec.get("alignment")
        first_line_chars = spec.get("first_line_chars")
        hanging_pt = spec.get("hanging_pt")
        left_indent_pt = spec.get("left_indent_pt")
        keep_next = spec.get("keep_next")
        keep_lines = spec.get("keep_lines")
        page_break_before = spec.get("page_break_before")
        outline_level = spec.get("outline_level")

        if (
            line_spacing is not None
            or line_spacing_pt is not None
            or space_before_pt is not None
            or space_after_pt is not None
        ):
            sp = _get_or_add(ppr, "w:spacing")
            if space_before_pt is not None:
                sp.set(qn("w:before"), str(int(round(float(space_before_pt) * 20))))
            if space_after_pt is not None:
                sp.set(qn("w:after"), str(int(round(float(space_after_pt) * 20))))
            if line_spacing_pt is not None:
                sp.set(qn("w:line"), str(int(round(float(line_spacing_pt) * 20))))
                sp.set(qn("w:lineRule"), str(line_rule or "exact"))
            elif line_spacing is not None:
                sp.set(qn("w:line"), str(int(round(float(line_spacing) * 240))))
                sp.set(qn("w:lineRule"), str(line_rule or "auto"))

        if alignment:
            jc = _get_or_add(ppr, "w:jc")
            jc.set(qn("w:val"), str(alignment))

        if hanging_pt is not None and float(hanging_pt) > 0:
            tw = int(round(float(hanging_pt) * 20))
            ind = _get_or_add(ppr, "w:ind")
            ind.attrib.pop(qn("w:firstLine"), None)
            ind.attrib.pop(qn("w:firstLineChars"), None)
            ind.set(qn("w:left"), str(tw))
            ind.set(qn("w:hanging"), str(tw))
        elif first_line_chars is not None:
            flc = int(first_line_chars)
            ind = _get_or_add(ppr, "w:ind")
            ind.attrib.pop(qn("w:hanging"), None)
            ind.set(qn("w:firstLineChars"), str(flc))
            ind.set(qn("w:firstLine"), "0" if flc == 0 else str(int(round(flc * 2.4))))

        if left_indent_pt is not None:
            ind = _get_or_add(ppr, "w:ind")
            ind.set(qn("w:left"), str(int(round(float(left_indent_pt) * 20))))

        if page_break_before is not None:
            _set_bool_prop(ppr, "w:pageBreakBefore", bool(page_break_before))
        if keep_next is not None:
            _set_bool_prop(ppr, "w:keepNext", bool(keep_next))
        if keep_lines is not None:
            _set_bool_prop(ppr, "w:keepLines", bool(keep_lines))

        if "outline_level" in spec:
            ol_old = ppr.find(qn("w:outlineLvl"))
            if outline_level is None or str(outline_level).lower() == "none":
                if ol_old is not None:
                    ppr.remove(ol_old)
            else:
                ol = _get_or_add(ppr, "w:outlineLvl")
                ol.set(qn("w:val"), str(int(outline_level)))

        # --- Auto-numbering (自动续号) ---
        if "numbering" in spec:
            num_cfg = spec["numbering"]
            if num_cfg is None or num_cfg is False or str(num_cfg).lower() == "none":
                old_numpr = ppr.find(qn("w:numPr"))
                if old_numpr is not None:
                    ppr.remove(old_numpr)
            elif isinstance(num_cfg, dict):
                numbering_queue.append((st, actual_sid, num_cfg))

        # --- Quick Style Gallery visibility & priority ---
        in_gallery = spec.get("in_gallery", True)
        _set_quick_style(st, visible=bool(in_gallery))
        if spec.get("ui_priority") is not None:
            pri = _get_or_add(st, "w:uiPriority")
            pri.set(qn("w:val"), str(int(spec["ui_priority"])))

        updated_styles.append(f"{actual_sid}({name})")
        if in_gallery:
            updated_gallery_ids.append(actual_sid)

    # Apply auto-numbering definitions in word/numbering.xml
    numbering_groups = _apply_custom_numbering_groups(doc, numbering_queue)

    # Explicit hides
    hidden_explicit: list[str] = []
    for target in hide_styles or []:
        st = _find_style_by_id_or_name(styles_root, target, target)
        if st is not None:
            _set_quick_style(st, visible=False)
            hidden_explicit.append(st.get(qn("w:styleId")) or target)

    # Explicit deletes
    deleted_explicit: list[str] = []
    for target in delete_styles or []:
        st = _find_style_by_id_or_name(styles_root, target, target)
        if st is not None:
            sid = st.get(qn("w:styleId")) or target
            if sid != normal_id:
                styles_root.remove(st)
                deleted_explicit.append(sid)

    # Sync the Quick Style Gallery (including suppressing ALL unwanted Word built-in latentStyles!)
    gallery_report = None
    if sync_gallery:
        ordered_keep_ids: list[str] = []
        if keep_gallery_styles:
            for key in keep_gallery_styles:
                st = _find_style_by_id_or_name(styles_root, key, key)
                if st is not None:
                    sid = st.get(qn("w:styleId")) or key
                    if sid not in ordered_keep_ids:
                        ordered_keep_ids.append(sid)
        for sid in updated_gallery_ids:
            if sid not in ordered_keep_ids:
                ordered_keep_ids.append(sid)
        if not ordered_keep_ids:
            # Keep currently qFormat=True paragraph styles
            for st in styles_root.findall(qn("w:style")):
                if st.get(qn("w:type")) == "paragraph" and st.find(qn("w:qFormat")) is not None:
                    sid = st.get(qn("w:styleId")) or ""
                    if sid:
                        ordered_keep_ids.append(sid)
        gallery_report = sync_quick_style_gallery(
            doc,
            allowed_style_ids=ordered_keep_ids,
            prune_unused_custom=prune_unused_custom,
        )

    return {
        "updated_styles": updated_styles,
        "numbering_groups": numbering_groups,
        "hidden_explicit": hidden_explicit,
        "deleted_explicit": deleted_explicit,
        "theme_attrs_removed": theme_attrs_removed,
        "gallery_sync": gallery_report,
    }
