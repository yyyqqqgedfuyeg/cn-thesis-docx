"""Batch image insertion with proportional scaling to page content width."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from docx.document import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu
from PIL import Image

from ..errors import DocxCliError, ERR_BATCH_SPEC_INVALID, ERR_FILE_NOT_FOUND
from .page_layout import EMU_PER_CM, EMU_PER_INCH, get_section_content_box


def compute_scaled_dimensions_emu(
    image_path: Path,
    max_width_emu: int,
    max_height_emu: int | None = None,
) -> tuple[int, int, tuple[int, int]]:
    """Compute proportional (width_emu, height_emu) never exceeding max_width_emu."""
    if not image_path.is_file():
        raise DocxCliError(ERR_FILE_NOT_FOUND, f"Image file not found: {image_path}")

    with Image.open(image_path) as img:
        px_w, px_h = img.size
        dpi = img.info.get("dpi", (96, 96))
        dpi_x = float(dpi[0]) if isinstance(dpi, (tuple, list)) and dpi[0] else 96.0
        dpi_y = float(dpi[1]) if isinstance(dpi, (tuple, list)) and len(dpi) > 1 and dpi[1] else dpi_x

    natural_w = int(round((px_w / dpi_x) * EMU_PER_INCH))
    natural_h = int(round((px_h / dpi_y) * EMU_PER_INCH))

    scale = 1.0
    if natural_w > max_width_emu:
        scale = min(scale, max_width_emu / natural_w)
    if max_height_emu and natural_h * scale > max_height_emu:
        scale = min(scale, max_height_emu / natural_h)

    final_w = max(1, int(round(natural_w * scale)))
    final_h = max(1, int(round(natural_h * scale)))
    return final_w, final_h, (px_w, px_h)


def _insert_picture_paragraph(
    doc: DocxDocument,
    image_path: Path,
    width_emu: int,
    height_emu: int,
    *,
    anchor_p_el=None,
    align: str = "center",
    caption: str | None = None,
) -> list[str]:
    # Add paragraph at end using python-docx (handles image relationship cleanly), then move if anchored.
    p = doc.add_paragraph()
    if align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == "left":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # Zero out first-line indent on image paragraphs so centered images stay truly centered.
    ppr = p._p.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:firstLineChars"), "0")

    run = p.add_run()
    run.add_picture(str(image_path), width=Emu(width_emu), height=Emu(height_emu))

    cap_p = None
    if caption:
        cap_p = doc.add_paragraph(caption)
        cap_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap_ppr = cap_p._p.get_or_add_pPr()
        cap_ind = cap_ppr.find(qn("w:ind"))
        if cap_ind is None:
            cap_ind = OxmlElement("w:ind")
            cap_ppr.append(cap_ind)
        cap_ind.set(qn("w:firstLine"), "0")
        cap_ind.set(qn("w:firstLineChars"), "0")

    if anchor_p_el is not None:
        anchor_p_el.addnext(p._p)
        if cap_p is not None:
            p._p.addnext(cap_p._p)

    ids = [image_path.name]
    if caption:
        ids.append(f"caption:{caption[:24]}")
    return ids


def _find_anchor_paragraph(doc: DocxDocument, target: dict[str, Any] | None):
    if not target:
        return None
    if "index" in target:
        idx = int(target["index"])
        if 0 <= idx < len(doc.paragraphs):
            return doc.paragraphs[idx]._p
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"Target paragraph index {idx} out of range.")
    needle = target.get("heading") or target.get("contains")
    if needle:
        for p in doc.paragraphs:
            if needle in p.text:
                return p._p
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"No paragraph matching {needle!r} found.")
    return None


def insert_images_batch(
    doc: DocxDocument,
    items: list[dict[str, Any]],
    *,
    default_width_ratio: float = 0.95,
) -> list[dict[str, Any]]:
    """Insert one or more images proportionally scaled to the current section content width."""
    box = get_section_content_box(doc, 0)
    results: list[dict[str, Any]] = []

    for idx, item in enumerate(items):
        img_raw = item.get("image") or item.get("path")
        if not img_raw:
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"Image item #{idx} missing 'image' path.")
        img_path = Path(img_raw).expanduser().resolve()

        ratio = float(item.get("max_width_ratio", default_width_ratio))
        ratio = max(0.1, min(ratio, 1.0))
        max_w = int(round(box.content_width_emu * ratio))
        if item.get("max_width_cm"):
            max_w = min(max_w, int(round(float(item["max_width_cm"]) * EMU_PER_CM)))
        max_h = int(round(box.content_height_emu * 0.85))

        w_emu, h_emu, (px_w, px_h) = compute_scaled_dimensions_emu(img_path, max_w, max_h)
        anchor = _find_anchor_paragraph(doc, item.get("after"))
        _insert_picture_paragraph(
            doc,
            img_path,
            w_emu,
            h_emu,
            anchor_p_el=anchor,
            align=str(item.get("align", "center")),
            caption=item.get("caption"),
        )
        results.append(
            {
                "image": img_path.name,
                "original_px": [px_w, px_h],
                "width_cm": round(w_emu / EMU_PER_CM, 2),
                "height_cm": round(h_emu / EMU_PER_CM, 2),
                "content_width_cm": box.content_width_cm,
                "fits_content_width": w_emu <= box.content_width_emu,
            }
        )
    return results
