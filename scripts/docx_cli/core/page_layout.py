"""Page layout geometry helpers (content width / height in EMU & twips)."""

from __future__ import annotations

from dataclasses import dataclass

from docx.document import Document as DocxDocument

EMU_PER_INCH = 914400
EMU_PER_TWIP = 635
EMU_PER_CM = 360000


@dataclass(frozen=True)
class PageContentBox:
    page_width_emu: int
    page_height_emu: int
    left_margin_emu: int
    right_margin_emu: int
    top_margin_emu: int
    bottom_margin_emu: int

    @property
    def content_width_emu(self) -> int:
        return max(EMU_PER_CM, self.page_width_emu - self.left_margin_emu - self.right_margin_emu)

    @property
    def content_height_emu(self) -> int:
        return max(EMU_PER_CM, self.page_height_emu - self.top_margin_emu - self.bottom_margin_emu)

    @property
    def content_width_twips(self) -> int:
        return int(round(self.content_width_emu / EMU_PER_TWIP))

    @property
    def content_width_cm(self) -> float:
        return round(self.content_width_emu / EMU_PER_CM, 2)


def get_section_content_box(doc: DocxDocument, section_index: int = 0) -> PageContentBox:
    """Return usable page content width/height for a given section (defaults to A4 if unset)."""
    if not doc.sections:
        # Fallback A4 (21.0 x 29.7 cm) with 2.5cm margins
        return PageContentBox(
            page_width_emu=int(21.0 * EMU_PER_CM),
            page_height_emu=int(29.7 * EMU_PER_CM),
            left_margin_emu=int(2.5 * EMU_PER_CM),
            right_margin_emu=int(2.5 * EMU_PER_CM),
            top_margin_emu=int(2.54 * EMU_PER_CM),
            bottom_margin_emu=int(2.54 * EMU_PER_CM),
        )
    idx = max(0, min(section_index, len(doc.sections) - 1))
    sec = doc.sections[idx]
    return PageContentBox(
        page_width_emu=int(sec.page_width or int(21.0 * EMU_PER_CM)),
        page_height_emu=int(sec.page_height or int(29.7 * EMU_PER_CM)),
        left_margin_emu=int(sec.left_margin or int(2.5 * EMU_PER_CM)),
        right_margin_emu=int(sec.right_margin or int(2.5 * EMU_PER_CM)),
        top_margin_emu=int(sec.top_margin or int(2.54 * EMU_PER_CM)),
        bottom_margin_emu=int(sec.bottom_margin or int(2.54 * EMU_PER_CM)),
    )
