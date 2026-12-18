"""Read existing DOCX comments with anchored text and add/reply comments cleanly."""

from __future__ import annotations

import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

from ..errors import DocxCliError, ERR_BATCH_SPEC_INVALID, ERR_FILE_NOT_FOUND
from .comment_xml import add_comment_satellites as _write_comment_satellites
from .ooxml_zip import rezip, safe_extract

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"


def _w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def read_comments(docx_path: Path) -> list[dict[str, Any]]:
    """Read all comments from a .docx with author, date, text, parent_id, and anchored body text."""
    if not docx_path.is_file():
        raise DocxCliError(ERR_FILE_NOT_FOUND, f"Document not found: {docx_path}")

    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        if "word/comments.xml" not in names:
            return []
        comments_root = etree.fromstring(zf.read("word/comments.xml"))
        doc_root = etree.fromstring(zf.read("word/document.xml")) if "word/document.xml" in names else None
        ext_root = etree.fromstring(zf.read("word/commentsExtended.xml")) if "word/commentsExtended.xml" in names else None

    # Map paraId -> parentParaId from commentsExtended.xml
    parent_para_map: dict[str, str] = {}
    if ext_root is not None:
        for ex in ext_root.findall(f".//{{{W15_NS}}}commentEx"):
            pid = ex.get(f"{{{W15_NS}}}paraId")
            ppid = ex.get(f"{{{W15_NS}}}paraIdParent")
            if pid and ppid:
                parent_para_map[pid] = ppid

    # Map comment_id -> anchored text & paragraph index in word/document.xml
    anchors: dict[str, dict[str, Any]] = {}
    if doc_root is not None:
        body = doc_root.find(_w("body"))
        if body is not None:
            active_ids: list[str] = []
            buf: dict[str, list[str]] = {}
            p_index_map: dict[str, int] = {}
            for p_idx, p_el in enumerate(body.findall(_w("p"))):
                for el in p_el.iter():
                    if el.tag == _w("commentRangeStart"):
                        cid = el.get(_w("id"))
                        if cid is not None:
                            active_ids.append(cid)
                            buf.setdefault(cid, [])
                            p_index_map.setdefault(cid, p_idx)
                    elif el.tag == _w("commentRangeEnd"):
                        cid = el.get(_w("id"))
                        if cid in active_ids:
                            active_ids.remove(cid)
                    elif el.tag == _w("t") and el.text:
                        for cid in active_ids:
                            buf[cid].append(el.text)
            for cid, chunks in buf.items():
                anchors[cid] = {
                    "paragraph_index": p_index_map.get(cid),
                    "anchored_text": "".join(chunks)[:120],
                }

    para_id_to_cid: dict[str, str] = {}
    raw_items: list[dict[str, Any]] = []
    for c in comments_root.findall(_w("comment")):
        cid = c.get(_w("id")) or ""
        para_id = ""
        for p in c.findall(_w("p")):
            pid = p.get(f"{{{W14_NS}}}paraId")
            if pid:
                para_id = pid
                para_id_to_cid[pid] = cid
                break
        text = "".join(t.text or "" for t in c.findall(".//" + _w("t"))).strip()
        anchor_info = anchors.get(cid, {})
        raw_items.append(
            {
                "id": int(cid) if cid.isdigit() else cid,
                "author": c.get(_w("author")) or "",
                "date": c.get(_w("date")) or "",
                "text": text,
                "para_id": para_id,
                "paragraph_index": anchor_info.get("paragraph_index"),
                "anchored_text": anchor_info.get("anchored_text", ""),
            }
        )

    for item in raw_items:
        ppid = parent_para_map.get(item.pop("para_id", ""))
        parent_cid = para_id_to_cid.get(ppid) if ppid else None
        item["parent_id"] = int(parent_cid) if parent_cid and parent_cid.isdigit() else parent_cid

    return raw_items


def _insert_comment_markers(
    unpacked_dir: Path,
    comment_id: int,
    *,
    target_contains: str | None = None,
    target_index: int | None = None,
    parent_id: int | None = None,
) -> int | None:
    doc_xml = unpacked_dir / "word" / "document.xml"
    tree = etree.parse(str(doc_xml))
    root = tree.getroot()
    body = root.find(_w("body"))
    if body is None:
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, "document.xml missing <w:body>.")

    paragraphs = body.findall(_w("p"))
    target_p = None
    matched_idx = None

    if parent_id is not None:
        # Anchor reply onto the same paragraph containing parent_id's commentRangeStart
        for idx, p in enumerate(paragraphs):
            for rs in p.findall(_w("commentRangeStart")):
                if rs.get(_w("id")) == str(parent_id):
                    target_p = p
                    matched_idx = idx
                    break
            if target_p is not None:
                break

    if target_p is None and target_index is not None:
        if 0 <= target_index < len(paragraphs):
            target_p = paragraphs[target_index]
            matched_idx = target_index
        else:
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"Paragraph index {target_index} out of range.")

    if target_p is None and target_contains:
        for idx, p in enumerate(paragraphs):
            txt = "".join(t.text or "" for t in p.findall(".//" + _w("t")))
            if target_contains in txt:
                target_p = p
                matched_idx = idx
                break
        if target_p is None:
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, f"No paragraph matching {target_contains!r} found.")

    if target_p is None:
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, "Must specify target_contains, target_index, or valid parent_id.")

    c_start = etree.Element(_w("commentRangeStart"))
    c_start.set(_w("id"), str(comment_id))
    c_end = etree.Element(_w("commentRangeEnd"))
    c_end.set(_w("id"), str(comment_id))

    ref_r = etree.Element(_w("r"))
    rpr = etree.SubElement(ref_r, _w("rPr"))
    rstyle = etree.SubElement(rpr, _w("rStyle"))
    rstyle.set(_w("val"), "CommentReference")
    cref = etree.SubElement(ref_r, _w("commentReference"))
    cref.set(_w("id"), str(comment_id))

    ppr = target_p.find(_w("pPr"))
    insert_pos = list(target_p).index(ppr) + 1 if ppr is not None else 0
    target_p.insert(insert_pos, c_start)
    target_p.append(c_end)
    target_p.append(ref_r)

    tree.write(str(doc_xml), xml_declaration=True, encoding="UTF-8", standalone=True)
    return matched_idx


def add_anchored_comment(
    input_docx: Path,
    output_docx: Path,
    *,
    text: str,
    author: str = "Reviewer",
    initials: str = "R",
    target_contains: str | None = None,
    target_index: int | None = None,
    parent_id: int | None = None,
) -> dict[str, Any]:
    """Add a comment (or reply) and automatically insert anchor markers into word/document.xml."""
    if not input_docx.is_file():
        raise DocxCliError(ERR_FILE_NOT_FOUND, f"Document not found: {input_docx}")

    existing = read_comments(input_docx)
    numeric_ids = [int(c["id"]) for c in existing if isinstance(c["id"], int)]
    next_id = max(numeric_ids, default=-1) + 1

    with tempfile.TemporaryDirectory(prefix="docx_comment_") as tmp:
        unpacked = Path(tmp) / "unpacked"
        with zipfile.ZipFile(input_docx, "r") as zf:
            safe_extract(zf, unpacked)

        assigned_id, _para_id, msg = _write_comment_satellites(
            unpacked,
            text,
            comment_id=next_id,
            author=author,
            initials=initials,
            parent_id=parent_id,
        )
        if msg.startswith("Error:"):
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, msg)

        matched_idx = _insert_comment_markers(
            unpacked,
            assigned_id,
            target_contains=target_contains,
            target_index=target_index,
            parent_id=parent_id,
        )

        output_docx.parent.mkdir(parents=True, exist_ok=True)
        rezip(unpacked, output_docx)

    return {
        "comment_id": assigned_id,
        "author": author,
        "parent_id": parent_id,
        "paragraph_index": matched_idx,
    }
