#!/usr/bin/env python3
"""Read-only verification script for Batch 3 DOCX outputs (cross-ref, OMML, comments, TOC)."""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"


def _w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def inspect_batch3(path: Path) -> dict[str, Any]:
    if not path.is_file() or not zipfile.is_zipfile(path):
        return {"ok": False, "error": f"Invalid or missing .docx: {path}"}

    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        doc_root = etree.fromstring(zf.read("word/document.xml"))
        settings_root = etree.fromstring(zf.read("word/settings.xml")) if "word/settings.xml" in names else None
        comments_root = etree.fromstring(zf.read("word/comments.xml")) if "word/comments.xml" in names else None
        ext_root = etree.fromstring(zf.read("word/commentsExtended.xml")) if "word/commentsExtended.xml" in names else None

    # 1. Bookmarks & REF / TOC fields
    bookmarks = [
        bm.get(_w("name"))
        for bm in doc_root.findall(".//" + _w("bookmarkStart"))
        if bm.get(_w("name")) and not bm.get(_w("name")).startswith("_")
    ]
    instr_texts = [
        (el.text or "").strip()
        for el in doc_root.findall(".//" + _w("instrText"))
        if (el.text or "").strip()
    ]
    # Also check fldSimple w:instr
    for fs in doc_root.findall(".//" + _w("fldSimple")):
        val = (fs.get(_w("instr")) or "").strip()
        if val:
            instr_texts.append(val)

    ref_fields = [t for t in instr_texts if "REF " in t.upper()]
    toc_fields = [t for t in instr_texts if "TOC " in t.upper() or t.upper() == "TOC"]

    # 2. updateFields in settings.xml
    update_fields_enabled = False
    if settings_root is not None:
        uf = settings_root.find(".//" + _w("updateFields"))
        if uf is not None:
            val = (uf.get(_w("val")) or "true").lower()
            update_fields_enabled = val in ("true", "1", "on")

    # 3. Native OMML formulas (<m:oMath>)
    omath_nodes = doc_root.findall(f".//{{{M_NS}}}oMath")
    omath_has_frac = bool(doc_root.findall(f".//{{{M_NS}}}f"))
    omath_has_rad = bool(doc_root.findall(f".//{{{M_NS}}}rad"))
    omath_has_nary = bool(doc_root.findall(f".//{{{M_NS}}}nary"))

    # 4. Comments & replies
    comments_list: list[dict[str, Any]] = []
    if comments_root is not None:
        for c in comments_root.findall(_w("comment")):
            text = "".join(t.text or "" for t in c.findall(".//" + _w("t"))).strip()
            comments_list.append(
                {
                    "id": c.get(_w("id")),
                    "author": c.get(_w("author")),
                    "text": text[:100],
                }
            )
    reply_links = 0
    if ext_root is not None:
        for ex in ext_root.findall(f".//{{{W15_NS}}}commentEx"):
            if ex.get(f"{{{W15_NS}}}paraIdParent"):
                reply_links += 1

    comment_starts = [el.get(_w("id")) for el in doc_root.findall(".//" + _w("commentRangeStart"))]

    # 5. Check body text for TOC title & literature survey addition
    all_text = "\n".join(
        "".join(t.text or "" for t in p.findall(".//" + _w("t")))
        for p in doc_root.findall(".//" + _w("p"))
    )

    return {
        "ok": True,
        "file": str(path),
        "bookmarks": bookmarks,
        "ref_fields": ref_fields,
        "toc_fields": toc_fields,
        "has_toc_title": "目" in all_text and "录" in all_text,
        "update_fields_enabled": update_fields_enabled,
        "omath_count": len(omath_nodes),
        "omath_structures": {"frac": omath_has_frac, "rad": omath_has_rad, "nary": omath_has_nary},
        "comment_count": len(comments_list),
        "comments": comments_list,
        "comment_reply_links": reply_links,
        "comment_anchor_ids": comment_starts,
        "has_literature_revision_keywords": any(k in all_text for k in ("文献", "近三年", "调研", "综述")),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify Batch 3 DOCX artifacts (read-only).")
    parser.add_argument("docx_path", help="Path to .docx file")
    args = parser.parse_args()
    report = inspect_batch3(Path(args.docx_path).expanduser().resolve())
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main())
