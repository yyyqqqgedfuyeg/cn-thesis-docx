"""Subcommand: toc (insert native Word Table of Contents + updateFields=true)."""

from __future__ import annotations

import argparse
from pathlib import Path

import docx

from ..core.toc_ops import insert_toc
from ..envelope import build_success
from ..errors import DocxCliError, ERR_FILE_NOT_FOUND


def handle_toc(args: argparse.Namespace) -> dict:
    src = Path(args.input).expanduser().resolve()
    if not src.is_file():
        raise DocxCliError(ERR_FILE_NOT_FOUND, f"Input .docx not found: {src}")
    out = Path(args.output).expanduser().resolve()
    out.parent.mkdir(parents=True, exist_ok=True)

    document = docx.Document(str(src))
    res = insert_toc(
        document,
        title=args.title,
        levels=args.levels,
        after_index=args.after_index,
        after_contains=args.after_contains,
        page_break_after=not args.no_page_break,
    )
    document.save(str(out))

    return build_success(
        action="toc",
        summary=f"Inserted Word TOC (levels={args.levels}) and enabled updateFields=true.",
        affected_ids=["toc_field"],
        output_path=str(out),
        data=res,
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p = subparsers.add_parser(
        "toc",
        help="Insert a native Word TOC field and enable auto-update on open",
    )
    p.add_argument("input", help="Source .docx path")
    p.add_argument("-o", "--output", required=True, help="Output .docx path")
    p.add_argument("--title", default="目  录", help="TOC heading title (default: '目  录')")
    p.add_argument("--levels", default="1-3", help="Heading levels range (default: '1-3')")
    pos_group = p.add_mutually_exclusive_group()
    pos_group.add_argument("--after-index", type=int, help="Insert TOC after paragraph at this index")
    pos_group.add_argument("--after-contains", help="Insert TOC after paragraph containing this substring")
    p.add_argument("--no-page-break", action="store_true", help="Do not add a page break after TOC")
    p.set_defaults(handler=handle_toc, action_name="toc")
