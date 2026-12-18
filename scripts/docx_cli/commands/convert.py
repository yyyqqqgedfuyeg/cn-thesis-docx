"""Subcommand: convert (.doc/.rtf -> .docx via local Microsoft Word)."""

from __future__ import annotations

import argparse
from pathlib import Path

from ..core.word_bridge import convert_doc_to_docx
from ..envelope import build_success
from ..errors import DocxCliError, ERR_FILE_NOT_FOUND, ERR_UNSUPPORTED_FORMAT


def handle_convert(args: argparse.Namespace) -> dict:
    src = Path(args.input).expanduser().resolve()
    if not src.is_file():
        raise DocxCliError(ERR_FILE_NOT_FOUND, f"Input file not found: {src}")
    if src.suffix.lower() not in {".doc", ".docx", ".rtf"}:
        raise DocxCliError(
            ERR_UNSUPPORTED_FORMAT,
            f"Expected a .doc/.docx/.rtf input file, got: {src.suffix}",
        )
    out = convert_doc_to_docx(src, args.output)
    return build_success(
        action="convert",
        summary=f"Converted {src.name} to {out.name} via local Microsoft Word.",
        affected_ids=[out.name],
        output_path=str(out),
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p = subparsers.add_parser(
        "convert",
        help="Convert legacy .doc/.rtf to .docx using local Microsoft Word",
    )
    p.add_argument("input", help="Source .doc/.docx/.rtf file")
    p.add_argument("-o", "--output", help="Output .docx path (default: same dir with .docx extension)")
    p.set_defaults(handler=handle_convert, action_name="convert")
