"""Subcommand: word {refresh, export-pdf, open} (cross-platform local Microsoft Word bridge)."""

from __future__ import annotations

import argparse

from ..core.word_bridge import export_to_pdf, open_in_word, refresh_document_fields_detailed
from ..envelope import build_success


def handle_word_refresh(args: argparse.Namespace) -> dict:
    res = refresh_document_fields_detailed(args.input, args.output)
    out = res["output_path"]
    return build_success(
        action="word refresh",
        summary=(
            f"Refreshed {res['toc_updated']} TOC(s) and {res['fields_updated']} non-TOC field(s) "
            f"in {out.name} via local Microsoft Word."
        ),
        affected_ids=[out.name],
        output_path=str(out),
        data={"toc_updated": res["toc_updated"], "fields_updated": res["fields_updated"]},
    )


def handle_word_export_pdf(args: argparse.Namespace) -> dict:
    pdf_path = export_to_pdf(args.input, args.output, refresh_fields=not args.no_refresh)
    return build_success(
        action="word export-pdf",
        summary=f"Exported {pdf_path.name} ({pdf_path.stat().st_size} bytes) via local Microsoft Word.",
        affected_ids=[pdf_path.name],
        output_path=str(pdf_path),
        data={"size_bytes": pdf_path.stat().st_size, "refreshed_fields": not args.no_refresh},
    )


def handle_word_open(args: argparse.Namespace) -> dict:
    opened = open_in_word(args.input)
    return build_success(
        action="word open",
        summary=f"Opened {opened.name} in local Microsoft Word for manual preview.",
        affected_ids=[opened.name],
        output_path=str(opened),
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p_word = subparsers.add_parser(
        "word",
        help="Invoke local Microsoft Word to refresh fields, export PDF, or open preview",
    )
    word_sub = p_word.add_subparsers(dest="word_action", required=True)

    p_ref = word_sub.add_parser("refresh", help="Refresh TOC and REF fields via local Microsoft Word")
    p_ref.add_argument("input", help="Source .docx path")
    p_ref.add_argument("-o", "--output", help="Output .docx path (default: save in place)")
    p_ref.set_defaults(handler=handle_word_refresh, action_name="word refresh")

    p_pdf = word_sub.add_parser("export-pdf", help="Export .docx to .pdf via local Microsoft Word")
    p_pdf.add_argument("input", help="Source .docx path")
    p_pdf.add_argument("-o", "--output", help="Output .pdf path (default: same name with .pdf)")
    p_pdf.add_argument("--no-refresh", action="store_true", help="Skip refreshing fields before PDF export")
    p_pdf.set_defaults(handler=handle_word_export_pdf, action_name="word export-pdf")

    p_open = word_sub.add_parser("open", help="Open .docx in local Microsoft Word for manual preview")
    p_open.add_argument("input", help="Source .docx path")
    p_open.set_defaults(handler=handle_word_open, action_name="word open")
