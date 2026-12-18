"""Subcommand: numbering (multilevel heading numbering + pageBreakBefore)."""

from __future__ import annotations

import argparse
from pathlib import Path

import docx

from ..core.numbering_ops import apply_multilevel_numbering
from ..envelope import build_success
from ..errors import DocxCliError, ERR_FILE_NOT_FOUND


def handle_numbering(args: argparse.Namespace) -> dict:
    src = Path(args.input).expanduser().resolve()
    if not src.is_file():
        raise DocxCliError(ERR_FILE_NOT_FOUND, f"Input .docx not found: {src}")
    out = Path(args.output).expanduser().resolve()
    out.parent.mkdir(parents=True, exist_ok=True)

    break_levels = [int(x.strip()) for x in (args.page_break_levels or "").split(",") if x.strip()]

    document = docx.Document(str(src))
    report = apply_multilevel_numbering(
        document,
        levels=args.levels,
        page_break_levels=break_levels,
        strip_leading_empty_before_breaks=not args.keep_empty_spacers,
    )
    document.save(str(out))

    bound = [f"L{item['level']}:{item['style_id']}({item['format']})" for item in report["bound_levels"]]
    return build_success(
        action="numbering",
        summary=(
            f"Applied {len(bound)}-level heading numbering (numId={report['num_id']}) "
            f"with pageBreakBefore on levels {report['page_break_levels']} "
            f"({report['headings_with_break']} headings updated, {report['empty_spacers_removed']} empty spacers removed)."
        ),
        affected_ids=bound,
        output_path=str(out),
        data=report,
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p = subparsers.add_parser(
        "numbering",
        help="Bind multilevel numbering (1, 1.1, 1.1.1) to Heading styles and configure pageBreakBefore",
    )
    p.add_argument("input", help="Source .docx path")
    p.add_argument("-o", "--output", required=True, help="Output .docx path")
    p.add_argument("--levels", type=int, default=3, help="Number of heading levels (1-4, default: 3)")
    p.add_argument(
        "--page-break-levels",
        default="1",
        help="Comma-separated heading levels that start on a new page (default: '1'; empty for none)",
    )
    p.add_argument(
        "--keep-empty-spacers",
        action="store_true",
        help="Keep empty spacer paragraphs immediately before page-breaking headings",
    )
    p.set_defaults(handler=handle_numbering, action_name="numbering")
