"""Subcommand: merge-runs (coalesce fragmented XML text runs in word/document.xml)."""

from __future__ import annotations

import argparse
from pathlib import Path

from ..core.run_merger import merge_runs_docx
from ..envelope import build_success


def handle_merge_runs(args: argparse.Namespace) -> dict:
    src = Path(args.input).expanduser().resolve()
    out = Path(args.output).expanduser().resolve() if args.output else None
    merged_count, written = merge_runs_docx(src, out)
    return build_success(
        action="merge-runs",
        summary=f"Merged {merged_count} adjacent identically-formatted run(s) in {written.name}.",
        affected_ids=[written.name],
        output_path=str(written),
        data={"merged_runs": merged_count},
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p = subparsers.add_parser(
        "merge-runs",
        help="Merge adjacent identically-formatted XML runs to simplify search and editing",
    )
    p.add_argument("input", help="Source .docx/.dotx path")
    p.add_argument("-o", "--output", help="Output .docx path (default: overwrite input in place)")
    p.set_defaults(handler=handle_merge_runs, action_name="merge-runs")
