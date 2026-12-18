"""Subcommand: table (create, merge cells, fill text/image, three-line style, continuation split)."""

from __future__ import annotations

import argparse

import docx

from ..cli_io import add_spec_io_args, load_operations_spec, resolve_io_paths
from ..core.table_ops import TABLE_STYLE_PRESETS, execute_table_operations
from ..envelope import build_success


def handle_table(args: argparse.Namespace) -> dict:
    spec = load_operations_spec(args.spec)
    src, out = resolve_io_paths(args, spec, require_output=True)
    assert out is not None

    ops = spec["operations"]
    if args.style_preset:
        for op in ops:
            if isinstance(op, dict) and op.get("op") == "create_table" and "style_preset" not in op:
                op["style_preset"] = args.style_preset

    document = docx.Document(str(src))
    affected = execute_table_operations(document, ops)
    document.save(str(out))

    return build_success(
        action="table",
        summary=f"Executed {len(ops)} table operation(s) (total tables now: {len(document.tables)}).",
        affected_ids=affected[:50],
        output_path=str(out),
        data={"table_count": len(document.tables), "style_presets": list(TABLE_STYLE_PRESETS)},
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p = subparsers.add_parser(
        "table",
        help="Create tables, merge cells, fill text/images, apply three-line styling, and split continuation tables",
    )
    add_spec_io_args(p)
    p.add_argument("--spec", required=True, help="JSON manifest path or '-' with {\"operations\": [...]}")
    p.add_argument(
        "--style-preset",
        choices=TABLE_STYLE_PRESETS,
        default=None,
        help="Default table style preset for create_table operations (default, grid, three_line)",
    )
    p.set_defaults(handler=handle_table, action_name="table")
