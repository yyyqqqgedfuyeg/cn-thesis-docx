"""Subcommand: edit (batch paragraph and table cell mutations with style inheritance)."""

from __future__ import annotations

import argparse

import docx

from ..cli_io import add_spec_io_args, load_operations_spec, resolve_io_paths
from ..core.paragraph_ops import execute_batch_operations
from ..envelope import build_success


def handle_edit(args: argparse.Namespace) -> dict:
    spec = load_operations_spec(args.spec)
    src, out = resolve_io_paths(args, spec, require_output=True)
    assert out is not None

    document = docx.Document(str(src))
    affected = execute_batch_operations(document, spec["operations"])
    document.save(str(out))

    return build_success(
        action="edit",
        summary=f"Executed {len(spec['operations'])} batch operation(s) ({len(affected)} target(s) updated).",
        affected_ids=affected[:50],
        output_path=str(out),
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p = subparsers.add_parser(
        "edit",
        help="Execute batch paragraph and table cell edits from a JSON spec while inheriting styles",
    )
    add_spec_io_args(p)
    p.add_argument("--spec", required=True, help="JSON manifest path or '-' with {\"operations\": [...]}")
    p.set_defaults(handler=handle_edit, action_name="edit")
