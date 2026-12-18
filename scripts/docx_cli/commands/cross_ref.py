"""Subcommand: cross-ref (native Word bookmarks + REF fields + updateFields)."""

from __future__ import annotations

import argparse

import docx

from ..cli_io import add_spec_io_args, load_operations_spec, resolve_io_paths
from ..core.cross_ref_ops import execute_cross_ref_operations
from ..envelope import build_success


def handle_cross_ref(args: argparse.Namespace) -> dict:
    spec = load_operations_spec(args.spec)
    src, out = resolve_io_paths(args, spec, require_output=True)
    assert out is not None

    document = docx.Document(str(src))
    affected = execute_cross_ref_operations(document, spec["operations"])
    document.save(str(out))

    return build_success(
        action="cross-ref",
        summary=f"Executed {len(spec['operations'])} cross-reference operation(s) and enabled updateFields.",
        affected_ids=affected[:50],
        output_path=str(out),
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p = subparsers.add_parser(
        "cross-ref",
        help="Insert native Word bookmarks and dynamic REF cross-reference fields",
    )
    add_spec_io_args(p)
    p.add_argument("--spec", required=True, help="JSON manifest path or '-' with {\"operations\": [...]}")
    p.set_defaults(handler=handle_cross_ref, action_name="cross-ref")
