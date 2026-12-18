"""Subcommand registry for the unified docx_tool CLI."""

from __future__ import annotations

import argparse

from .. import __version__
from ..envelope import build_success
from . import (
    clean,
    comment,
    convert,
    cross_ref,
    edit,
    formula,
    image,
    inspect_doc,
    merge_runs,
    numbering,
    style,
    table,
    toc,
    word,
)

REGISTERED_COMMANDS: tuple[str, ...] = (
    "health",
    "convert",
    "clean",
    "inspect",
    "style",
    "edit",
    "numbering",
    "image",
    "table",
    "cross-ref",
    "formula",
    "comment",
    "toc",
    "merge-runs",
    "word",
)


def _handle_health(args: argparse.Namespace) -> dict:
    return build_success(
        action="health",
        summary=f"docx_cli v{__version__} ready ({len(REGISTERED_COMMANDS)} commands registered).",
        data={
            "version": __version__,
            "commands": list(REGISTERED_COMMANDS),
        },
    )


def register_commands(subparsers: argparse._SubParsersAction) -> None:
    """Register all CLI subcommands."""
    p_health = subparsers.add_parser("health", help="Verify CLI runtime and list available commands")
    p_health.set_defaults(handler=_handle_health, action_name="health")

    convert.register(subparsers)
    clean.register(subparsers)
    inspect_doc.register(subparsers)
    style.register(subparsers)
    edit.register(subparsers)
    numbering.register(subparsers)
    image.register(subparsers)
    table.register(subparsers)
    cross_ref.register(subparsers)
    formula.register(subparsers)
    comment.register(subparsers)
    toc.register(subparsers)
    merge_runs.register(subparsers)
    word.register(subparsers)
