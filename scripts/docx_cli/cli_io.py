"""Shared CLI argument helpers, I/O path resolution, and JSON manifest loading."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

from .errors import DocxCliError, ERR_BATCH_SPEC_INVALID, ERR_FILE_NOT_FOUND, ERR_INVALID_ARGS


def add_spec_io_args(parser: argparse.ArgumentParser) -> None:
    """Register unified positional input (plus optional -i/--input) and -o/--output flags."""
    parser.add_argument("input", nargs="?", help="Source .docx path (may also be set in --spec JSON)")
    parser.add_argument(
        "-i",
        "--input",
        dest="input_flag",
        help="Explicit input .docx path override (alias for positional input)",
    )
    parser.add_argument("-o", "--output", help="Output .docx path (may also be set in --spec JSON)")


def load_json_spec(spec_source: str, *, allow_inline: bool = False) -> Any:
    """Load JSON from a file path, '-' (stdin), or optionally an inline JSON string."""
    if spec_source == "-":
        raw = sys.stdin.read()
    else:
        path = Path(spec_source).expanduser().resolve()
        if path.is_file():
            raw = path.read_text(encoding="utf-8")
        elif allow_inline and spec_source.lstrip().startswith(("{", "[")):
            raw = spec_source
        else:
            raise DocxCliError(ERR_FILE_NOT_FOUND, f"JSON spec file not found: {path}")

    try:
        return json.loads(raw)
    except json.JSONDecodeError as exc:
        raise DocxCliError(
            ERR_BATCH_SPEC_INVALID,
            f"Invalid JSON in --spec: {exc.msg}",
            details={"line": exc.lineno, "column": exc.colno},
        ) from exc


def load_operations_spec(spec_source: str) -> dict[str, Any]:
    """Load and validate a JSON manifest containing an 'operations' list."""
    data = load_json_spec(spec_source)
    if not isinstance(data, dict) or not isinstance(data.get("operations"), list):
        raise DocxCliError(
            ERR_BATCH_SPEC_INVALID,
            "JSON spec must be an object containing an 'operations' list.",
        )
    return data


def resolve_io_paths(
    args: argparse.Namespace,
    spec: dict[str, Any] | None = None,
    *,
    require_output: bool = True,
) -> tuple[Path, Path | None]:
    """Resolve input/output paths from CLI args (positional or -i/-o) with JSON spec fallback."""
    spec_in = spec.get("input") if isinstance(spec, dict) else None
    spec_out = spec.get("output") if isinstance(spec, dict) else None

    in_raw = getattr(args, "input_flag", None) or getattr(args, "input", None) or spec_in
    out_raw = getattr(args, "output", None) or spec_out

    if not in_raw:
        raise DocxCliError(
            ERR_INVALID_ARGS,
            "Input .docx path is required (pass positional input, -i/--input, or 'input' in --spec).",
        )
    src = Path(str(in_raw)).expanduser().resolve()
    if not src.is_file():
        raise DocxCliError(ERR_FILE_NOT_FOUND, f"Input file not found: {src}")

    if not out_raw:
        if require_output:
            raise DocxCliError(
                ERR_INVALID_ARGS,
                "Output .docx path is required (pass -o/--output or 'output' in --spec).",
            )
        return src, None

    out = Path(str(out_raw)).expanduser().resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    return src, out


def parse_bool_arg(val: str | None) -> bool | None:
    """Parse an explicit boolean CLI value ('true'/'false')."""
    if val is None:
        return None
    low = str(val).strip().lower()
    if low in ("1", "true", "yes", "on"):
        return True
    if low in ("0", "false", "no", "off"):
        return False
    raise DocxCliError(ERR_INVALID_ARGS, f"Invalid boolean value: {val!r} (expected true/false).")
