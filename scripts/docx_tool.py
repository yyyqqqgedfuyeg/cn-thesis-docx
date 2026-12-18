#!/usr/bin/env python3
"""Unified CLI entrypoint for the Chinese & bilingual academic DOCX skill."""

from __future__ import annotations

import argparse
import sys

from docx_cli import (
    DocxCliError,
    MetricsRecorder,
    __version__,
    build_error,
    emit_envelope,
    format_traceback_details,
)
from docx_cli.commands import register_commands
from docx_cli.errors import ERR_INTERNAL, ERR_INVALID_ARGS


class _StructuredArgumentParser(argparse.ArgumentParser):
    """ArgumentParser that raises DocxCliError instead of printing raw usage text to stderr."""

    def error(self, message: str) -> None:  # noqa: D401
        raise DocxCliError(
            ERR_INVALID_ARGS,
            message,
            details={"prog": self.prog},
            exit_code=2,
        )


def build_parser() -> argparse.ArgumentParser:
    parser = _StructuredArgumentParser(
        prog="docx_tool.py",
        description="Unified CLI for Chinese & bilingual academic Word (.doc/.docx) workflows.",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument(
        "--metrics-log",
        help="Optional JSONL file path for lightweight local CLI invocation metrics (or DOCX_METRICS_LOG).",
    )
    parser.add_argument(
        "--report-dir",
        help="Workspace directory for spilled full JSON reports and error diagnostics (or DOCX_REPORT_DIR).",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)
    register_commands(subparsers)
    return parser


def _resolve_context_path(args: argparse.Namespace) -> str | None:
    for attr in ("output", "input_flag", "input"):
        val = getattr(args, attr, None)
        if isinstance(val, str) and val.strip():
            return val
    return None


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    action = "cli"
    ctx_path: str | None = None
    metrics_log: str | None = None
    report_dir: str | None = None
    recorder = MetricsRecorder(action=action)

    try:
        args = parser.parse_args(argv)
        action = getattr(args, "action_name", args.command)
        metrics_log = args.metrics_log
        report_dir = args.report_dir
        recorder = MetricsRecorder(action=action, metrics_log=metrics_log)
        ctx_path = _resolve_context_path(args)
        payload = args.handler(args)
        exit_code = 0 if payload.get("ok", False) else 1
    except DocxCliError as exc:
        hint = "Run subcommand with --help to inspect valid options." if exc.error_code == ERR_INVALID_ARGS else None
        payload = build_error(action, exc.error_code, exc.message, details=exc.details, hint=hint)
        exit_code = exc.exit_code
    except Exception as exc:  # pragma: no cover - safety net
        payload = build_error(
            action,
            ERR_INTERNAL,
            f"{type(exc).__name__}: {exc}",
            details=format_traceback_details(exc),
            hint="Inspect report_path for full traceback and input context.",
        )
        exit_code = 1

    stdout_chars, truncated = emit_envelope(
        payload,
        report_dir=report_dir,
        context_path=ctx_path,
    )
    recorder.record(stdout_chars=stdout_chars, truncated=truncated, exit_code=exit_code)
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
