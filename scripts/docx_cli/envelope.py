"""Compact JSON response envelope with workspace report spill and structured errors."""

from __future__ import annotations

import json
import os
import traceback
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

MAX_STDOUT_CHARS = 4000


def resolve_report_dir(
    report_dir: str | Path | None = None,
    context_path: str | Path | None = None,
) -> Path:
    """Resolve a workspace-local directory for spilled reports and diagnostics."""
    explicit = report_dir or os.environ.get("DOCX_REPORT_DIR")
    if explicit:
        return Path(explicit).expanduser().resolve()

    if context_path:
        try:
            ctx = Path(context_path).expanduser().resolve()
            for candidate in (ctx, *ctx.parents):
                if candidate.name == "outputs" and candidate.parent != candidate:
                    return candidate.parent / "reports"
        except OSError:
            pass

    return Path.cwd().resolve() / ".docx_reports"


def write_workspace_report(
    payload: dict[str, Any],
    *,
    action: str,
    report_dir: str | Path | None = None,
    context_path: str | Path | None = None,
    suffix: str = "",
) -> Path | None:
    """Write a full JSON payload to the workspace report directory; return path on success."""
    target_dir = resolve_report_dir(report_dir=report_dir, context_path=context_path)
    ts = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    safe_action = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in action) or "cmd"
    tag = f"_{suffix}" if suffix else ""
    report_file = target_dir / f"{safe_action}{tag}_{ts}_{os.getpid()}.json"
    try:
        target_dir.mkdir(parents=True, exist_ok=True)
        report_file.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        return report_file
    except OSError:
        return None


def build_success(
    action: str,
    summary: str,
    *,
    affected_ids: list[str] | None = None,
    warnings: list[str] | None = None,
    output_path: str | None = None,
    data: Any = None,
) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "ok": True,
        "action": action,
        "summary": summary,
        "affected_ids": affected_ids or [],
        "warnings": warnings or [],
    }
    if output_path is not None:
        payload["output_path"] = output_path
    if data is not None:
        payload["data"] = data
    return payload


def build_error(
    action: str,
    error_code: str,
    message: str,
    *,
    details: dict[str, Any] | None = None,
    hint: str | None = None,
) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "ok": False,
        "action": action,
        "error_code": error_code,
        "message": message,
    }
    if hint:
        payload["hint"] = hint
    if details:
        payload["details"] = details
    return payload


def format_traceback_details(exc: BaseException) -> dict[str, Any]:
    """Build structured diagnostic details for unexpected exceptions."""
    return {
        "exception_type": type(exc).__name__,
        "traceback": traceback.format_exc(),
    }


def serialize_envelope(
    payload: dict[str, Any],
    max_chars: int = MAX_STDOUT_CHARS,
    *,
    report_dir: str | Path | None = None,
    context_path: str | Path | None = None,
) -> tuple[str, bool]:
    """Serialize payload as compact JSON; spill oversized/error payloads into workspace reports/."""
    raw = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    is_error = payload.get("ok") is False
    explicit_report_dir = bool(report_dir or os.environ.get("DOCX_REPORT_DIR"))
    ctx = context_path or payload.get("output_path")

    if len(raw) <= max_chars and not (is_error and (payload.get("details") or explicit_report_dir)):
        return raw, False

    action = str(payload.get("action") or "cmd")
    report_path = write_workspace_report(
        payload,
        action=action,
        report_dir=report_dir,
        context_path=ctx,
        suffix="error" if is_error else "report",
    )

    if len(raw) <= max_chars:
        enriched = dict(payload)
        if report_path is not None:
            enriched["report_path"] = str(report_path)
            enriched_json = json.dumps(enriched, ensure_ascii=False, separators=(",", ":"))
            if len(enriched_json) <= max_chars:
                return enriched_json, False
        return raw, False

    shrunk = dict(payload)
    warnings = list(shrunk.get("warnings") or [])
    if report_path is not None:
        shrunk["report_path"] = str(report_path)
        warnings.append(
            f"Output exceeded {max_chars} chars; full payload saved to {report_path}. "
            "Use --offset/--limit/--section for smaller slices or inspect report_path."
        )
    else:
        warnings.append(
            f"Output exceeded {max_chars} chars and was truncated; narrow query with --offset/--limit/--section."
        )
    shrunk["warnings"] = warnings
    shrunk["truncated"] = True

    if "data" in shrunk:
        shrunk["data"] = {
            "_truncated": True,
            "report_path": str(report_path) if report_path else None,
            "hint": "Use --offset/--limit/--section for smaller slices, or read report_path.",
        }
    if "details" in shrunk and is_error:
        shrunk["details"] = {
            "_spilled": True,
            "report_path": str(report_path) if report_path else None,
        }

    compact = json.dumps(shrunk, ensure_ascii=False, separators=(",", ":"))
    if len(compact) > max_chars:
        compact = compact[: max_chars - 3] + "..."
    return compact, True


def emit_envelope(
    payload: dict[str, Any],
    max_chars: int = MAX_STDOUT_CHARS,
    *,
    report_dir: str | Path | None = None,
    context_path: str | Path | None = None,
) -> tuple[int, bool]:
    """Print serialized envelope to stdout and return (stdout_chars, truncated)."""
    text, truncated = serialize_envelope(
        payload,
        max_chars=max_chars,
        report_dir=report_dir,
        context_path=context_path,
    )
    print(text)
    return len(text), truncated
