"""Parse Antigravity JSONL transcripts into timing & execution metrics."""

from __future__ import annotations

import json
import re
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .locator import ConversationInfo

_COMPLETED_AT_RE = re.compile(r"Completed At:\s*(\d{4}-\d{2}-\d{2}T[^\s]+)")
_SPILL_MARKERS = (
    "The tool's output was truncated",
    "Output saved to",
    "output was truncated",
    "saved to disk",
    "Output too large",
)


def _strip_timestamp_header(content: str) -> str:
    """Strip leading Antigravity Created At / Completed At header lines."""
    lines = content.splitlines()
    idx = 0
    while idx < len(lines) and idx < 4:
        stripped = lines[idx].strip()
        if stripped.startswith("Created At:") or stripped.startswith("Completed At:") or not stripped:
            idx += 1
        else:
            break
    return "\n".join(lines[idx:])


def _is_read_file_output(rec: dict[str, Any], body: str) -> bool:
    """Return True if this GENERIC record is a normal read_file response."""
    if rec.get("exit_code") is not None:
        return False
    return (
        body.startswith("Showing lines ")
        or body.startswith("Empty file")
        or body.startswith("Binary file")
    )


def _is_host_spill(rec: dict[str, Any], content: str) -> bool:
    """Detect genuine Antigravity host spill notices without false-positiving on read_file."""
    body = _strip_timestamp_header(content)
    if not body or _is_read_file_output(rec, body):
        return False
    head = "\n".join(body.splitlines()[:5])
    if ".system_generated/steps/" in head and "/output.txt" in head:
        return True
    return any(m in head for m in _SPILL_MARKERS)


def _is_cli_json_truncated(rec: dict[str, Any], content: str) -> bool:
    """Detect CLI self-reported truncated/spilled JSON envelopes in run_command output."""
    if rec.get("exit_code") is None:
        return False
    marker = "Command output:"
    pos = content.find(marker)
    if pos == -1:
        return False
    out = content[pos + len(marker) :]
    for ln in out.splitlines():
        s = ln.strip()
        if not (s.startswith("{") and s.endswith("}")):
            continue
        try:
            obj = json.loads(s)
        except json.JSONDecodeError:
            continue
        if isinstance(obj, dict):
            if obj.get("truncated") is True:
                return True
            data = obj.get("data")
            if isinstance(data, dict) and data.get("_truncated") is True:
                return True
    return False


def _parse_iso(ts: str | None) -> datetime | None:
    if not ts:
        return None
    raw = ts.strip()
    if raw.endswith("Z"):
        raw = raw[:-1] + "+00:00"
    try:
        dt = datetime.fromisoformat(raw)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.astimezone(timezone.utc)
    except ValueError:
        return None


def _fmt_iso_z(dt: datetime | None) -> str | None:
    if dt is None:
        return None
    return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _extract_written_file(tool_call: dict[str, Any]) -> str | None:
    name = tool_call.get("name", "")
    args = tool_call.get("args") or {}
    if name not in {"write_file", "edit_file"} or not isinstance(args, dict):
        return None
    path_val = args.get("Path") or args.get("path")
    if isinstance(path_val, str):
        return path_val.strip().strip('"')
    return None


def _scan_outputs_dir(outputs_dir: Path | None) -> tuple[list[str], int]:
    if not outputs_dir or not outputs_dir.is_dir():
        return [], 0
    files: list[str] = []
    text_chars = 0
    for item in sorted(outputs_dir.rglob("*")):
        if not item.is_file():
            continue
        rel = str(item.relative_to(outputs_dir))
        files.append(rel)
        if item.suffix.lower() in {".txt", ".md", ".json", ".xml", ".csv", ".html"}:
            try:
                text_chars += len(item.read_text(encoding="utf-8", errors="ignore"))
            except OSError:
                pass
    return files, text_chars


def _load_cli_metrics(cli_metrics_path: Path | None) -> list[dict[str, Any]]:
    if not cli_metrics_path or not cli_metrics_path.is_file():
        return []
    records: list[dict[str, Any]] = []
    for line in cli_metrics_path.read_text(encoding="utf-8", errors="ignore").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            records.append(json.loads(line))
        except json.JSONDecodeError:
            continue
    return records


def parse_transcript(
    transcript_path: Path,
    info: ConversationInfo | None = None,
    compact_transcript_path: Path | None = None,
    outputs_dir: Path | None = None,
    cli_metrics_path: Path | None = None,
    spill_char_threshold: int | None = None,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Parse an Antigravity transcript JSONL and return (timing_dict, metrics_dict).

    Note: ``spill_char_threshold`` is retained for signature compatibility only;
    spill detection now relies strictly on Antigravity host spill notices and
    CLI-reported ``truncated == true`` envelopes (never raw ``read_file`` size).
    """
    _ = spill_char_threshold
    raw_text = transcript_path.read_text(encoding="utf-8")
    lines = [ln for ln in raw_text.splitlines() if ln.strip()]

    tool_counts: Counter[str] = Counter()
    written_files: list[str] = []
    models_seen: list[str] = []

    input_tokens = 0
    cache_read_tokens = 0
    output_tokens = 0
    planner_turns = 0
    errors_encountered = 0
    tool_output_chars = 0
    max_tool_output_chars = 0
    truncated_tool_outputs = 0
    spill_detected = False

    start_dt: datetime | None = None
    end_dt: datetime | None = None

    def _update_bounds(dt: datetime | None) -> None:
        nonlocal start_dt, end_dt
        if dt is None:
            return
        if start_dt is None or dt < start_dt:
            start_dt = dt
        if end_dt is None or dt > end_dt:
            end_dt = dt

    for line in lines:
        try:
            rec = json.loads(line)
        except json.JSONDecodeError:
            continue

        _update_bounds(_parse_iso(rec.get("created_at")))
        step_type = rec.get("type", "")
        status = str(rec.get("status", "")).upper()

        if step_type == "PLANNER_RESPONSE":
            planner_turns += 1
            model = rec.get("model")
            if model and model not in models_seen:
                models_seen.append(str(model))
            input_tokens += int(rec.get("input_tokens") or 0)
            cache_read_tokens += int(rec.get("cache_read_tokens") or 0)
            output_tokens += int(rec.get("output_tokens") or 0)

            for tc in rec.get("tool_calls") or []:
                if not isinstance(tc, dict):
                    continue
                name = str(tc.get("name") or "unknown")
                tool_counts[name] += 1
                wf = _extract_written_file(tc)
                if wf and wf not in written_files:
                    written_files.append(wf)

        elif step_type == "GENERIC":
            exit_code = rec.get("exit_code")
            if exit_code is not None and int(exit_code) != 0:
                errors_encountered += 1
            elif status in {"ERROR", "FAILED"}:
                errors_encountered += 1

            content = rec.get("content") or ""
            if isinstance(content, str):
                content_len = len(content)
                tool_output_chars += content_len
                if content_len > max_tool_output_chars:
                    max_tool_output_chars = content_len
                if _is_host_spill(rec, content) or _is_cli_json_truncated(rec, content):
                    spill_detected = True
                match = _COMPLETED_AT_RE.search(content)
                if match:
                    _update_bounds(_parse_iso(match.group(1)))

            if rec.get("truncated_fields"):
                truncated_tool_outputs += 1

    # Also check compact transcript for truncation markers if full transcript was parsed.
    transcript_chars = len(raw_text)
    if compact_transcript_path and compact_transcript_path.is_file():
        compact_text = compact_transcript_path.read_text(encoding="utf-8")
        transcript_chars = len(compact_text)
        if transcript_path != compact_transcript_path:
            for ln in compact_text.splitlines():
                if '"truncated_fields"' in ln:
                    truncated_tool_outputs += 1

    duration_ms = 0
    if start_dt and end_dt:
        duration_ms = max(0, int(round((end_dt - start_dt).total_seconds() * 1000)))
    duration_seconds = round(duration_ms / 1000.0, 3)

    total_tokens = input_tokens + cache_read_tokens + output_tokens
    billable_non_cache_tokens = input_tokens + output_tokens

    scanned_files, scanned_text_chars = _scan_outputs_dir(outputs_dir)
    files_created = scanned_files if scanned_files else written_files
    cli_invocations = _load_cli_metrics(cli_metrics_path)
    if any(bool(item.get("truncated")) for item in cli_invocations):
        spill_detected = True

    timing = {
        "conversation_id": info.conversation_id if info else transcript_path.parents[2].name,
        "parent_conversation_id": info.parent_conversation_id if info else "",
        "agent_name": info.agent_name if info else "",
        "model": models_seen[0] if len(models_seen) == 1 else (",".join(models_seen) if models_seen else ""),
        "total_tokens": total_tokens,
        "input_tokens": input_tokens,
        "cache_read_tokens": cache_read_tokens,
        "output_tokens": output_tokens,
        "billable_non_cache_tokens": billable_non_cache_tokens,
        "duration_ms": duration_ms,
        "total_duration_seconds": duration_seconds,
        "executor_start": _fmt_iso_z(start_dt),
        "executor_end": _fmt_iso_z(end_dt),
        "executor_duration_seconds": duration_seconds,
    }

    metrics: dict[str, Any] = {
        "conversation_id": timing["conversation_id"],
        "tool_calls": dict(sorted(tool_counts.items())),
        "total_tool_calls": sum(tool_counts.values()),
        "total_steps": len(lines),
        "planner_turns": planner_turns,
        "files_created": files_created,
        "errors_encountered": errors_encountered,
        "output_chars": scanned_text_chars if scanned_files else tool_output_chars,
        "tool_output_chars": tool_output_chars,
        "max_tool_output_chars": max_tool_output_chars,
        "truncated_tool_outputs": truncated_tool_outputs,
        "tool_output_spill_detected": spill_detected,
        "transcript_chars": transcript_chars,
    }
    if cli_invocations:
        metrics["cli_invocations"] = cli_invocations

    return timing, metrics
