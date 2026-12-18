"""Clean verbose Antigravity JSONL transcripts before archiving into raw/."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

_TIMESTAMPS_HEADER_RE = re.compile(r"^(?:Created At:[^\n]*\n)?(?:Completed At:[^\n]*\n)?")


def _clip(text: str, limit: int) -> str:
    cleaned = _TIMESTAMPS_HEADER_RE.sub("", text).strip()
    if len(cleaned) <= limit:
        return cleaned
    return cleaned[:limit] + f"... [+{len(cleaned) - limit} chars]"


def _clean_tool_call(tc: dict[str, Any], arg_limit: int) -> dict[str, Any]:
    raw_args = tc.get("args") or {}
    slim_args: dict[str, str] = {}
    if isinstance(raw_args, dict):
        for k, v in raw_args.items():
            s = str(v)
            slim_args[str(k)] = s if len(s) <= arg_limit else s[:arg_limit] + f"... [+{len(s) - arg_limit} chars]"
    return {"name": tc.get("name", ""), "args": slim_args}


def clean_transcript_file(
    src_jsonl: Path,
    dst_jsonl: Path,
    *,
    content_limit: int = 350,
    arg_limit: int = 180,
) -> dict[str, int]:
    """Produce a compact, context-friendly transcript_clean.jsonl preserving all analytical signals."""
    raw_bytes = src_jsonl.stat().st_size
    out_lines: list[str] = []

    for line in src_jsonl.read_text(encoding="utf-8", errors="ignore").splitlines():
        if not line.strip():
            continue
        try:
            rec = json.loads(line)
        except json.JSONDecodeError:
            continue

        slim: dict[str, Any] = {
            "step": rec.get("step_index"),
            "type": rec.get("type"),
            "status": rec.get("status"),
            "created_at": rec.get("created_at"),
        }

        if rec.get("type") == "PLANNER_RESPONSE":
            slim["model"] = rec.get("model")
            slim["tokens"] = {
                "in": rec.get("input_tokens", 0),
                "cache": rec.get("cache_read_tokens", 0),
                "out": rec.get("output_tokens", 0),
            }
            if rec.get("tool_calls"):
                slim["tool_calls"] = [
                    _clean_tool_call(tc, arg_limit)
                    for tc in rec["tool_calls"]
                    if isinstance(tc, dict)
                ]
        else:
            if rec.get("exit_code") is not None:
                slim["exit_code"] = rec.get("exit_code")
            if rec.get("truncated_fields"):
                slim["truncated"] = True
            content = rec.get("content")
            if isinstance(content, str) and content.strip():
                slim["original_chars"] = len(content)
                slim["content"] = _clip(content, content_limit)

        out_lines.append(json.dumps(slim, ensure_ascii=False, separators=(",", ":")))

    dst_jsonl.parent.mkdir(parents=True, exist_ok=True)
    dst_jsonl.write_text("\n".join(out_lines) + "\n", encoding="utf-8")
    return {"raw_bytes": raw_bytes, "clean_bytes": dst_jsonl.stat().st_size, "steps": len(out_lines)}
