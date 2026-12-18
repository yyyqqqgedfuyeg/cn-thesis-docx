#!/usr/bin/env python3
"""CLI tool to locate Antigravity logs and generate timing.json & metrics.json.

Examples:
    # List recent subagents under a parent conversation
    python3 eval/utils/parse_antigravity_log.py locate --parent <parent_id>

    # Inspect a specific conversation_id and verify its log file paths
    python3 eval/utils/parse_antigravity_log.py locate --id <conversation_id>

    # Extract timing.json and metrics.json for a subagent run
    python3 eval/utils/parse_antigravity_log.py extract --id <conversation_id> --out-dir <run_dir>
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from antigravity_logs import find_conversations, get_conversation_info, parse_transcript, write_eval_artifacts


def _emit(payload: dict, exit_code: int = 0) -> int:
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    return exit_code


def _cmd_locate(args: argparse.Namespace) -> int:
    if args.id:
        info = get_conversation_info(args.id, app_data_dir=args.app_data_dir)
        found = bool(info.transcript_path or info.transcript_full_path)
        return _emit(
            {
                "ok": found,
                "action": "locate",
                "conversation": info.to_dict(),
                "error": None if found else f"No transcript log found in {info.log_dir}",
            },
            exit_code=0 if found else 1,
        )

    items = find_conversations(
        app_data_dir=args.app_data_dir,
        parent_id=args.parent,
        subagents_only=args.subagents_only,
        agent_name=args.agent_name,
        limit=args.limit,
    )
    return _emit(
        {
            "ok": True,
            "action": "locate",
            "count": len(items),
            "conversations": [item.to_dict() for item in items],
        }
    )


def _cmd_extract(args: argparse.Namespace) -> int:
    info = None
    compact_path: Path | None = None

    if args.transcript:
        transcript_path = Path(args.transcript).expanduser().resolve()
        if not transcript_path.is_file():
            return _emit(
                {"ok": False, "action": "extract", "error": f"Transcript not found: {transcript_path}"},
                exit_code=1,
            )
    else:
        if not args.id:
            return _emit(
                {"ok": False, "action": "extract", "error": "Either --id or --transcript is required"},
                exit_code=2,
            )
        info = get_conversation_info(args.id, app_data_dir=args.app_data_dir)
        chosen = info.transcript_full_path or info.transcript_path
        if not chosen:
            return _emit(
                {
                    "ok": False,
                    "action": "extract",
                    "error": f"No transcript found for {args.id} in {info.log_dir}",
                },
                exit_code=1,
            )
        transcript_path = Path(chosen)
        if info.transcript_path:
            compact_path = Path(info.transcript_path)

    outputs_dir = Path(args.outputs_dir).expanduser().resolve() if args.outputs_dir else None
    cli_metrics = Path(args.cli_metrics).expanduser().resolve() if args.cli_metrics else None

    timing, metrics = parse_transcript(
        transcript_path=transcript_path,
        info=info,
        compact_transcript_path=compact_path,
        outputs_dir=outputs_dir,
        cli_metrics_path=cli_metrics,
    )

    out_dir = Path(args.out_dir).expanduser().resolve()
    timing_path, metrics_path = write_eval_artifacts(out_dir, timing, metrics)

    return _emit(
        {
            "ok": True,
            "action": "extract",
            "conversation_id": timing["conversation_id"],
            "source_transcript": str(transcript_path),
            "timing_path": str(timing_path),
            "metrics_path": str(metrics_path),
            "summary": {
                "total_tokens": timing["total_tokens"],
                "duration_ms": timing["duration_ms"],
                "total_tool_calls": metrics["total_tool_calls"],
                "errors_encountered": metrics["errors_encountered"],
                "tool_output_spill_detected": metrics["tool_output_spill_detected"],
            },
        }
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Locate and parse Antigravity session/subagent logs.")
    parser.add_argument("--app-data-dir", help="Override Antigravity appDataDir (default ~/.gemini/antigravity)")
    sub = parser.add_subparsers(dest="command", required=True)

    p_loc = sub.add_parser("locate", help="Locate conversation or subagent log paths")
    p_loc.add_argument("--id", help="Exact conversation_id to look up")
    p_loc.add_argument("--parent", help="Filter subagents by parent_conversation_id")
    p_loc.add_argument("--subagents-only", action="store_true", help="List only subagent conversations")
    p_loc.add_argument("--agent-name", help="Filter by substring of agent_name")
    p_loc.add_argument("--limit", type=int, default=10, help="Max results (default 10)")
    p_loc.set_defaults(func=_cmd_locate)

    p_ext = sub.add_parser("extract", help="Parse transcript and write timing.json & metrics.json")
    p_ext.add_argument("--id", help="Exact conversation_id to parse")
    p_ext.add_argument("--transcript", help="Direct path to transcript.jsonl or transcript_full.jsonl")
    p_ext.add_argument("--out-dir", required=True, help="Directory to write timing.json and metrics.json")
    p_ext.add_argument("--outputs-dir", help="Optional run outputs/ directory to scan created files")
    p_ext.add_argument("--cli-metrics", help="Optional CLI --metrics-log JSONL file to merge")
    p_ext.set_defaults(func=_cmd_extract)

    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
