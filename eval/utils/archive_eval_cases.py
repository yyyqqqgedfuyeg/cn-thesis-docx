#!/usr/bin/env python3
"""Archive iteration-1..N eval runs into a unified eval/data/caseXX/ structure.

Layout produced:
  <eval_root>/
    index.html
    data/
      case01/
        eval_metadata.json
        benchmark/benchmark.json
        with-skill/
          raw/{transcript.jsonl, transcript_full.jsonl}
          split/{timing.json, metrics.json, grading.json}
          outputs/<deliverables>
          feedback/feedback.json
        no-skill/
          raw/...
          split/...
          outputs/...
          feedback/feedback.json
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from pathlib import Path
from typing import Any

from antigravity_logs.cleaner import clean_transcript_file

DEFAULT_BRAIN_DIR = Path.home() / ".gemini" / "antigravity" / "brain"
TEMP_OUTPUT_NAMES = {"converted.docx"}


def _read_json(path: Path) -> dict[str, Any] | None:
    if not path.is_file():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        return None


def _pick_latest_run(cfg_dir: Path) -> Path | None:
    runs = sorted(cfg_dir.glob("run-*"), key=lambda p: int(p.name.split("-")[1]) if p.name.split("-")[1].isdigit() else 0)
    return runs[-1] if runs else None


def _copy_raw_logs(timing: dict[str, Any] | None, raw_dir: Path, brain_dir: Path) -> list[str]:
    copied: list[str] = []
    if not timing or not timing.get("conversation_id"):
        return copied
    cid = str(timing["conversation_id"])
    logs_dir = brain_dir / cid / ".system_generated" / "logs"
    src = logs_dir / "transcript_full.jsonl"
    if not src.is_file():
        src = logs_dir / "transcript.jsonl"
    if src.is_file():
        dst = raw_dir / "transcript_clean.jsonl"
        clean_transcript_file(src, dst)
        copied.append(dst.name)
    return copied


def _archive_single_side(
    src_run: Path,
    dst_side: Path,
    brain_dir: Path,
    feedback_text: str,
) -> dict[str, Any]:
    raw_dir = dst_side / "raw"
    split_dir = dst_side / "split"
    out_dir = dst_side / "outputs"
    fb_dir = dst_side / "feedback"
    for d in (raw_dir, split_dir, out_dir, fb_dir):
        d.mkdir(parents=True, exist_ok=True)

    # Copy split files (timing, metrics, grading)
    timing = _read_json(src_run / "timing.json")
    metrics = _read_json(src_run / "metrics.json")
    grading = _read_json(src_run / "grading.json")
    for fname in ("timing.json", "metrics.json", "grading.json"):
        src_f = src_run / fname
        if src_f.is_file():
            shutil.copy2(src_f, split_dir / fname)

    # Copy raw Antigravity logs
    raw_files = _copy_raw_logs(timing, raw_dir, brain_dir)

    # Copy final outputs (skip stray intermediate temp files)
    src_outputs = src_run / "outputs"
    if src_outputs.is_dir():
        for f in sorted(src_outputs.iterdir()):
            if f.is_file() and f.name not in TEMP_OUTPUT_NAMES and not f.name.startswith("."):
                shutil.copy2(f, out_dir / f.name)

    # Initialize feedback/feedback.json (preserve existing user feedback if present)
    fb_file = fb_dir / "feedback.json"
    if not fb_file.is_file():
        fb_file.write_text(
            json.dumps({"feedback": feedback_text, "status": "pending"}, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )

    # Build summary slice for per-case benchmark.json
    g_sum = (grading or {}).get("summary", {})
    return {
        "pass_rate": g_sum.get("pass_rate", 0.0),
        "passed": g_sum.get("passed", 0),
        "failed": g_sum.get("failed", 0),
        "total": g_sum.get("total", 0),
        "time_seconds": (timing or {}).get("total_duration_seconds", 0.0),
        "tokens": (timing or {}).get("total_tokens", 0),
        "tool_calls": (metrics or {}).get("total_tool_calls", 0),
        "errors": (metrics or {}).get("errors_encountered", 0),
        "spill_detected": bool((metrics or {}).get("tool_output_spill_detected", False)),
        "raw_logs": raw_files,
    }


def archive_workspace(workspace_root: Path, eval_root: Path, brain_dir: Path = DEFAULT_BRAIN_DIR) -> list[str]:
    data_root = eval_root / "data"
    data_root.mkdir(parents=True, exist_ok=True)
    archived_cases: list[str] = []

    for iter_dir in sorted(workspace_root.glob("iteration-*")):
        iter_fb = _read_json(iter_dir / "feedback.json") or {}
        fb_by_run_id = {
            r.get("run_id", ""): r.get("feedback", "")
            for r in iter_fb.get("reviews", [])
            if isinstance(r, dict)
        }

        for eval_dir in sorted(iter_dir.glob("eval-*")):
            meta = _read_json(eval_dir / "eval_metadata.json") or {}
            eval_id = int(meta.get("eval_id", len(archived_cases) + 1))
            case_name = f"case{eval_id:02d}"
            case_dir = data_root / case_name
            case_dir.mkdir(parents=True, exist_ok=True)

            # Copy eval_metadata.json
            meta["case_id"] = case_name
            meta["source_iteration"] = iter_dir.name
            (case_dir / "eval_metadata.json").write_text(
                json.dumps(meta, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )

            case_bench: dict[str, Any] = {
                "case_id": case_name,
                "eval_id": eval_id,
                "eval_name": meta.get("eval_name") or eval_dir.name,
                "configurations": {},
            }

            for src_cfg, dst_cfg in (("with_skill", "with-skill"), ("without_skill", "no-skill")):
                cfg_dir = eval_dir / src_cfg
                if not cfg_dir.is_dir():
                    continue
                run_dir = _pick_latest_run(cfg_dir)
                if not run_dir:
                    continue
                run_key = f"{eval_dir.name}-{src_cfg}-{run_dir.name}"
                summary = _archive_single_side(
                    run_dir,
                    case_dir / dst_cfg,
                    brain_dir,
                    fb_by_run_id.get(run_key, ""),
                )
                case_bench["configurations"][dst_cfg] = summary

            bench_dir = case_dir / "benchmark"
            bench_dir.mkdir(parents=True, exist_ok=True)
            (bench_dir / "benchmark.json").write_text(
                json.dumps(case_bench, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
            archived_cases.append(case_name)

    return sorted(set(archived_cases))


def main() -> int:
    parser = argparse.ArgumentParser(description="Archive iteration runs into eval/data/caseXX/ structure.")
    parser.add_argument("--workspace", required=True, help="Root workspace dir containing iteration-*")
    parser.add_argument("--eval-root", required=True, help="Target eval/ root directory")
    args = parser.parse_args()

    cases = archive_workspace(
        Path(args.workspace).expanduser().resolve(),
        Path(args.eval_root).expanduser().resolve(),
    )
    print(json.dumps({"ok": True, "archived_cases": cases, "count": len(cases)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
