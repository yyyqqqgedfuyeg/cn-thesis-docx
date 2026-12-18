#!/usr/bin/env python3
"""Enrich benchmark.json & benchmark.md with real tokens, tool_calls, and spill metrics."""

from __future__ import annotations

import argparse
import json
import math
import sys
from pathlib import Path


def _stats(values: list[float]) -> dict[str, float]:
    if not values:
        return {"mean": 0.0, "stddev": 0.0, "min": 0.0, "max": 0.0}
    n = len(values)
    mean = sum(values) / n
    stddev = math.sqrt(sum((x - mean) ** 2 for x in values) / (n - 1)) if n > 1 else 0.0
    return {
        "mean": round(mean, 4),
        "stddev": round(stddev, 4),
        "min": round(min(values), 4),
        "max": round(max(values), 4),
    }


def enrich_benchmark(iteration_dir: Path) -> None:
    bench_path = iteration_dir / "benchmark.json"
    if not bench_path.is_file():
        raise FileNotFoundError(f"benchmark.json not found in {iteration_dir}")

    data = json.loads(bench_path.read_text(encoding="utf-8"))
    eval_dirs_by_id: dict[int, Path] = {}
    for d in sorted(iteration_dir.glob("eval-*")):
        meta = d / "eval_metadata.json"
        if meta.is_file():
            try:
                eid = int(json.loads(meta.read_text(encoding="utf-8")).get("eval_id", -1))
                eval_dirs_by_id[eid] = d
            except (ValueError, json.JSONDecodeError):
                pass

    by_config: dict[str, list[dict]] = {}
    for run in data.get("runs", []):
        eid = int(run.get("eval_id", -1))
        cfg = run.get("configuration", "")
        rnum = int(run.get("run_number", 1))
        eval_dir = eval_dirs_by_id.get(eid)
        if eval_dir:
            run["eval_name"] = eval_dir.name
            run_dir = eval_dir / cfg / f"run-{rnum}"
            timing_file = run_dir / "timing.json"
            metrics_file = run_dir / "metrics.json"
            res = run.setdefault("result", {})
            if timing_file.is_file():
                t = json.loads(timing_file.read_text(encoding="utf-8"))
                res["tokens"] = int(t.get("total_tokens", res.get("tokens", 0)))
                res["time_seconds"] = float(t.get("total_duration_seconds", res.get("time_seconds", 0.0)))
            if metrics_file.is_file():
                m = json.loads(metrics_file.read_text(encoding="utf-8"))
                res["tool_calls"] = int(m.get("total_tool_calls", res.get("tool_calls", 0)))
                res["errors"] = int(m.get("errors_encountered", res.get("errors", 0)))
                res["spill_detected"] = bool(m.get("tool_output_spill_detected", False))
        by_config.setdefault(cfg, []).append(run)

    run_summary: dict[str, dict] = {}
    for cfg, runs in by_config.items():
        run_summary[cfg] = {
            "pass_rate": _stats([r["result"].get("pass_rate", 0.0) for r in runs]),
            "time_seconds": _stats([r["result"].get("time_seconds", 0.0) for r in runs]),
            "tokens": _stats([r["result"].get("tokens", 0) for r in runs]),
            "tool_calls": _stats([r["result"].get("tool_calls", 0) for r in runs]),
            "errors": _stats([r["result"].get("errors", 0) for r in runs]),
            "spill_count": sum(1 for r in runs if r["result"].get("spill_detected")),
        }

    if "with_skill" in run_summary and "without_skill" in run_summary:
        ws, wo = run_summary["with_skill"], run_summary["without_skill"]
        run_summary["delta"] = {
            "pass_rate": f"{ws['pass_rate']['mean'] - wo['pass_rate']['mean']:+.2f}",
            "time_seconds": f"{ws['time_seconds']['mean'] - wo['time_seconds']['mean']:+.1f}",
            "tokens": f"{int(round(ws['tokens']['mean'] - wo['tokens']['mean'])):+d}",
            "tool_calls": f"{ws['tool_calls']['mean'] - wo['tool_calls']['mean']:+.1f}",
        }

    data["run_summary"] = run_summary
    bench_path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    # Regenerate markdown table cleanly in Chinese
    ws = run_summary.get("with_skill", {})
    wo = run_summary.get("without_skill", {})
    dl = run_summary.get("delta", {})
    md_lines = [
        f"# 技能基准评测汇总：{data.get('metadata', {}).get('skill_name', 'docx')}",
        "",
        "| 指标 | 使用技能 (With-Skill) | 无技能对照 (Without-Skill) | 差值 (Delta) |",
        "| :--- | ---: | ---: | ---: |",
        f"| 通过率 | {ws.get('pass_rate', {}).get('mean', 0)*100:.1f}% | {wo.get('pass_rate', {}).get('mean', 0)*100:.1f}% | {dl.get('pass_rate', '+0.00')} |",
        f"| 平均耗时 (s) | {ws.get('time_seconds', {}).get('mean', 0):.1f}s | {wo.get('time_seconds', {}).get('mean', 0):.1f}s | {dl.get('time_seconds', '+0.0')}s |",
        f"| 平均 Token | {int(round(ws.get('tokens', {}).get('mean', 0))):,} | {int(round(wo.get('tokens', {}).get('mean', 0))):,} | {dl.get('tokens', '+0')} |",
        f"| 平均工具调用 | {ws.get('tool_calls', {}).get('mean', 0):.1f} | {wo.get('tool_calls', {}).get('mean', 0):.1f} | {dl.get('tool_calls', '+0.0')} |",
        f"| 触发落盘次数 | {ws.get('spill_count', 0)} | {wo.get('spill_count', 0)} | — |",
        "",
    ]
    (iteration_dir / "benchmark.md").write_text("\n".join(md_lines), encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Enrich benchmark.json with real timing & metrics.")
    parser.add_argument("iteration_dir", help="Path to iteration directory containing benchmark.json")
    args = parser.parse_args()
    enrich_benchmark(Path(args.iteration_dir).expanduser().resolve())
    print(f"Enriched {args.iteration_dir}/benchmark.json and benchmark.md")
    return 0


if __name__ == "__main__":
    sys.exit(main())
