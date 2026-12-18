#!/usr/bin/env python3
"""Localized Chinese Eval Viewer supporting both iteration-* and eval/data/caseXX/ layouts."""

from __future__ import annotations

import argparse
import base64
import json
import math
import mimetypes
import sys
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from typing import Any

from docx_preview import render_docx_to_html

METADATA_FILES = {"transcript.md", "user_notes.md", "metrics.json", "timing.json", "grading.json"}
TEXT_EXTENSIONS = {".txt", ".md", ".json", ".csv", ".py", ".xml", ".yaml", ".yml", ".log"}
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg"}


def _read_json(path: Path) -> dict[str, Any] | None:
    if not path.is_file():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        return None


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


def _embed_output_file(path: Path) -> dict[str, Any]:
    ext = path.suffix.lower()
    raw_bytes = path.read_bytes()
    b64 = base64.b64encode(raw_bytes).decode("ascii")
    mime = mimetypes.guess_type(str(path))[0] or "application/octet-stream"
    download_uri = f"data:{mime};base64,{b64}"

    if ext == ".docx":
        return {
            "name": path.name,
            "type": "docx_preview",
            "size_bytes": len(raw_bytes),
            "html": render_docx_to_html(path),
            "download_uri": download_uri,
        }
    if ext in IMAGE_EXTENSIONS:
        return {
            "name": path.name,
            "type": "image",
            "size_bytes": len(raw_bytes),
            "data_uri": download_uri,
            "download_uri": download_uri,
        }
    if ext in TEXT_EXTENSIONS:
        return {
            "name": path.name,
            "type": "text",
            "size_bytes": len(raw_bytes),
            "content": raw_bytes.decode("utf-8", errors="replace")[:20000],
            "download_uri": download_uri,
        }
    return {
        "name": path.name,
        "type": "binary",
        "size_bytes": len(raw_bytes),
        "download_uri": download_uri,
    }


def _collect_archived_cases(eval_root: Path) -> tuple[list[dict[str, Any]], dict[str, Any], dict[str, Any]]:
    data_dir = eval_root / "data"
    runs: list[dict[str, Any]] = []
    bench_runs: list[dict[str, Any]] = []
    feedback_reviews: list[dict[str, Any]] = []

    for case_dir in sorted(data_dir.glob("case*")):
        if not case_dir.is_dir():
            continue
        meta = _read_json(case_dir / "eval_metadata.json") or {}
        eval_id = meta.get("eval_id")
        eval_name = f"{case_dir.name} ({meta.get('eval_name', case_dir.name)})"
        prompt = meta.get("prompt") or "（未找到考题 Prompt）"

        for side_dir_name, norm_cfg in (("with-skill", "with_skill"), ("no-skill", "without_skill")):
            side_dir = case_dir / side_dir_name
            if not side_dir.is_dir():
                continue
            split_dir = side_dir / "split"
            out_dir = side_dir / "outputs"
            fb_file = side_dir / "feedback" / "feedback.json"

            timing = _read_json(split_dir / "timing.json")
            metrics = _read_json(split_dir / "metrics.json")
            grading = _read_json(split_dir / "grading.json")
            fb_data = _read_json(fb_file) or {}

            output_files = (
                [
                    _embed_output_file(f)
                    for f in sorted(out_dir.iterdir())
                    if f.is_file() and f.name not in METADATA_FILES and not f.name.startswith(".")
                ]
                if out_dir.is_dir()
                else []
            )

            run_id = f"{case_dir.name}/{side_dir_name}"
            runs.append(
                {
                    "id": run_id,
                    "eval_id": eval_id,
                    "eval_name": eval_name,
                    "configuration": norm_cfg,
                    "run_label": side_dir_name,
                    "prompt": prompt,
                    "outputs": output_files,
                    "grading": grading,
                    "timing": timing,
                    "metrics": metrics,
                }
            )
            if fb_data.get("feedback"):
                feedback_reviews.append({"run_id": run_id, "feedback": fb_data["feedback"]})

            g_sum = (grading or {}).get("summary", {})
            bench_runs.append(
                {
                    "eval_id": eval_id,
                    "eval_name": case_dir.name,
                    "configuration": norm_cfg,
                    "run_number": 1,
                    "result": {
                        "pass_rate": g_sum.get("pass_rate", 0.0),
                        "passed": g_sum.get("passed", 0),
                        "failed": g_sum.get("failed", 0),
                        "total": g_sum.get("total", 0),
                        "time_seconds": (timing or {}).get("total_duration_seconds", 0.0),
                        "tokens": (timing or {}).get("total_tokens", 0),
                        "tool_calls": (metrics or {}).get("total_tool_calls", 0),
                        "errors": (metrics or {}).get("errors_encountered", 0),
                        "spill_detected": bool((metrics or {}).get("tool_output_spill_detected", False)),
                    },
                }
            )

    by_cfg: dict[str, list[dict]] = {}
    for r in bench_runs:
        by_cfg.setdefault(r["configuration"], []).append(r)

    run_summary: dict[str, Any] = {}
    for cfg, items in by_cfg.items():
        run_summary[cfg] = {
            "pass_rate": _stats([x["result"]["pass_rate"] for x in items]),
            "time_seconds": _stats([x["result"]["time_seconds"] for x in items]),
            "tokens": _stats([x["result"]["tokens"] for x in items]),
            "tool_calls": _stats([x["result"]["tool_calls"] for x in items]),
            "errors": _stats([x["result"]["errors"] for x in items]),
            "spill_count": sum(1 for x in items if x["result"]["spill_detected"]),
        }
    if "with_skill" in run_summary and "without_skill" in run_summary:
        ws, wo = run_summary["with_skill"], run_summary["without_skill"]
        run_summary["delta"] = {
            "pass_rate": f"{ws['pass_rate']['mean'] - wo['pass_rate']['mean']:+.2f}",
            "time_seconds": f"{ws['time_seconds']['mean'] - wo['time_seconds']['mean']:+.1f}",
            "tokens": f"{int(round(ws['tokens']['mean'] - wo['tokens']['mean'])):+d}",
            "tool_calls": f"{ws['tool_calls']['mean'] - wo['tool_calls']['mean']:+.1f}",
        }

    benchmark = {"runs": bench_runs, "run_summary": run_summary}
    feedback = {"reviews": feedback_reviews, "status": "in_progress"}
    return runs, benchmark, feedback


def build_html_page(root: Path, skill_name: str, benchmark_path: Path | None = None) -> str:
    template_path = Path(__file__).parent / "template.html"
    tpl = template_path.read_text(encoding="utf-8")

    runs, benchmark, feedback = _collect_archived_cases(root)
    if benchmark_path and benchmark_path.is_file():
        benchmark = _read_json(benchmark_path) or benchmark

    payload = {
        "skill_name": skill_name,
        "workspace": str(root),
        "runs": runs,
        "benchmark": benchmark,
        "feedback": feedback,
    }
    embedded = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    return tpl.replace("/*__EMBEDDED_DATA__*/", f"window.EVAL_DATA = {embedded};")


def _save_case_feedbacks(eval_root: Path, payload: dict[str, Any]) -> None:
    for item in payload.get("reviews", []):
        run_id = str(item.get("run_id", ""))
        if "/" not in run_id:
            continue
        case_name, side_name = run_id.split("/", 1)
        fb_file = eval_root / "data" / case_name / side_name / "feedback" / "feedback.json"
        fb_file.parent.mkdir(parents=True, exist_ok=True)
        fb_file.write_text(
            json.dumps(
                {
                    "run_id": run_id,
                    "feedback": item.get("feedback", ""),
                    "timestamp": item.get("timestamp", ""),
                    "status": payload.get("status", "complete"),
                },
                ensure_ascii=False,
                indent=2,
            )
            + "\n",
            encoding="utf-8",
        )


def serve(eval_root: Path, port: int, skill_name: str, benchmark_path: Path | None) -> None:
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: object) -> None:  # noqa: A002
            pass

        def do_GET(self) -> None:
            if self.path in ("/", "/index.html"):
                body = build_html_page(eval_root, skill_name, benchmark_path).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
                return
            self.send_response(404)
            self.end_headers()

        def do_POST(self) -> None:
            if self.path == "/api/feedback":
                length = int(self.headers.get("Content-Length", "0"))
                raw = self.rfile.read(length).decode("utf-8")
                try:
                    data = json.loads(raw)
                    _save_case_feedbacks(eval_root, data)
                    # Also keep static index.html refreshed with latest feedback
                    (eval_root / "index.html").write_text(
                        build_html_page(eval_root, skill_name, benchmark_path),
                        encoding="utf-8",
                    )
                    resp = json.dumps({"ok": True}, ensure_ascii=False).encode("utf-8")
                    self.send_response(200)
                    self.send_header("Content-Type", "application/json; charset=utf-8")
                    self.end_headers()
                    self.wfile.write(resp)
                except Exception as exc:
                    resp = json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False).encode("utf-8")
                    self.send_response(400)
                    self.send_header("Content-Type", "application/json; charset=utf-8")
                    self.end_headers()
                    self.wfile.write(resp)
                return
            self.send_response(404)
            self.end_headers()

    server = HTTPServer(("127.0.0.1", port), Handler)
    print(f"\n  中文全量评测评审台已启动\n  访问地址: http://localhost:{port}\n  归档目录: {eval_root}\n", flush=True)
    server.serve_forever()


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate or serve unified Chinese Eval Viewer for eval/data/caseXX/.")
    parser.add_argument("eval_root", help="Path to eval/ root directory containing data/caseXX/")
    parser.add_argument("--port", "-p", type=int, default=3117, help="HTTP port (default: 3117)")
    parser.add_argument("--skill-name", "-n", default="docx", help="Skill name header")
    parser.add_argument("--benchmark", help="Optional override benchmark.json path")
    parser.add_argument("--static", help="Write standalone HTML to this path and exit")
    args = parser.parse_args()

    root = Path(args.eval_root).expanduser().resolve()
    bp = Path(args.benchmark).expanduser().resolve() if args.benchmark else None
    if args.static:
        out = Path(args.static).expanduser().resolve()
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(build_html_page(root, args.skill_name, bp), encoding="utf-8")
        print(f"Wrote static Eval Viewer: {out}")
        return 0

    serve(root, args.port, args.skill_name, bp)
    return 0


if __name__ == "__main__":
    sys.exit(main())
