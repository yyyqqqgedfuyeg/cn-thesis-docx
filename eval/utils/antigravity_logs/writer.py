"""Write timing.json and metrics.json artifacts."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any


def write_eval_artifacts(
    out_dir: Path,
    timing: dict[str, Any],
    metrics: dict[str, Any],
) -> tuple[Path, Path]:
    """Write timing.json and metrics.json into out_dir and return their paths."""
    out_dir.mkdir(parents=True, exist_ok=True)
    timing_path = out_dir / "timing.json"
    metrics_path = out_dir / "metrics.json"

    timing_path.write_text(
        json.dumps(timing, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    metrics_path.write_text(
        json.dumps(metrics, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return timing_path, metrics_path
