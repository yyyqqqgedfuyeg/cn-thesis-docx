"""Lightweight JSONL metrics recorder for CLI invocations."""

from __future__ import annotations

import json
import os
import time
from datetime import datetime, timezone
from pathlib import Path


class MetricsRecorder:
    """Append one JSONL record per CLI invocation when metrics logging is enabled."""

    def __init__(self, action: str, metrics_log: str | None = None) -> None:
        self.action = action
        resolved = metrics_log or os.environ.get("DOCX_METRICS_LOG")
        self.log_path = Path(resolved).expanduser().resolve() if resolved else None
        self._start = time.perf_counter()

    def record(self, stdout_chars: int, truncated: bool, exit_code: int) -> None:
        if not self.log_path:
            return
        duration_ms = int(round((time.perf_counter() - self._start) * 1000))
        entry = {
            "timestamp": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "command": self.action,
            "duration_ms": duration_ms,
            "stdout_chars": stdout_chars,
            "truncated": truncated,
            "exit_code": exit_code,
        }
        try:
            self.log_path.parent.mkdir(parents=True, exist_ok=True)
            with self.log_path.open("a", encoding="utf-8") as fh:
                fh.write(json.dumps(entry, ensure_ascii=False) + "\n")
        except OSError:
            pass
