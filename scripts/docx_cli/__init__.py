"""Modular CLI foundation for the academic thesis DOCX skill."""

from .envelope import (
    MAX_STDOUT_CHARS,
    build_error,
    build_success,
    emit_envelope,
    format_traceback_details,
    resolve_report_dir,
    write_workspace_report,
)
from .errors import DocxCliError
from .metrics import MetricsRecorder

__version__ = "1.0.0"

__all__ = [
    "DocxCliError",
    "MAX_STDOUT_CHARS",
    "MetricsRecorder",
    "__version__",
    "build_error",
    "build_success",
    "emit_envelope",
    "format_traceback_details",
    "resolve_report_dir",
    "write_workspace_report",
]
