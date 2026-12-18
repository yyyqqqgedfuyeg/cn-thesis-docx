"""Unified error codes and exception classes for docx_cli."""

from __future__ import annotations

from typing import Any


class DocxCliError(Exception):
    """Structured domain/CLI error that renders cleanly without stack traces."""

    def __init__(
        self,
        error_code: str,
        message: str,
        details: dict[str, Any] | None = None,
        exit_code: int = 1,
    ) -> None:
        super().__init__(message)
        self.error_code = error_code
        self.message = message
        self.details = details or {}
        self.exit_code = exit_code


ERR_INVALID_ARGS = "INVALID_ARGS"
ERR_FILE_NOT_FOUND = "FILE_NOT_FOUND"
ERR_UNSUPPORTED_FORMAT = "UNSUPPORTED_FORMAT"
ERR_BATCH_SPEC_INVALID = "BATCH_SPEC_INVALID"
ERR_WORD_BRIDGE_FAILED = "WORD_BRIDGE_FAILED"
ERR_XML_CORRUPT = "XML_CORRUPT"
ERR_NOT_IMPLEMENTED = "NOT_IMPLEMENTED"
ERR_INTERNAL = "INTERNAL_ERROR"
