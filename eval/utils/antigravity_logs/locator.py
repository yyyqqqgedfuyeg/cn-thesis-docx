"""Locate Antigravity main & subagent conversation logs."""

from __future__ import annotations

import os
import sqlite3
from dataclasses import asdict, dataclass
from pathlib import Path

DEFAULT_APP_DATA_DIR = Path.home() / ".gemini" / "antigravity"


@dataclass(frozen=True)
class ConversationInfo:
    conversation_id: str
    parent_conversation_id: str
    agent_name: str
    nesting_depth: int
    title: str
    status: str
    step_count: int
    last_modified_time: str
    log_dir: str
    transcript_path: str | None
    transcript_full_path: str | None

    def to_dict(self) -> dict:
        return asdict(self)


def resolve_app_data_dir(app_data_dir: str | Path | None = None) -> Path:
    if app_data_dir:
        return Path(app_data_dir).expanduser().resolve()
    env_dir = os.environ.get("ANTIGRAVITY_DATA_DIR")
    if env_dir:
        return Path(env_dir).expanduser().resolve()
    return DEFAULT_APP_DATA_DIR


def _resolve_log_paths(base_dir: Path, conversation_id: str) -> tuple[str, str | None, str | None]:
    log_dir = base_dir / "brain" / conversation_id / ".system_generated" / "logs"
    compact = log_dir / "transcript.jsonl"
    full = log_dir / "transcript_full.jsonl"
    return (
        str(log_dir),
        str(compact) if compact.is_file() else None,
        str(full) if full.is_file() else None,
    )


def _open_readonly_db(db_path: Path) -> sqlite3.Connection:
    # Use URI read-only mode so we never acquire write locks on Antigravity's live DB.
    return sqlite3.connect(f"file:{db_path}?mode=ro", uri=True, timeout=5.0)


def _row_to_info(base_dir: Path, row: tuple) -> ConversationInfo:
    conv_id, parent_id, agent_name, depth, title, status, step_count, modified = row
    log_dir, compact, full = _resolve_log_paths(base_dir, conv_id)
    return ConversationInfo(
        conversation_id=conv_id,
        parent_conversation_id=parent_id or "",
        agent_name=agent_name or "",
        nesting_depth=int(depth or 0),
        title=title or "",
        status=status or "",
        step_count=int(step_count or 0),
        last_modified_time=str(modified or ""),
        log_dir=log_dir,
        transcript_path=compact,
        transcript_full_path=full,
    )


def get_conversation_info(
    conversation_id: str,
    app_data_dir: str | Path | None = None,
) -> ConversationInfo:
    """Return metadata and log file paths for a specific conversation_id."""
    base_dir = resolve_app_data_dir(app_data_dir)
    db_path = base_dir / "conversation_summaries.db"
    if db_path.is_file():
        with _open_readonly_db(db_path) as conn:
            row = conn.execute(
                """
                SELECT conversation_id, parent_conversation_id, agent_name,
                       nesting_depth, title, status, step_count, last_modified_time
                FROM conversation_summaries
                WHERE conversation_id = ?
                """,
                (conversation_id,),
            ).fetchone()
            if row:
                return _row_to_info(base_dir, row)

    # Fallback when DB has not flushed yet: resolve directly from brain/<id>/.system_generated/logs/
    log_dir, compact, full = _resolve_log_paths(base_dir, conversation_id)
    return ConversationInfo(
        conversation_id=conversation_id,
        parent_conversation_id="",
        agent_name="",
        nesting_depth=0,
        title="",
        status="",
        step_count=0,
        last_modified_time="",
        log_dir=log_dir,
        transcript_path=compact,
        transcript_full_path=full,
    )


def find_conversations(
    app_data_dir: str | Path | None = None,
    parent_id: str | None = None,
    subagents_only: bool = False,
    agent_name: str | None = None,
    limit: int = 20,
) -> list[ConversationInfo]:
    """Query conversation_summaries.db for matching conversations/subagents."""
    base_dir = resolve_app_data_dir(app_data_dir)
    db_path = base_dir / "conversation_summaries.db"
    if not db_path.is_file():
        return []

    clauses: list[str] = []
    params: list[object] = []

    if parent_id:
        clauses.append("parent_conversation_id = ?")
        params.append(parent_id)
    elif subagents_only:
        clauses.append("parent_conversation_id != ''")

    if agent_name:
        clauses.append("agent_name LIKE ?")
        params.append(f"%{agent_name}%")

    where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
    sql = f"""
        SELECT conversation_id, parent_conversation_id, agent_name,
               nesting_depth, title, status, step_count, last_modified_time
        FROM conversation_summaries
        {where_sql}
        ORDER BY last_modified_time DESC
        LIMIT ?
    """
    params.append(max(1, limit))

    with _open_readonly_db(db_path) as conn:
        rows = conn.execute(sql, params).fetchall()
    return [_row_to_info(base_dir, row) for row in rows]
