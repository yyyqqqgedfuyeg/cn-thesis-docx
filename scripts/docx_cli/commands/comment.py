"""Subcommand: comment {read, add, reply} (anchored DOCX comments)."""

from __future__ import annotations

import argparse
from pathlib import Path

from ..core.comment_ops import add_anchored_comment, read_comments
from ..envelope import build_success
from ..errors import DocxCliError, ERR_INVALID_ARGS


def handle_comment_read(args: argparse.Namespace) -> dict:
    src = Path(args.input).expanduser().resolve()
    items = read_comments(src)
    return build_success(
        action="comment read",
        summary=f"Read {len(items)} comment(s) with anchor positions from {src.name}.",
        affected_ids=[f"c_{item['id']}" for item in items],
        data={"comments": items},
    )


def handle_comment_add(args: argparse.Namespace) -> dict:
    if not args.target_contains and args.target_index is None:
        raise DocxCliError(
            ERR_INVALID_ARGS,
            "comment add requires either --target-contains or --target-index.",
        )
    src = Path(args.input).expanduser().resolve()
    out = Path(args.output).expanduser().resolve()
    res = add_anchored_comment(
        src,
        out,
        text=args.text,
        author=args.author,
        initials=args.initials,
        target_contains=args.target_contains,
        target_index=args.target_index,
        parent_id=None,
    )
    return build_success(
        action="comment add",
        summary=f"Added comment #{res['comment_id']} (author={res['author']}, paragraph={res['paragraph_index']}).",
        affected_ids=[f"c_{res['comment_id']}"],
        output_path=str(out),
        data=res,
    )


def handle_comment_reply(args: argparse.Namespace) -> dict:
    src = Path(args.input).expanduser().resolve()
    out = Path(args.output).expanduser().resolve()
    res = add_anchored_comment(
        src,
        out,
        text=args.text,
        author=args.author,
        initials=args.initials,
        parent_id=args.parent,
    )
    return build_success(
        action="comment reply",
        summary=f"Added reply #{res['comment_id']} to parent #{res['parent_id']} (author={res['author']}).",
        affected_ids=[f"c_{res['comment_id']}"],
        output_path=str(out),
        data=res,
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p = subparsers.add_parser(
        "comment",
        help="Read existing anchored comments, add a new comment, or reply to a comment",
    )
    comment_sub = p.add_subparsers(dest="comment_action", required=True)

    p_read = comment_sub.add_parser("read", help="Read all comments with anchor positions and quoted text")
    p_read.add_argument("input", help="Source .docx path")
    p_read.set_defaults(handler=handle_comment_read, action_name="comment read")

    p_add = comment_sub.add_parser("add", help="Add a new anchored comment to a paragraph")
    p_add.add_argument("input", help="Source .docx path")
    p_add.add_argument("-o", "--output", required=True, help="Output .docx path")
    p_add.add_argument("--text", required=True, help="Comment body text")
    p_add.add_argument("--author", default="Reviewer", help="Comment author name (default: Reviewer)")
    p_add.add_argument("--initials", default="R", help="Comment author initials (default: R)")
    target_group = p_add.add_mutually_exclusive_group(required=True)
    target_group.add_argument("--target-contains", help="Anchor comment onto paragraph containing this substring")
    target_group.add_argument("--target-index", type=int, help="Anchor comment onto paragraph at this index")
    p_add.set_defaults(handler=handle_comment_add, action_name="comment add")

    p_reply = comment_sub.add_parser("reply", help="Reply to an existing comment on its original anchor")
    p_reply.add_argument("input", help="Source .docx path")
    p_reply.add_argument("-o", "--output", required=True, help="Output .docx path")
    p_reply.add_argument("--parent", type=int, required=True, help="Parent comment ID")
    p_reply.add_argument("--text", required=True, help="Reply body text")
    p_reply.add_argument("--author", default="Author", help="Reply author name (default: Author)")
    p_reply.add_argument("--initials", default="A", help="Reply author initials (default: A)")
    p_reply.set_defaults(handler=handle_comment_reply, action_name="comment reply")
