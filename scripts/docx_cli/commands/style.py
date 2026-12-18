"""Subcommand: style {get, set} (inspect, customize, and sync the Word Quick Style Gallery)."""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Any

import docx

from ..cli_io import add_spec_io_args, load_json_spec, parse_bool_arg, resolve_io_paths
from ..core.style_ops import apply_style_definitions, get_document_styles
from ..envelope import build_success
from ..errors import DocxCliError, ERR_FILE_NOT_FOUND, ERR_INVALID_ARGS


def handle_style_get(args: argparse.Namespace) -> dict:
    src = Path(args.input).expanduser().resolve()
    if not src.is_file():
        raise DocxCliError(ERR_FILE_NOT_FOUND, f"Input file not found: {src}")

    document = docx.Document(str(src))
    report = get_document_styles(
        document,
        scope=args.scope,
        name=args.name,
        style_id=args.style_id,
        style_type=args.type,
        offset=args.offset,
        limit=args.limit,
    )
    affected = [f"{s['style_id']}({s['name']})" for s in report["styles"]]
    summary = (
        f"Inspected {report['returned_count']} style(s) (scope={args.scope}, "
        f"defined_gallery={report['defined_gallery_count']}, "
        f"latent_gallery={report['latent_gallery_count']}, "
        f"theme_refs={report['theme_refs_in_styles']})."
    )
    return build_success(
        action="style get",
        summary=summary,
        affected_ids=affected,
        output_path=str(src),
        data=report,
    )


def handle_style_set(args: argparse.Namespace) -> dict:
    spec: dict[str, Any] | None = None
    if args.spec:
        loaded = load_json_spec(args.spec, allow_inline=True)
        if not isinstance(loaded, dict):
            raise DocxCliError(ERR_INVALID_ARGS, "--spec JSON root must be an object.")
        spec = loaded

    src, out = resolve_io_paths(args, spec, require_output=True)
    assert out is not None

    styles_list: list[dict[str, Any]] = []
    sync_gallery = bool(args.sync_gallery)
    prune_unused = bool(args.prune_unused)
    keep_gallery: list[str] = [s.strip() for s in (args.keep_gallery or "").split(",") if s.strip()]
    delete_styles: list[str] = [s.strip() for s in (args.delete_styles or "").split(",") if s.strip()]
    hide_styles: list[str] = [s.strip() for s in (args.hide_styles or "").split(",") if s.strip()]

    if spec is not None:
        if isinstance(spec.get("styles"), list):
            styles_list.extend(spec["styles"])
        if "sync_gallery" in spec:
            sync_gallery = bool(spec["sync_gallery"])
        if "prune_unused_custom" in spec:
            prune_unused = bool(spec["prune_unused_custom"])
        if "prune_unused" in spec:
            prune_unused = bool(spec["prune_unused"])
        if isinstance(spec.get("keep_gallery_styles"), list):
            keep_gallery.extend(str(x) for x in spec["keep_gallery_styles"])
        if isinstance(spec.get("delete_styles"), list):
            delete_styles.extend(str(x) for x in spec["delete_styles"])
        if isinstance(spec.get("hide_styles"), list):
            hide_styles.extend(str(x) for x in spec["hide_styles"])

    if args.name or args.style_id:
        single: dict[str, Any] = {}
        if args.name:
            single["name"] = args.name
        if args.style_id:
            single["style_id"] = args.style_id
        if args.based_on:
            single["based_on"] = args.based_on
        if args.next_style:
            single["next_style"] = args.next_style
        if args.cn_font:
            single["cn_font"] = args.cn_font
        if args.en_font:
            single["en_font"] = args.en_font
        if args.size_pt is not None:
            single["size_pt"] = args.size_pt
        if args.bold is not None:
            single["bold"] = parse_bool_arg(args.bold)
        if args.italic is not None:
            single["italic"] = parse_bool_arg(args.italic)
        if args.color:
            single["color"] = args.color
        if args.alignment:
            single["alignment"] = args.alignment
        if args.line_spacing is not None:
            single["line_spacing"] = args.line_spacing
        if args.line_spacing_pt is not None:
            single["line_spacing_pt"] = args.line_spacing_pt
        if args.line_rule:
            single["line_rule"] = args.line_rule
        if args.space_before_pt is not None:
            single["space_before_pt"] = args.space_before_pt
        if args.space_after_pt is not None:
            single["space_after_pt"] = args.space_after_pt
        if args.first_line_chars is not None:
            single["first_line_chars"] = args.first_line_chars
        if args.hanging_pt is not None:
            single["hanging_pt"] = args.hanging_pt
        if args.left_indent_pt is not None:
            single["left_indent_pt"] = args.left_indent_pt
        if args.page_break_before is not None:
            single["page_break_before"] = parse_bool_arg(args.page_break_before)
        if args.keep_next is not None:
            single["keep_next"] = parse_bool_arg(args.keep_next)
        if args.keep_lines is not None:
            single["keep_lines"] = parse_bool_arg(args.keep_lines)
        if args.outline_level is not None:
            single["outline_level"] = None if args.outline_level.lower() == "none" else int(args.outline_level)
        if args.in_gallery is not None:
            single["in_gallery"] = parse_bool_arg(args.in_gallery)
        if args.ui_priority is not None:
            single["ui_priority"] = args.ui_priority
        if args.auto_number is not None:
            if args.auto_number.lower() == "none":
                single["numbering"] = None
            else:
                single["numbering"] = {
                    "text": args.auto_number,
                    "format": args.num_fmt,
                    "level": args.num_level,
                    "start": args.num_start,
                    "suffix": args.num_suffix,
                    "group": args.num_group,
                }
        styles_list.append(single)

    if not styles_list and not sync_gallery and not delete_styles and not hide_styles:
        raise DocxCliError(
            ERR_INVALID_ARGS,
            "Provide --spec, --name/--style-id, --sync-gallery, --hide-styles, or --delete-styles.",
        )

    document = docx.Document(str(src))
    report = apply_style_definitions(
        document,
        styles=styles_list,
        sync_gallery=sync_gallery,
        keep_gallery_styles=keep_gallery or None,
        prune_unused_custom=prune_unused,
        delete_styles=delete_styles or None,
        hide_styles=hide_styles or None,
    )
    document.save(str(out))

    gs = report.get("gallery_sync") or {}
    summary = (
        f"Updated {len(report['updated_styles'])} style(s)"
        + (f", created {len(report['numbering_groups'])} auto-numbering group(s)" if report["numbering_groups"] else "")
        + (
            f", synced Quick Style Gallery ({gs.get('gallery_count', 0)} pinned, "
            f"{gs.get('latent_suppressed', 0)} built-in latent styles hidden, "
            f"{len(gs.get('pruned_styles', []))} unused custom styles pruned)"
            if gs
            else ""
        )
        + "."
    )
    return build_success(
        action="style set",
        summary=summary,
        affected_ids=report["updated_styles"],
        output_path=str(out),
        data=report,
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p_style = subparsers.add_parser(
        "style",
        help="Inspect, customize, and synchronize Word styles and Quick Style Gallery",
    )
    style_sub = p_style.add_subparsers(dest="style_action", required=True)

    p_get = style_sub.add_parser(
        "get",
        help="Inspect style definitions (font, spacing, breaks, numbering, gallery status)",
    )
    p_get.add_argument("input", help="Source .docx path")
    p_get.add_argument(
        "--scope",
        choices=("gallery", "used", "all"),
        default="gallery",
        help="Filter scope: gallery (qFormat), used (body or gallery), or all (default: gallery)",
    )
    p_get.add_argument("--name", help="Filter by exact style display name (case-insensitive)")
    p_get.add_argument("--style-id", help="Filter by exact styleId")
    p_get.add_argument(
        "--type",
        choices=("paragraph", "character", "table", "all"),
        default="paragraph",
        help="Style type filter (default: paragraph)",
    )
    p_get.add_argument("--offset", type=int, default=0, help="Pagination offset (default: 0)")
    p_get.add_argument("--limit", type=int, default=50, help="Pagination limit (default: 50)")
    p_get.set_defaults(handler=handle_style_get, action_name="style get")

    p_set = style_sub.add_parser(
        "set",
        help="Create/update styles and synchronize the Quick Style Gallery",
    )
    add_spec_io_args(p_set)
    p_set.add_argument("--spec", help="Batch JSON spec file path, inline JSON, or '-' for stdin")

    # Single-style options
    p_set.add_argument("--name", help="Style display name (e.g., 'heading 1', '正文', '章标题')")
    p_set.add_argument("--style-id", help="Explicit styleId (optional; auto-matched or generated)")
    p_set.add_argument("--based-on", help="Parent styleId")
    p_set.add_argument("--next-style", help="Next paragraph styleId")
    p_set.add_argument("--cn-font", help="Chinese/EastAsia font (e.g., 宋体, 黑体, 楷体)")
    p_set.add_argument("--en-font", help="Latin/ASCII font (e.g., Times New Roman)")
    p_set.add_argument("--size-pt", type=float, help="Font size in pt (e.g., 12, 14, 16)")
    p_set.add_argument("--bold", help="Bold: true/false")
    p_set.add_argument("--italic", help="Italic: true/false")
    p_set.add_argument("--color", help="Hex RGB color (e.g., 000000)")
    p_set.add_argument("--alignment", choices=("left", "center", "right", "both"), help="Paragraph alignment")
    p_set.add_argument("--line-spacing", type=float, help="Line spacing multiple (e.g., 1.5)")
    p_set.add_argument("--line-spacing-pt", type=float, help="Fixed/minimum line spacing in pt (e.g., 20)")
    p_set.add_argument("--line-rule", choices=("auto", "exact", "atLeast"), help="Line spacing rule")
    p_set.add_argument("--space-before-pt", type=float, help="Space before paragraph in pt")
    p_set.add_argument("--space-after-pt", type=float, help="Space after paragraph in pt")
    p_set.add_argument("--first-line-chars", type=int, help="First-line indent in 1/100 chars (200 = 2 chars)")
    p_set.add_argument("--hanging-pt", type=float, help="Hanging indent in pt (e.g., 21)")
    p_set.add_argument("--left-indent-pt", type=float, help="Left indent in pt")
    p_set.add_argument("--page-break-before", help="Start paragraph on a new page: true/false")
    p_set.add_argument("--keep-next", help="Keep with next paragraph: true/false")
    p_set.add_argument("--keep-lines", help="Keep lines together: true/false")
    p_set.add_argument("--outline-level", help="Outline level 0..8 or 'none'")

    # Auto-numbering options
    p_set.add_argument(
        "--auto-number",
        help="Auto-numbering pattern (e.g., '第%%1章', '%%1', '%%1.%%2', '[%%1]') or 'none' to remove",
    )
    p_set.add_argument("--num-fmt", default="decimal", help="Number format: decimal, chineseCountingThousand, upperRoman, etc.")
    p_set.add_argument("--num-level", type=int, default=0, help="Multilevel index 0..8 (default: 0)")
    p_set.add_argument("--num-start", type=int, default=1, help="Starting number (default: 1)")
    p_set.add_argument("--num-suffix", choices=("space", "tab", "nothing"), default="space", help="Suffix after number")
    p_set.add_argument("--num-group", help="Group name to share one multilevel numbering sequence across styles")

    # Quick Style Gallery sync options
    p_set.add_argument("--in-gallery", help="Pin style in Quick Style Gallery: true/false")
    p_set.add_argument("--ui-priority", type=int, help="Quick Style Gallery sort priority (1..99)")
    p_set.add_argument(
        "--sync-gallery",
        action="store_true",
        help="Hide non-whitelisted styles & Word built-in latentStyles from the Quick Style Gallery",
    )
    p_set.add_argument(
        "--keep-gallery",
        help="Comma-separated style names or IDs to keep visible when --sync-gallery is set",
    )
    p_set.add_argument(
        "--prune-unused",
        action="store_true",
        help="When --sync-gallery is set, delete unreferenced custom styles from word/styles.xml",
    )
    p_set.add_argument("--hide-styles", help="Comma-separated style names or IDs to hide from the gallery")
    p_set.add_argument("--delete-styles", help="Comma-separated style names or IDs to delete from styles.xml")
    p_set.set_defaults(handler=handle_style_set, action_name="style set")
