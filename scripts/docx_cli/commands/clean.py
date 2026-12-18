"""Subcommand: clean (strip template instructions/placeholders and lock cross-software styles)."""

from __future__ import annotations

import argparse
import os
import platform
import tempfile
import uuid
from pathlib import Path

import docx

from ..core.style_lock import (
    StyleLockProfile,
    discover_template_styles,
    lock_document_styles,
)
from ..core.template_cleaner import (
    clean_template_document,
    parse_cell_specs,
    parse_index_ranges,
)
from ..core.word_bridge import convert_doc_to_docx
from ..envelope import build_success
from ..errors import DocxCliError, ERR_FILE_NOT_FOUND, ERR_UNSUPPORTED_FORMAT


def handle_clean(args: argparse.Namespace) -> dict:
    src = Path(args.input).expanduser().resolve()
    if not src.is_file():
        raise DocxCliError(ERR_FILE_NOT_FOUND, f"Input file not found: {src}")

    out = Path(args.output).expanduser().resolve()
    out.parent.mkdir(parents=True, exist_ok=True)

    working_src = src
    warnings: list[str] = []
    temp_docx: Path | None = None
    try:
        if src.suffix.lower() == ".doc":
            tmp_root = Path("/tmp") if platform.system().lower() == "darwin" else Path(tempfile.gettempdir())
            temp_docx = tmp_root / f"docx_clean_{os.getpid()}_{uuid.uuid4().hex[:8]}.docx"
            working_src = convert_doc_to_docx(src, temp_docx)
            warnings.append("Auto-converted legacy .doc via local Microsoft Word before cleaning.")
        elif src.suffix.lower() != ".docx":
            raise DocxCliError(ERR_UNSUPPORTED_FORMAT, f"Unsupported input format: {src.suffix}")

        document = docx.Document(str(working_src))
        profile = StyleLockProfile(
            cn_font=args.cn_font,
            en_font=args.en_font,
            heading_cn_font=args.heading_cn_font,
            body_size_pt=args.body_size_pt,
            line_spacing_multiple=args.line_spacing,
            first_line_indent_chars=args.first_line_chars,
        )
        discovered_styles = (
            []
            if (args.no_lock_styles or args.no_extract_styles)
            else discover_template_styles(document, profile)
        )

        clean_report = clean_template_document(
            document,
            mode=args.mode,
            keep_before_paragraph=args.keep_before_paragraph,
            keep_headings=args.keep_headings,
            drop_paragraphs=parse_index_ranges(args.drop_paragraphs),
            clear_cells=parse_cell_specs(args.clear_cells),
            clear_placeholder_cells=not args.keep_placeholder_cells,
        )

        lock_report = None
        if not args.no_lock_styles:
            is_skeleton = clean_report.get("archetype") == "thesis-skeleton"
            use_extra = discovered_styles if (args.extract_styles or is_skeleton) else []
            lock_report = lock_document_styles(
                document,
                profile,
                extra_styles=use_extra,
                rebind_legacy=is_skeleton,
            )

        document.save(str(out))
    finally:
        if temp_docx is not None:
            for candidate in (temp_docx, temp_docx.with_name(f"~${temp_docx.name[2:]}")):
                if candidate.exists():
                    try:
                        candidate.unlink()
                    except OSError:
                        pass

    affected = list(clean_report["cleared_cells"])
    if lock_report:
        affected.extend(lock_report["locked_styles"])

    summary = (
        f"Cleaned template [{clean_report.get('archetype', args.mode)}] "
        f"({clean_report['removed_paragraphs']} paragraphs removed, "
        f"{len(clean_report.get('removed_tables', []))} dummy tables removed, "
        f"{clean_report.get('stripped_hint_paragraphs', 0)} hint paragraphs cleaned, "
        f"{len(clean_report['cleared_cells'])} placeholder cells cleared"
        + (
            f", {len(lock_report['locked_styles'])} styles locked "
            f"({len(lock_report.get('extracted_styles', []))} extracted) & "
            f"{lock_report['theme_attrs_removed']} theme font refs stripped"
            if lock_report
            else ""
        )
        + ")."
    )
    return build_success(
        action="clean",
        summary=summary,
        affected_ids=affected,
        warnings=warnings,
        output_path=str(out),
        data={"clean": clean_report, "style_lock": lock_report},
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p = subparsers.add_parser(
        "clean",
        help="Clean a .doc/.docx university template and lock cross-software styles",
    )
    p.add_argument("input", help="Source .doc or .docx template")
    p.add_argument("-o", "--output", required=True, help="Output clean .docx path")
    p.add_argument(
        "--mode",
        choices=("auto", "skeleton", "clear-body"),
        default="auto",
        help="Cleaning mode: auto detects form-table vs thesis-skeleton vs body templates (default: auto)",
    )
    extract_group = p.add_mutually_exclusive_group()
    extract_group.add_argument(
        "--extract-styles",
        action="store_true",
        help="Force extracting discovered zone font styles into the Quick Style Gallery",
    )
    extract_group.add_argument(
        "--no-extract-styles",
        action="store_true",
        help="Disable automatic template style extraction in thesis-skeleton mode",
    )
    p.add_argument("--keep-before-paragraph", type=int, help="Explicit cover end paragraph index")
    p.add_argument("--keep-headings", action="store_true", help="Keep heading paragraphs in clear-body mode")
    p.add_argument("--drop-paragraphs", help="Explicit paragraph index ranges to drop, e.g. '14-26,30-49'")
    p.add_argument("--clear-cells", help="Explicit table cells to clear, e.g. '1:1:0,2:1:0'")
    p.add_argument(
        "--keep-placeholder-cells",
        action="store_true",
        help="Disable automatic clearing of placeholder text (e.g., ××××) in table cells",
    )
    p.add_argument("--no-lock-styles", action="store_true", help="Skip explicit cross-software style locking")
    p.add_argument("--cn-font", default="宋体", help="Body Chinese font (default: 宋体)")
    p.add_argument("--en-font", default="Times New Roman", help="Body English font (default: Times New Roman)")
    p.add_argument("--heading-cn-font", default="黑体", help="Heading Chinese font (default: 黑体)")
    p.add_argument("--body-size-pt", type=float, default=12.0, help="Body font size in pt (default: 12.0)")
    p.add_argument("--line-spacing", type=float, default=1.5, help="Line spacing multiple (default: 1.5)")
    p.add_argument(
        "--first-line-chars",
        type=int,
        default=200,
        help="First-line indent in 1/100 chars (default: 200 = 2 chars)",
    )
    p.set_defaults(handler=handle_clean, action_name="clean")
