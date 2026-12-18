"""Subcommand: image (insert images proportionally scaled to page content width)."""

from __future__ import annotations

import argparse
from typing import Any

import docx

from ..cli_io import add_spec_io_args, load_json_spec, resolve_io_paths
from ..core.image_ops import insert_images_batch
from ..envelope import build_success
from ..errors import DocxCliError, ERR_BATCH_SPEC_INVALID


def _load_image_spec(args: argparse.Namespace) -> tuple[dict[str, Any] | None, list[dict[str, Any]]]:
    if args.spec:
        data = load_json_spec(args.spec)
        spec_dict = data if isinstance(data, dict) else None
        items = data.get("images") if isinstance(data, dict) else data
        if not isinstance(items, list) or not items:
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, "Image spec must provide a non-empty 'images' list.")
        return spec_dict, items

    if not args.image:
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, "Either --image or --spec is required.")
    item: dict[str, Any] = {
        "image": args.image,
        "align": args.align,
        "max_width_ratio": args.max_width_ratio,
    }
    if args.caption:
        item["caption"] = args.caption
    if args.after_contains:
        item["after"] = {"contains": args.after_contains}
    elif args.after_index is not None:
        item["after"] = {"index": args.after_index}
    return None, [item]


def handle_image(args: argparse.Namespace) -> dict:
    spec_dict, items = _load_image_spec(args)
    src, out = resolve_io_paths(args, spec_dict, require_output=True)
    assert out is not None

    document = docx.Document(str(src))
    results = insert_images_batch(document, items, default_width_ratio=args.max_width_ratio)
    document.save(str(out))

    return build_success(
        action="image",
        summary=f"Inserted {len(results)} image(s) proportionally scaled to page content width.",
        affected_ids=[r["image"] for r in results],
        output_path=str(out),
        data={"images": results},
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p = subparsers.add_parser(
        "image",
        help="Insert one or more images proportionally scaled to page content width",
    )
    add_spec_io_args(p)
    p.add_argument("--image", help="Single image file path")
    p.add_argument("--spec", help="JSON manifest path or '-' with {\"images\": [...]}")
    p.add_argument("--caption", help="Optional centered caption below single image")
    p.add_argument("--after-contains", help="Insert after paragraph containing this substring")
    p.add_argument("--after-index", type=int, help="Insert after paragraph at this index")
    p.add_argument("--align", choices=("left", "center", "right"), default="center", help="Image alignment (default: center)")
    p.add_argument(
        "--max-width-ratio",
        type=float,
        default=0.95,
        help="Max ratio of page content width (default: 0.95)",
    )
    p.set_defaults(handler=handle_image, action_name="image")
