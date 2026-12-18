"""Subcommand: formula (native editable Word OMML equations from LaTeX)."""

from __future__ import annotations

import argparse
from typing import Any

import docx

from ..cli_io import add_spec_io_args, load_json_spec, resolve_io_paths
from ..core.formula_ops import insert_formula
from ..envelope import build_success
from ..errors import DocxCliError, ERR_BATCH_SPEC_INVALID


def _load_formula_spec(args: argparse.Namespace) -> tuple[dict[str, Any] | None, list[dict[str, Any]]]:
    if args.spec:
        data = load_json_spec(args.spec)
        spec_dict = data if isinstance(data, dict) else None
        items = data.get("formulas") if isinstance(data, dict) else data
        if not isinstance(items, list) or not items:
            raise DocxCliError(ERR_BATCH_SPEC_INVALID, "Formula spec requires a non-empty 'formulas' list.")
        return spec_dict, items

    if not args.latex:
        raise DocxCliError(ERR_BATCH_SPEC_INVALID, "Either --latex or --spec is required.")
    item: dict[str, Any] = {"latex": args.latex, "display": not args.inline}
    if args.number:
        item["equation_number"] = args.number
    if args.after_contains:
        item["after"] = {"contains": args.after_contains}
    elif args.after_index is not None:
        item["after"] = {"index": args.after_index}
    return None, [item]


def handle_formula(args: argparse.Namespace) -> dict:
    spec_dict, items = _load_formula_spec(args)
    src, out = resolve_io_paths(args, spec_dict, require_output=True)
    assert out is not None

    document = docx.Document(str(src))
    inserted = []
    for item in items:
        inserted.append(
            insert_formula(
                document,
                latex=str(item["latex"]),
                display=bool(item.get("display", True)),
                after=item.get("after"),
                equation_number=item.get("equation_number") or item.get("number"),
            )
        )
    document.save(str(out))

    return build_success(
        action="formula",
        summary=f"Inserted {len(inserted)} native editable OMML formula(s).",
        affected_ids=[f"eq_{i}" for i in range(len(inserted))],
        output_path=str(out),
        data={"formulas": inserted},
    )


def register(subparsers: argparse._SubParsersAction) -> None:
    p = subparsers.add_parser(
        "formula",
        help="Insert native editable Word OMML equations from LaTeX",
    )
    add_spec_io_args(p)
    p.add_argument("--latex", help="Single LaTeX formula expression")
    p.add_argument("--spec", help="JSON manifest path or '-' with {\"formulas\": [...]}")
    p.add_argument("--inline", action="store_true", help="Insert inline <m:oMath> instead of display <m:oMathPara>")
    p.add_argument("--number", help="Optional equation number label, e.g. '(2-1)'")
    p.add_argument("--after-contains", help="Insert after paragraph containing this substring")
    p.add_argument("--after-index", type=int, help="Insert after paragraph at this index")
    p.set_defaults(handler=handle_formula, action_name="formula")
