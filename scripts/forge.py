#!/usr/bin/env python3
"""Deck Forge — evidence-bound academic PPT generation and scoped editing.

Run with no arguments or `--help` for the full command list. All subcommands are
deterministic and operate only on paths you pass; nothing runs on import.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

# Make sibling modules importable regardless of the caller's working directory.
sys.path.insert(0, str(Path(__file__).resolve().parent))

from fg_common import ForgeError  # noqa: E402
from fg_inspect import add_inspect_parser  # noqa: E402
from fg_case import add_case_parsers  # noqa: E402
from fg_build import add_build_parser  # noqa: E402


def build_parser():
    parser = argparse.ArgumentParser(
        prog="forge.py",
        description="Deck Forge: template-aware academic PPTX generation, guarded editing, rendering and audit.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Typical generation flow:\n"
            "  forge.py init --case /input/case.json --work /app/work --output-dir /app/output\n"
            "  forge.py inspect /input/template.pptx --out /app/work/template_inventory.json --md-out /app/work/template_inventory.md\n"
            "  forge.py build --plan /app/work/plan.json --template /input/template.pptx --out /app/output/presentation.pptx --report /app/output/build_report.json --evidence-out /app/output/evidence_map.json --history /app/output/version_index.json\n"
            "  forge.py render --pptx /app/output/presentation.pptx --pdf /app/output/presentation.pdf --preview-dir /app/output/previews --report /app/output/export_record.json\n"
            "  forge.py audit --pptx /app/output/presentation.pptx --template /input/template.pptx --plan /app/work/plan.json --pdf /app/output/presentation.pdf --preview-dir /app/output/previews --out /app/output/audit_report.json\n"
            "  forge.py finalize --case /input/case.json --fields /app/work/result_fields.json --output-dir /app/output --history /app/output/version_index.json --label <final-label>\n"
        ),
    )
    sub = parser.add_subparsers(dest="command", metavar="<command>")
    add_inspect_parser(sub)
    add_case_parsers(sub)
    add_build_parser(sub)
    try:
        from fg_doctor import add_doctor_parser
        add_doctor_parser(sub)
    except ImportError:
        pass
    try:
        from fg_edit import add_edit_parser
        add_edit_parser(sub)
    except ImportError:
        pass
    try:
        from fg_render import add_render_parser
        add_render_parser(sub)
    except ImportError:
        pass
    try:
        from fg_audit import add_audit_parser
        add_audit_parser(sub)
    except ImportError:
        pass
    try:
        from fg_finalize import add_finalize_parser
        add_finalize_parser(sub)
    except ImportError:
        pass
    try:
        from fg_pixel import add_pixel_parser
        add_pixel_parser(sub)
    except ImportError:
        pass
    return parser


def main(argv=None):
    parser = build_parser()
    args = parser.parse_args(argv)
    if not getattr(args, "command", None):
        parser.print_help()
        return 0
    try:
        return int(args.func(args) or 0)
    except ForgeError as e:
        print(f"deck-forge: ERROR: {e}", file=sys.stderr)
        return 2
    except FileNotFoundError as e:
        print(f"deck-forge: ERROR: file not found: {e}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("deck-forge: interrupted", file=sys.stderr)
        return 130


if __name__ == "__main__":
    sys.exit(main())
