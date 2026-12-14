#!/usr/bin/env python3
"""
Unified CLI Gatekeeper for Word-Native Academic Figures (`figure_cli.py`).
Designed so text-only coding agents (e.g. DeepSeek) and multimodal agents alike execute
an unskippable compiler loop:
  1. `python3 scripts/figure_cli.py run my_script.py` (auto-injects scripts/ into PYTHONPATH)
  2. `python3 scripts/figure_cli.py audit out.docx --expected-pages 1`
     -> Runs 6-point OOXML anti-deformation audit
     -> Exports PDF + 300-dpi PNGs via LibreOffice (mounting macOS fonts)
     -> Runs 2D Scene-Graph Geometry + PyMuPDF True-Glyph Typography audit
     -> Emits 10mm coordinate-grid + red collision overlay PNG on failure or `--debug-grid`
     -> Returns exit code 1 with millimeter-exact repair instructions if any defect exists.
"""
from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from word_canvas import _run_self_test, audit_ooxml, export_pdf_and_pngs  # noqa: E402
from visual_audit import (  # noqa: E402
    FigureAuditError,
    audit_figure_all,
    format_audit_report,
    render_debug_ruler_pngs,
)

PURE_WHITE_BANNED_HEX = ["F4F3F0", "EFECE6", "FFF4F2", "EDEDED", "FAF8F5"]


def cmd_audit(args: argparse.Namespace) -> int:
    docx_p = Path(args.docx).resolve()
    if not docx_p.is_file():
        print(f"[ERROR] DOCX file not found: {docx_p}", file=sys.stderr)
        return 2

    out_dir = Path(args.out_dir).resolve() if args.out_dir else docx_p.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    try:
        banned_map = None
        if args.pure_white:
            # Apply banned off-white fills to pages 1..max_pages
            banned_map = {p: PURE_WHITE_BANNED_HEX for p in range(1, (args.expected_pages or 10) + 1)}
        ooxml_rep = audit_ooxml(docx_p, banned_hex_by_page=banned_map)
    except AssertionError as exc:
        print("=" * 72)
        print("[WORD-NATIVE FIGURE COMPILER] OOXML ANTI-DEFORMATION AUDIT FAILED")
        print(f"  DOCX : {docx_p}")
        print(f"  FATAL: {exc}")
        print("=" * 72)
        return 1

    name_map = {1: args.png_name} if args.png_name else None
    pdf_p, pngs = export_pdf_and_pngs(docx_p, out_dir=out_dir, dpi=args.dpi, name_map=name_map)
    audit_res = audit_figure_all(docx_p, pdf_p, expected_pages=args.expected_pages)

    debug_pngs = []
    if args.debug_grid or audit_res["errors"]:
        debug_pngs = render_debug_ruler_pngs(pdf_p, out_dir, audit_res["issues"], dpi=180)

    report_str = format_audit_report(docx_p, pdf_p, pngs, ooxml_rep, audit_res, debug_pngs)
    print(report_str)

    if audit_res["errors"]:
        return 1
    if args.fail_on_warn and audit_res["warnings"]:
        return 1
    return 0


def cmd_run(args: argparse.Namespace) -> int:
    script_p = Path(args.script).resolve()
    if not script_p.is_file():
        print(f"[ERROR] Script not found: {script_p}", file=sys.stderr)
        return 2
    env = dict(os.environ)
    existing_pp = env.get("PYTHONPATH", "")
    env["PYTHONPATH"] = f"{SCRIPT_DIR}{os.pathsep}{existing_pp}" if existing_pp else str(SCRIPT_DIR)
    proc = subprocess.run([sys.executable, str(script_p), *args.script_args], env=env)
    return proc.returncode


def cmd_selftest(args: argparse.Namespace) -> int:
    target = Path(args.out_dir).resolve()
    try:
        _run_self_test(target)
    except FigureAuditError:
        return 1
    return 0


def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        prog="figure_cli.py",
        description="Word-Native Academic Figure Compiler & Deterministic Visual/OOXML Gatekeeper",
    )
    sub = ap.add_subparsers(dest="command", required=True)

    p_audit = sub.add_parser("audit", help="Run 6-point OOXML + LibreOffice 300dpi + PyMuPDF glyph/geometry audit")
    p_audit.add_argument("docx", help="Path to target .docx file")
    p_audit.add_argument("--out-dir", help="Directory for exported PDF and PNGs (defaults to docx parent)")
    p_audit.add_argument("--expected-pages", type=int, default=None, help="Expected PDF page count (e.g. 1)")
    p_audit.add_argument("--dpi", type=int, default=300, help="Export PNG resolution (default: 300)")
    p_audit.add_argument("--png-name", help="Custom filename for page-1 PNG (e.g. stages.png)")
    p_audit.add_argument("--pure-white", action="store_true", help="Enforce strict #FFFFFF pure-white background audit")
    p_audit.add_argument("--debug-grid", action="store_true", help="Always emit 10mm ruler grid overlay PNG")
    p_audit.add_argument("--fail-on-warn", action="store_true", help="Treat layout warnings as non-zero exit errors")
    p_audit.set_defaults(func=cmd_audit)

    p_run = sub.add_parser("run", help="Execute a Python figure generation script with scripts/ in PYTHONPATH")
    p_run.add_argument("script", help="Path to Python builder script")
    p_run.add_argument("script_args", nargs=argparse.REMAINDER, help="Arguments forwarded to script")
    p_run.set_defaults(func=cmd_run)

    p_self = sub.add_parser("selftest", help="Run end-to-end engine self-test")
    p_self.add_argument("out_dir", nargs="?", default="/tmp/human-academic-figures-check", help="Output directory")
    p_self.set_defaults(func=cmd_selftest)

    return ap


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
