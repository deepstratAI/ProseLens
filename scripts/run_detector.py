#!/usr/bin/env python3
"""
ProseLens — Main CLI Entrypoint.

Drop one or more .docx manuscripts into `input/` and run:
    python scripts/run_detector.py                  # Hybrid (auto-fallback to Offline if no API key)
    python scripts/run_detector.py --mode offline   # 100% local deterministic Python (zero network)
    python scripts/run_detector.py path/to/file.docx
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import List

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from scripts import __version__
from scripts.build_excel_report import build_excel_report
from scripts.ingest_docx import parse_docx
from scripts.llm_classifier import run_hybrid_audit
from scripts.scoring_engine import build_offline_audit
from scripts.stylometry_engine import load_rules, scan_document


def _discover_inputs(explicit_files: List[str], input_dir: Path) -> List[Path]:
    if explicit_files:
        paths = [Path(f) for f in explicit_files]
        missing = [p for p in paths if not p.exists()]
        if missing:
            raise FileNotFoundError(f"Input file(s) not found: {', '.join(str(p) for p in missing)}")
        return paths

    if not input_dir.exists():
        raise FileNotFoundError(f"Input folder does not exist: {input_dir}")

    return sorted(
        p for p in input_dir.glob("*.docx")
        if not p.name.startswith("~$") and p.is_file()
    )


def process_single_docx(
    docx_path: Path,
    rules: dict,
    output_dir: Path,
    mode: str,
    save_json: bool = True,
    verbose: bool = True,
) -> Path:
    """Run full ProseLens pipeline (Stage 0 -> 1 -> 2 -> 3) for one .docx file."""
    output_dir.mkdir(parents=True, exist_ok=True)
    stem = docx_path.stem.strip().replace(" ", "_")

    if verbose:
        print(f"\n{'=' * 72}")
        print(f"[ProseLens v{__version__}] Auditing: {docx_path.name}")
        print(f"{'=' * 72}")

    # Stage 0: Direct .docx ingestion
    parsed = parse_docx(docx_path)
    if parsed["total_words"] == 0:
        raise ValueError(f"No readable prose found in {docx_path.name}")

    # Stage 1: Deterministic stylometry & 22-rule slop scan
    scan_data = scan_document(parsed, rules)
    if save_json:
        scan_path = output_dir / f"{stem}_scan.json"
        scan_path.write_text(json.dumps(scan_data, indent=2, ensure_ascii=False), encoding="utf-8")

    # Stage 2: 3-Bucket classification (Hybrid Gemini 2.5 Flash OR 100% Offline)
    if mode == "offline":
        audit_data = build_offline_audit(scan_data, rules)
    else:
        audit_data = run_hybrid_audit(scan_data, rules, project_root=PROJECT_ROOT, verbose=verbose)

    if save_json:
        audit_path = output_dir / f"{stem}_audit.json"
        audit_path.write_text(json.dumps(audit_data, indent=2, ensure_ascii=False), encoding="utf-8")

    # Stage 3: Visual + Granular 5-Tab Excel Workbook
    xlsx_path = output_dir / f"{stem}_ProseLens_Audit.xlsx"
    build_excel_report(audit_data, xlsx_path)

    if verbose:
        s = audit_data["document_summary"]
        print(f"  Mode / Model       : {audit_data['mode'].upper()} ({audit_data['model_used']})")
        print(f"  Words / Sections   : {s['total_words']:,} words | {s['total_sections']} sections | {s['total_paragraphs']} paragraphs")
        print(f"  Overall Risk Index : {s['overall_risk_index']:.1f} / 100")
        print(f"  3-Bucket Breakdown : Human Written {s['pct_human_written']:.1f}% | AI-Written Proper {s['pct_ai_written_proper']:.1f}% | AI-Written Slop {s['pct_ai_written_slop']:.1f}%")
        print(f"  Rule Breaches      : {s['rule_breaches_count']} / {len(audit_data['concordance'])}")
        print(f"  Verdict            : {s['overall_verdict']}")
        print(f"  Excel Report       : {xlsx_path}")

    return xlsx_path


def main() -> int:
    parser = argparse.ArgumentParser(
        prog="ProseLens",
        description="ProseLens — Hybrid AI-Slop & Stylometric Forensics Engine (.docx -> .xlsx)",
    )
    parser.add_argument(
        "files",
        nargs="*",
        help="Optional explicit .docx file path(s). When omitted, scans all *.docx inside input/.",
    )
    parser.add_argument(
        "--mode",
        choices=["hybrid", "offline"],
        default="hybrid",
        help="hybrid (default): Stage 1 Python + Stage 2 Gemini 2.5 Flash (auto-falls back to offline if no .env key). offline: 100%% local zero-network Python.",
    )
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=PROJECT_ROOT / "input",
        help="Directory containing input .docx files (default: input/).",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=PROJECT_ROOT / "output",
        help="Directory for generated Excel reports and JSON artifacts (default: output/).",
    )
    parser.add_argument(
        "--rules",
        type=Path,
        default=PROJECT_ROOT / "rules" / "universal_slop_rules.yaml",
        help="Path to YAML slop ruleset (default: rules/universal_slop_rules.yaml).",
    )
    parser.add_argument(
        "--no-json",
        action="store_true",
        help="Skip saving intermediate *_scan.json and *_audit.json files.",
    )
    parser.add_argument(
        "--quiet",
        action="store_true",
        help="Suppress console summary output.",
    )
    args = parser.parse_args()

    try:
        targets = _discover_inputs(args.files, args.input_dir)
    except FileNotFoundError as exc:
        print(f"[ProseLens Error] {exc}", file=sys.stderr)
        return 1

    if not targets:
        print(f"[ProseLens] No .docx files found in '{args.input_dir}'. Drop a .docx draft into input/ and re-run.")
        return 0

    rules = load_rules(args.rules)

    produced = []
    for docx_path in targets:
        try:
            xlsx = process_single_docx(
                docx_path=docx_path,
                rules=rules,
                output_dir=args.output_dir,
                mode=args.mode,
                save_json=not args.no_json,
                verbose=not args.quiet,
            )
            produced.append(xlsx)
        except Exception as exc:
            print(f"[ProseLens Error] Failed processing '{docx_path.name}': {exc}", file=sys.stderr)
            return 1

    if not args.quiet:
        print(f"\n[ProseLens] Done! Generated {len(produced)} Excel audit report(s) in {args.output_dir}\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
