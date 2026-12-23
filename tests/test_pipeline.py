#!/usr/bin/env python3
"""
ProseLens — End-to-End Automated Test Suite.

Validates:
  - Direct .docx ingestion (Heading tree, bold-lead bullet XML detection, table exclusion)
  - Abbreviation-safe sentence segmentation
  - Stage 1 stylometric math & 22-pattern universal rule detection
  - Stage 2A deterministic 3-bucket separation (Human Written vs. AI-Written Proper vs. AI-Written Slop)
  - Stage 2B hybrid JSON parser & graceful fallback when API is unavailable
  - Stage 3 5-tab Excel workbook generation, formulas, charts, conditional formats & dropdowns
"""

from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from scripts.build_excel_report import build_excel_report
from scripts.ingest_docx import parse_docx
from scripts.llm_classifier import _extract_json_object, run_hybrid_audit
from scripts.run_detector import process_single_docx
from scripts.scoring_engine import (
    BUCKET_HUMAN,
    BUCKET_PROPER,
    BUCKET_SLOP,
    build_offline_audit,
)
from scripts.stylometry_engine import load_rules, scan_document, split_sentences
from tests.generate_sample_docx import create_sample_docx


class TestProseLensPipeline(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.tmp_dir = tempfile.TemporaryDirectory()
        cls.tmp_path = Path(cls.tmp_dir.name)
        cls.sample_docx = create_sample_docx(cls.tmp_path / "sample_mixed_draft.docx")
        cls.rules = load_rules(PROJECT_ROOT / "rules" / "universal_slop_rules.yaml")

    @classmethod
    def tearDownClass(cls) -> None:
        cls.tmp_dir.cleanup()

    def test_abbreviation_safe_sentence_splitter(self) -> None:
        text = (
            "Dr. Elena Alvarez tracked 12 U.S. cities between Jan. 2022 and Oct. 2025, "
            "e.g. Austin and Denver. Output rose 3.14% overall! Did it hold?"
        )
        sents = split_sentences(text)
        self.assertEqual(len(sents), 3, f"Expected 3 sentences, got {len(sents)}: {sents}")

    def test_docx_ingestion_headings_bullets_and_table_exclusion(self) -> None:
        parsed = parse_docx(self.sample_docx)
        self.assertEqual(parsed["table_count"], 1)
        self.assertEqual(len(parsed["sections"]), 4)
        # Ensure table text did not leak into prose paragraphs
        all_prose = " ".join(p["text"] for s in parsed["sections"] for p in s["paragraphs"])
        self.assertNotIn("2019 Baseline", all_prose)
        # Section 3 should detect 3 bold-lead bullet items from native Word XML runs
        sec3 = parsed["sections"][2]
        bold_bullets = [p for p in sec3["paragraphs"] if p["is_bold_lead_bullet"]]
        self.assertEqual(len(bold_bullets), 3)

    def test_stage1_and_stage2a_three_bucket_separation(self) -> None:
        parsed = parse_docx(self.sample_docx)
        scan = scan_document(parsed, self.rules)
        audit = build_offline_audit(scan, self.rules)

        sec_by_num = {s["section_id"]: s for s in audit["sections"]}
        # Section 1 (organic human prose) -> Human Written
        self.assertEqual(sec_by_num["S01"]["bucket"], BUCKET_HUMAN)
        # Section 2 (clean uniform cadence prose) -> AI-Written Proper
        self.assertEqual(sec_by_num["S02"]["bucket"], BUCKET_PROPER)
        # Section 3 (dense AI slop) -> AI-Written Slop
        self.assertEqual(sec_by_num["S03"]["bucket"], BUCKET_SLOP)
        # Risk ordering strictly S01 < S02 < S03
        self.assertLess(sec_by_num["S01"]["risk_score"], sec_by_num["S02"]["risk_score"])
        self.assertLess(sec_by_num["S02"]["risk_score"], sec_by_num["S03"]["risk_score"])

        # Concordance must catch key zero-tolerance & structural triggers
        conc = {c["rule_id"]: c for c in audit["concordance"]}
        self.assertEqual(conc["V-01"]["status"], "ZERO TOLERANCE BREACH")
        self.assertEqual(conc["S-08"]["status"], "ZERO TOLERANCE BREACH")
        self.assertGreaterEqual(conc["P-03"]["actual_count"], 3)  # Bold-lead bullet stack
        self.assertGreaterEqual(conc["P-04"]["actual_count"], 1)  # Fortune-cookie closer
        self.assertGreaterEqual(conc["S-06"]["actual_count"], 1)  # Staccato mic-drop

        # Word-weighted percentages sum to 100.0
        s = audit["document_summary"]
        total_pct = round(s["pct_human_written"] + s["pct_ai_written_proper"] + s["pct_ai_written_slop"], 1)
        self.assertAlmostEqual(total_pct, 100.0, places=1)

    def test_hybrid_json_extractor_and_mocked_gemini_merge(self) -> None:
        raw = '```json\n{"section_bucket": "AI-Written Slop", "section_risk_score": 88}\n```'
        parsed_json = _extract_json_object(raw)
        self.assertEqual(parsed_json["section_bucket"], "AI-Written Slop")

        parsed = parse_docx(self.sample_docx)
        scan = scan_document(parsed, self.rules)

        def fake_gemini(prompt, api_key, model, timeout_sec, max_retries=3):
            return {
                "section_bucket": "AI-Written Proper",
                "section_risk_score": 40.0,
                "section_predictability_score": 4,
                "section_substance_score": 4,
                "section_rationale": "Mocked hybrid rationale.",
                "paragraphs": [],
            }

        with patch("scripts.llm_classifier.get_gemini_config", return_value={
            "api_key": "fake-test-key", "model": "gemini-2.5-flash", "max_rpm": 600, "timeout_sec": 10
        }), patch("scripts.llm_classifier._call_gemini_json", side_effect=fake_gemini):
            hybrid_audit = run_hybrid_audit(scan, self.rules, PROJECT_ROOT, verbose=False)
            self.assertEqual(hybrid_audit["mode"], "hybrid")
            self.assertEqual(hybrid_audit["model_used"], "gemini-2.5-flash")
            self.assertEqual(hybrid_audit["sections"][0]["evidence_rationale"], "Mocked hybrid rationale.")

    def test_stage3_excel_workbook_structure_charts_and_formulas(self) -> None:
        out_dir = self.tmp_path / "out"
        xlsx_path = process_single_docx(
            docx_path=self.sample_docx,
            rules=self.rules,
            output_dir=out_dir,
            mode="offline",
            save_json=True,
            verbose=False,
        )
        self.assertTrue(xlsx_path.exists())
        self.assertTrue((out_dir / "sample_mixed_draft_scan.json").exists())
        self.assertTrue((out_dir / "sample_mixed_draft_audit.json").exists())

        wb = load_workbook(str(xlsx_path))
        expected_tabs = [
            "1_Executive_Dashboard",
            "2_Section_Scorecard",
            "3_Paragraph_Forensics",
            "4_Signal_Concordance",
            "5_Methodology_&_Config",
        ]
        self.assertEqual(wb.sheetnames, expected_tabs)

        # Dashboard has 3 native charts and live COUNTIF/SUMIF formulas
        ws_dash = wb["1_Executive_Dashboard"]
        self.assertEqual(len(ws_dash._charts), 3)
        self.assertTrue(str(ws_dash["B11"].value).startswith("=COUNTIF("))
        self.assertTrue(str(ws_dash["C11"].value).startswith("=SUMIF("))

        # Paragraph Forensics has Author_Decision dropdown validation
        ws_para = wb["3_Paragraph_Forensics"]
        self.assertGreaterEqual(len(ws_para.data_validations.dataValidation), 1)
        self.assertGreater(ws_para.max_row, 10)

        # Concordance has all 22 universal rules
        ws_conc = wb["4_Signal_Concordance"]
        self.assertEqual(ws_conc.max_row, 23)  # 1 header + 22 rules


if __name__ == "__main__":
    unittest.main()
