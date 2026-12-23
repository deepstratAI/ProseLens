# ProseLens — Project Architecture & Data Schema (`v1.0.0`)

This document defines the repository layout, configuration schema, intermediate JSON contracts, and Excel workbook cell contract so contributors and downstream agents can extend **ProseLens** cleanly.

---

## 1. Repository Layout

```text
ProseLens/
├── .gitignore                        # Blocks .env, keys, input/*.docx, output/*, .venv/
├── .env.example                      # Safe template for Google AI Studio config
├── .vscode/
│   └── tasks.json                    # One-click VS Code Hybrid, Offline & Test tasks
├── LICENSE                           # MIT License (DeepStratAI)
├── README.md                         # Project documentation & quickstart
├── requirements.txt                  # Minimal Python dependencies (5 packages)
├── docs/
│   └── SCHEMA.md                     # This specification
├── rules/
│   └── universal_slop_rules.yaml     # Editable 22-pattern universal ruleset & weights
├── input/
│   └── .gitkeep                      # Drop .docx drafts here (git-ignored)
├── output/
│   └── .gitkeep                      # Generated .xlsx reports & JSON snapshots (git-ignored)
├── scripts/
│   ├── __init__.py                   # Package version
│   ├── ingest_docx.py                # Stage 0: Direct python-docx XML parser
│   ├── stylometry_engine.py          # Stage 1: Deterministic 22-rule + statistical forensics
│   ├── scoring_engine.py             # Stage 2A: Deterministic Offline 3-bucket classifier
│   ├── llm_classifier.py             # Stage 2B: Gemini 2.5 Flash Hybrid classifier + fallback
│   ├── build_excel_report.py         # Stage 3: 5-tab visual + granular Excel builder
│   └── run_detector.py               # Main CLI orchestrator
└── tests/
    ├── generate_sample_docx.py       # Synthetic 3-bucket .docx test fixture generator
    └── test_pipeline.py              # End-to-end automated unittest suite
```

---

## 2. Ruleset Schema (`rules/universal_slop_rules.yaml`)

```yaml
ruleset_version: "1.0.0"
ruleset_name: "String"

thresholds:
  slop_risk_min: 52.0                 # Float (0-100): section risk >= this -> AI-Written Slop
  proper_risk_min: 26.0               # Float (0-100): section risk >= this -> AI-Written Proper
  slop_density_hard_trigger: 12.0     # Weighted slop points per 1k words -> AI-Written Slop
  burstiness_cv_flat: 0.36            # Sentence-length CV flat threshold
  burstiness_cv_borderline: 0.44      # Sentence-length CV borderline threshold
  para_cv_flat: 0.28                  # Paragraph-length CV flat threshold
  compression_ratio_high: 0.44        # Fixed-window zlib ratio below this = predictable
  mattr_low: 0.68                     # Moving-Average TTR below this = low vocab variety
  long_sentence_words: 35             # Word-count readability flag threshold

dimension_weights:                    # Normalized automatically; recommended sum = 100
  lexical_slop: 28
  syntactic_crutches: 28
  cadence_flatness: 18
  predictability_proxy: 14
  structural_tells: 12

patterns:
  - id: "S-01"                        # Unique rule identifier
    category: "Syntactic Crutches"    # One of 5 editorial categories
    name: "Human-readable name"
    severity: "High | Medium"
    weight: 4.0                       # Per-hit weight used in slop density scoring
    cap_per_1k: 0.8                   # Recommended max hits per 1,000 words (0.0 = zero tolerance)
    match_type: "word_list | phrase_list | regex_list | structural"
    terms: ["..."]                    # Present for word_list / phrase_list
    patterns: ["..."]                 # Present for regex_list (compiled with re.IGNORECASE)
    structural_key: "..."             # Present for structural rules
    prescription: "Deterministic editorial fix instruction."
```

---

## 3. Stage 1 Output Schema (`output/<stem>_scan.json`)

Produced deterministically by `scripts/stylometry_engine.py`:

```json
{
  "schema_version": "1.0.0",
  "ruleset_version": "1.0.0",
  "ruleset_name": "ProseLens Universal Editorial Taxonomy",
  "document": {
    "document_name": "draft.docx",
    "source_path": "input/draft.docx",
    "sha256": "<64-char hex digest>",
    "title": "Document Title",
    "table_count": 1,
    "total_sections": 4,
    "total_paragraphs": 18,
    "total_words": 1420,
    "metrics": {
      "word_count": 1420,
      "sentence_count": 82,
      "avg_sentence_len": 17.3,
      "sentence_len_sd": 8.2,
      "burstiness_cv": 0.474,
      "adjacent_len_delta": 7.9,
      "para_len_cv": 0.341,
      "fk_grade": 10.2,
      "fk_grade_sd": 1.85,
      "mattr": 0.782,
      "hapax_ratio": 0.614,
      "trigram_repeat_per_100w": 0.42,
      "compression_ratio": 0.512,
      "word_entropy": 8.64,
      "opener_diversity": 0.889,
      "em_dash_count": 3,
      "em_dash_per_1k": 2.11,
      "long_sentences_count": 2,
      "long_sentence_examples": ["..."]
    }
  },
  "sections": [
    {
      "section_id": "S01",
      "heading": "Section Title",
      "heading_level": 2,
      "paragraph_count": 4,
      "metrics": { "...same shape as document.metrics..." },
      "rule_counts": {"S-01": 2, "W-01": 3},
      "weighted_slop_points": 18.5,
      "slop_density_per_1k": 41.2,
      "paragraphs": [
        {
          "para_id": "S01-P01",
          "doc_para_index": 1,
          "section_id": "S01",
          "section_heading": "Section Title",
          "text": "Full paragraph text...",
          "word_count": 78,
          "is_list_item": false,
          "is_bold_lead_bullet": false,
          "metrics": { "...paragraph-level metrics..." },
          "hits": [
            {
              "rule_id": "S-01",
              "category": "Syntactic Crutches",
              "name": "Contrastive Negation ('Not X, but Y')",
              "severity": "High",
              "weight": 4.0,
              "count": 1,
              "examples": ["not just convenience, but survival"],
              "prescription": "State the positive claim directly..."
            }
          ],
          "weighted_slop_points": 4.0,
          "slop_density_per_1k": 51.28
        }
      ]
    }
  ],
  "concordance": [
    {
      "rule_id": "V-01",
      "category": "Verbs & Metaphors",
      "name": "High-Frequency AI Cliché Verbs",
      "severity": "High",
      "weight": 4.5,
      "actual_count": 2,
      "per_1k_density": 1.41,
      "max_cap_per_1k": 0.0,
      "status": "ZERO TOLERANCE BREACH | OVER CAP | PASS",
      "examples": ["delve", "forged"],
      "locations": ["S03-P01", "S03-P02"],
      "prescription": "..."
    }
  ]
}
```

---

## 4. Stage 2 Output Schema (`output/<stem>_audit.json`)

Shared contract produced identically by both `scripts/scoring_engine.py` (Offline) and `scripts/llm_classifier.py` (Hybrid):

```json
{
  "schema_version": "1.0.0",
  "generated_at_utc": "2026-12-22T10:30:00Z",
  "mode": "hybrid | hybrid_partial | offline | offline_fallback",
  "model_used": "gemini-2.5-flash | None (Deterministic Stylometry)",
  "ruleset_version": "1.0.0",
  "ruleset_name": "ProseLens Universal Editorial Taxonomy",
  "document_summary": {
    "document_name": "draft.docx",
    "title": "Document Title",
    "sha256": "<sha256>",
    "total_words": 1420,
    "total_sections": 4,
    "total_paragraphs": 18,
    "table_count_excluded": 1,
    "overall_risk_index": 42.3,
    "overall_verdict": "Moderate AI-Slop — Targeted Editing Needed",
    "pct_human_written": 41.5,
    "pct_ai_written_proper": 26.2,
    "pct_ai_written_slop": 32.3,
    "rule_breaches_count": 6,
    "flagged_paragraphs_count": 10,
    "slop_paragraphs_count": 6,
    "dimension_scores": {
      "lexical_slop": 48.0,
      "syntactic_crutches": 55.2,
      "cadence_flatness": 39.5,
      "predictability_proxy": 22.0,
      "structural_tells": 34.0
    },
    "document_metrics": { "...from scan.json..." }
  },
  "sections": [
    {
      "section_id": "S01",
      "heading": "Section Title",
      "heading_level": 2,
      "word_count": 320,
      "paragraph_count": 4,
      "bucket": "Human Written | AI-Written Proper | AI-Written Slop",
      "risk_score": 14.2,
      "predictability_score": 2,
      "substance_score": 5,
      "burstiness_cv": 0.56,
      "para_len_cv": 0.39,
      "mattr": 0.81,
      "compression_ratio": 0.534,
      "em_dash_per_1k": 0.0,
      "long_sentences_count": 0,
      "slop_density_per_1k": 0.0,
      "dimension_scores": { "...5 floats 0-100..." },
      "top_triggers": "None",
      "evidence_rationale": "Concise editorial assessment.",
      "source": "hybrid:gemini-2.5-flash | offline_deterministic"
    }
  ],
  "paragraphs": [
    {
      "para_id": "S01-P01",
      "doc_para_index": 1,
      "section_id": "S01",
      "section_heading": "Section Title",
      "word_count": 78,
      "bucket": "Human Written | AI-Written Proper | AI-Written Slop",
      "risk_score": 12.0,
      "predictability_score": 2,
      "substance_score": 5,
      "matched_rules": "None",
      "hit_count": 0,
      "excerpt": "Full paragraph text...",
      "diagnosis": "Reason for classification.",
      "suggested_fix_or_rewrite": "Keep as-is. | Natural rewrite / fix prescription.",
      "author_decision": "Keep | Pending",
      "source": "hybrid:gemini-2.5-flash | offline_deterministic"
    }
  ],
  "concordance": [ "...carried from scan.json..." ],
  "config_snapshot": {
    "thresholds": {},
    "dimension_weights": {}
  }
}
```

---

## 5. Excel Workbook Contract (`output/<stem>_ProseLens_Audit.xlsx`)

| Tab # | Exact Worksheet Name | Key Features |
| :---: | :--- | :--- |
| 1 | `1_Executive_Dashboard` | 6 KPI cards, Verdict banner, live `COUNTIF`/`SUMIF` 3-bucket table linked to Tab 3, 5-dimension table, **3 native charts** (3-Bucket Pie, 5-Dimension Bar, Section Risk Timeline Column Chart). |
| 2 | `2_Section_Scorecard` | One row per Word Heading (`S01`..`SN`), bucket badges, 3-color conditional scale on `Risk_Score` & `Slop_Density/1k`, frozen panes, auto-filter. |
| 3 | `3_Paragraph_Forensics` | One row per paragraph (`S01-P01`..), wrapped excerpts with dynamic row height, 3-color risk scale, and native Excel `DataValidation` dropdown on `Author_Decision`. |
| 4 | `4_Signal_Concordance` | All 22 rules sorted breaches-first, density vs. cap comparison, `ZERO TOLERANCE BREACH` / `OVER CAP` / `PASS` badges, matched snippets & paragraph IDs. |
| 5 | `5_Methodology_&_Config` | Document SHA-256 hash, timestamp, mode, model ID, 3-bucket rubric, and active threshold/weight snapshot. |
