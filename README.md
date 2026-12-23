# ProseLens

**Hybrid AI-Slop & Stylometric Forensics Engine for `.docx` Manuscripts**

[![Tests](https://github.com/deepstratAI/ProseLens/actions/workflows/tests.yml/badge.svg)](https://github.com/deepstratAI/ProseLens/actions/workflows/tests.yml)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-1B365D.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-27AE60.svg)](LICENSE)
[![Mode: Hybrid & Offline](https://img.shields.io/badge/Mode-Hybrid%20%7C%20100%25%20Offline-2C5282.svg)](#hybrid-vs-offline-mode)
[![Output: Visual Excel](https://img.shields.io/badge/Output-5--Tab%20Visual%20Excel-145A32.svg)](#the-5-tab-excel-audit-report)

**ProseLens** is a local VS Code editorial forensics agent built for writers, editors, and researchers who want to self-audit `.docx` articles, books, newsletters, and reports before publishing.

Drop a `.docx` draft into `input/`, run one command, and get a **visual + granular 5-tab Excel dashboard** that classifies every section and paragraph into **three actionable buckets**—showing *exactly* what triggered every flag and how to fix it.

---

## The Three-Bucket Classification Model

Instead of an opaque, black-box `"47% AI"` guess, ProseLens evaluates prose along two axes—**AI Stylometric Signal** and **Editorial Craft / Slop Density**—and assigns every section and paragraph to one of three buckets:

| Bucket | Visual Badge | What It Means | Recommended Action |
| :--- | :---: | :--- | :--- |
| **Human Written** | 🟢 Green | Natural sentence burstiness, concrete specifics, organic voice, and minimal template crutches. | **Keep as-is.** |
| **AI-Written Proper** | 🟡 Amber | Clean, accurate, cliché-free writing that still exhibits subtle synthetic smoothness (uniform cadence, balanced textbook symmetry, tight predictability). | **Optional light polish** (vary sentence lengths, sharpen openings/closings). |
| **AI-Written Slop** | 🔴 Red | High density of synthetic crutches (`Not X, but Y`, `quietly`, `delve`, `tapestry`, participle tails, bold-lead bullet stacks, fortune-cookie closers) and/or hollow abstraction. | **Mandatory rewrite** (logged in the Paragraph Forensics queue with exact diagnosis & fix). |

---

## Architecture Overview

```mermaid
flowchart LR
    A[input/*.docx] --> B[Stage 0: ingest_docx.py<br/>Direct python-docx XML parser]
    B --> C[Stage 1: stylometry_engine.py<br/>22 Universal Rules + Statistical Forensics]
    C --> D{Execution Mode}
    D -->|--mode offline / No API key| E[Stage 2A: scoring_engine.py<br/>Deterministic 3-Bucket Scorer]
    D -->|--mode hybrid + .env key| F[Stage 2B: llm_classifier.py<br/>Gemini 2.5 Flash Free Tier<br/>Grounded in Stage 1 Metrics]
    F -->|API error fallback| E
    E --> G[Stage 3: build_excel_report.py<br/>5-Tab Visual + Granular .xlsx]
    F --> G
    G --> H[output/*_ProseLens_Audit.xlsx]
```

### Hybrid vs. Offline Mode

| Feature | `--mode hybrid` *(Default if `.env` key set)* | `--mode offline` *(100% Local)* |
| :--- | :--- | :--- |
| **Stage 1: Exact Counts & Stylometry** | Local Python (zero hallucination) | Local Python (identical) |
| **Stage 2: Semantic & Substance Judgment** | **Gemini 2.5 Flash** (AI Studio free tier, configurable via `.env`) | Deterministic multi-dimension scoring |
| **Paragraph Fix Column** | Natural **Suggested Human Rewrites** | Rule-based **Actionable Fix Prescriptions** |
| **Network Calls / Privacy** | Sends section prose to Google AI Studio API *(note: AI Studio free tier data may be used by Google to improve products; paid PAYG is not)* | **Zero network calls** — 100% air-gapped for confidential/unpublished drafts |
| **Auto-Fallback** | Seamlessly falls back to Offline per section if rate-limited or key is missing | Always deterministic |

---

## What Stage 1 Measures (Zero Model Required)

All 22 universal patterns live in [`rules/universal_slop_rules.yaml`](rules/universal_slop_rules.yaml) and are **density-normalized per 1,000 words** (so a 700-word newsletter and a 6,000-word chapter are scored fairly):

1. **Syntactic Crutches (9 rules):** Contrastive negation (`Not X, but Y`), negative preambles (`This article will not...`), rule-of-three cadence loops, participle-tail pileups (`, quietly draining...`), throat-clearing signposting, staccato 1-line mic-drop paragraphs, negative-first openers, symmetrical semicolon antithesis (`Without X; with it, Y`), announcer lead-ins (`This is where...`).
2. **Adverbs & Intensifiers (4 rules):** `quietly/silently/subtly`, inflated scale words (`massive, staggering, relentless`), frictionless filler adverbs (`seamlessly, effortlessly, fundamentally, moreover`), melodramatic modifiers (`before a single...`, `at its core`).
3. **Verbs & Metaphors (3 rules):** Zero-tolerance AI cliché verbs (`delve, forge, unpack, harness, unlock, illuminate, demystify, elevate`), spatial crutches (`sits inside / at the heart of`), scripted stage directions (`Pause and...`, `Picture this:`).
4. **Abstract Fluff (2 rules):** Grandiose buzzword nouns (`tapestry, beacon, testament, game-changer, bedrock, paradigm`), stock idioms (`double-edged sword, crystal ball, north star, silver bullet`).
5. **Punctuation & Structural Tells (4 rules):** Em-dash (`—`) density & multi-dash sentences, rhetorical Q&A ping-pong (`Why? Because... / The catch?`), consecutive bold-lead bullet stacks (detected directly from Word XML bold runs), and fortune-cookie section closers.
6. **Statistical & Information-Theoretic Forensics:** Abbreviation-safe sentence-length burstiness (`CV`), adjacent sentence-length delta, paragraph-length uniformity (`Para CV`), Flesch-Kincaid readability variance, length-invariant vocabulary diversity (`MATTR`), hapax legomena ratio, 3-gram repetition rate, Shannon word entropy, and **fixed-window `zlib` compression ratio** (a deterministic predictability proxy).

---

## Quickstart (VS Code / Local Terminal)

### 1. Clone & Create Virtual Environment
```bash
git clone https://github.com/deepstratAI/ProseLens.git
cd ProseLens

python -m venv .venv

# Windows Command Prompt (cmd):
.venv\Scripts\activate.bat
# Windows PowerShell:
.venv\Scripts\Activate.ps1
# macOS / Linux:
source .venv/bin/activate

pip install -r requirements.txt
```

### 2. Configure API Key (Optional — Required Only for Hybrid Mode)
```bash
# Windows cmd:
copy .env.example .env
# PowerShell / macOS / Linux:
cp .env.example .env
```
Open `.env` and add your Google AI Studio key:
```dotenv
GEMINI_API_KEY=your_actual_key_here
GEMINI_MODEL=gemini-2.5-flash
GEMINI_MAX_RPM=10
```
> **Security Note:** `.env`, `*.key`, `input/*.docx`, and `output/*` are strictly excluded in `.gitignore` so your API keys and unpublished drafts are never committed to GitHub. The API key is sent via the `x-goog-api-key` HTTP header (never in URL query strings).

### 3. Drop a `.docx` File in `input/` & Run
```bash
# Default: Hybrid mode (automatically falls back to Offline if GEMINI_API_KEY is unset)
python scripts/run_detector.py

# Force 100% local offline execution (zero network calls)
python scripts/run_detector.py --mode offline

# Audit a specific file directly
python scripts/run_detector.py path/to/my_article.docx
```

**VS Code One-Click Tasks:** Press `Ctrl+Shift+P` (`Cmd+Shift+P` on macOS) → **Tasks: Run Task** → choose:
* `ProseLens: Audit input/ (Hybrid — Auto Fallback to Offline)`
* `ProseLens: Audit input/ (100% Offline — Zero Network Calls)`
* `ProseLens: Run Automated Test Suite`

---

## The 5-Tab Excel Audit Report

Every scanned `.docx` produces `output/<filename>_ProseLens_Audit.xlsx`:

![ProseLens Executive Dashboard Preview](docs/assets/dashboard_preview.png)

1. **`1_Executive_Dashboard`** — KPI strip (`Overall Risk Index`, `% Human Written`, `% AI-Written Proper`, `% AI-Written Slop`, scope & breach counts), live formula 3-bucket summary table, 5-dimension risk profile table, and **3 native Excel charts** (3-Bucket Word Share Pie, 5-Dimension Risk Bar, and Section-by-Section Risk Timeline).
2. **`2_Section_Scorecard`** — Section-by-section metrics (`Burstiness CV`, `Para CV`, `MATTR`, `Compression`, `Em-Dash/1k`, `Slop Density/1k`), `Predictability (1–5)`, `Substance (1–5)`, color-scale heatmaps, and evidence rationale.
3. **`3_Paragraph_Forensics`** — Full filterable paragraph audit queue with exact `Para_ID`, matched rule tags, excerpt, diagnosis, suggested rewrite/prescription, and an interactive **`Author_Decision` Excel dropdown** (`Keep / Accept / Modify / Reject / False Positive / Pending`).
4. **`4_Signal_Concordance`** — Every single rule checked, sorted with breaches at the top, showing `Actual Count`, `Density/1k`, `Max Cap/1k`, `PASS / OVER CAP / ZERO TOLERANCE BREACH` status, matched snippets, and paragraph coordinates.
5. **`5_Methodology_&_Config`** — Full audit trail (ProseLens version, UTC timestamp, SHA-256 hash of the `.docx`, execution mode, model ID, active weights, and thresholds).

---

## Customizing Rules

Edit [`rules/universal_slop_rules.yaml`](rules/universal_slop_rules.yaml) (or pass `--rules path/to/custom.yaml`) to add domain-specific watchlists, tighten caps per 1,000 words, or tune dimension weights—without modifying a single line of Python.

See [`docs/SCHEMA.md`](docs/SCHEMA.md) for the complete repository layout, YAML ruleset schema, and JSON contracts (`*_scan.json` and `*_audit.json`).

---

## Running Tests

```bash
python -m unittest discover -s tests -v
```

---

## License

MIT License — © 2026 DeepStratAI. See [LICENSE](LICENSE).
