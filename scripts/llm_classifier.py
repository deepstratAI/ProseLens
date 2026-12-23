#!/usr/bin/env python3
"""
ProseLens — Stage 2B: Hybrid Gemini 2.5 Flash Classifier (Google AI Studio).

Enriches Stage 1 deterministic stylometry with semantic & rhetorical judgment:
  - Evaluates true originality/substance vs. polished generic prose
  - Catches subtle rhetorical slop (fortune-cookie closers, singsong triads,
    manufactured transitions) that pure regex cannot reliably detect
  - Separates Human Written / AI-Written Proper / AI-Written Slop cleanly
  - Generates natural, direct Suggested Human Rewrites for flagged paragraphs

Security & Resilience:
  - Reads GEMINI_API_KEY exclusively from environment / .env (never hardcoded)
  - Sends key via `x-goog-api-key` HTTP header (never in URL query string)
  - Respects AI Studio free-tier RPM limits with automatic token-bucket pacing
  - Retries transient 429 / 500 / 503 errors with exponential backoff
  - Falls back gracefully per section to Stage 2A deterministic offline results
    if any call fails, guaranteeing a complete Excel report every time.
"""

from __future__ import annotations

import json
import os
import re
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import requests

from scripts.scoring_engine import (
    BUCKET_HUMAN,
    BUCKET_PROPER,
    BUCKET_SLOP,
    build_offline_audit,
    finalize_audit_summary,
)

VALID_BUCKETS = {BUCKET_HUMAN, BUCKET_PROPER, BUCKET_SLOP}
GEMINI_ENDPOINT_TMPL = "https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"

SYSTEM_PROMPT = """You are ProseLens, an expert editorial forensics analyst.
Your job is to audit a document section and every paragraph inside it using BOTH:
  (1) the actual prose text, and
  (2) the verified Stage 1 deterministic stylometry & rule-hit data provided alongside it.

Classify every section and paragraph into EXACTLY ONE of three buckets:
  - "Human Written": Natural rhythm and sentence variation, concrete specifics/voice, minimal synthetic crutches.
  - "AI-Written Proper": Clean, accurate, useful prose with few/no obvious clichés, BUT showing subtle synthetic smoothness (uniform cadence, overly balanced symmetry, predictable transitions, textbook polish).
  - "AI-Written Slop": Dense AI clichés/crutches ("Not X, but Y", "quietly/seamlessly/delve/tapestry", participle tails, throat-clearing signposting, bold-lead bullet stacks, fortune-cookie aphorisms) and/or hollow generic fluff.

Rules:
1. NEVER invent rule counts—trust the provided Stage 1 metrics and rule hits.
2. Score `predictability_score` (1=very organic/surprising, 5=highly predictable/formulaic) and `substance_score` (1=hollow fluff, 5=concrete, original, dense insight).
3. For "Human Written" paragraphs, set `suggested_fix_or_rewrite` to "Keep as-is."
4. For "AI-Written Proper" paragraphs, give a brief 1-sentence polish tip OR a lightly tightened rewrite preserving the author's meaning.
5. For "AI-Written Slop" paragraphs, write a crisp, natural, plain-English `suggested_fix_or_rewrite` that removes the synthetic crutches while keeping every factual detail.
6. Return STRICT JSON matching the requested schema—no markdown fences, no commentary outside JSON."""


def load_env_file(project_root: Path) -> None:
    """Load .env variables safely via python-dotenv or pure-Python fallback."""
    env_path = project_root / ".env"
    if not env_path.exists():
        return
    try:
        from dotenv import load_dotenv  # type: ignore

        load_dotenv(dotenv_path=env_path, override=False)
        return
    except ImportError:
        pass

    for line in env_path.read_text(encoding="utf-8").splitlines():
        s = line.strip()
        if not s or s.startswith("#") or "=" not in s:
            continue
        k, v = s.split("=", 1)
        k = k.strip()
        v = v.strip().strip('"').strip("'")
        if k and k not in os.environ:
            os.environ[k] = v


def get_gemini_config(project_root: Path) -> Dict[str, Any]:
    """Read Gemini API runtime settings from environment / .env."""
    load_env_file(project_root)
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if api_key.lower() in ("", "your_google_ai_studio_api_key_here", "none", "null"):
        api_key = ""
    model = os.environ.get("GEMINI_MODEL", "gemini-2.5-flash").strip() or "gemini-2.5-flash"
    try:
        max_rpm = max(1, int(os.environ.get("GEMINI_MAX_RPM", "10")))
    except ValueError:
        max_rpm = 10
    try:
        timeout_sec = max(10, int(os.environ.get("GEMINI_TIMEOUT_SEC", "60")))
    except ValueError:
        timeout_sec = 60
    return {
        "api_key": api_key,
        "model": model,
        "max_rpm": max_rpm,
        "timeout_sec": timeout_sec,
    }


def _build_section_prompt(
    scan_sec: Dict[str, Any],
    offline_sec: Dict[str, Any],
    offline_paras: List[Dict[str, Any]],
) -> str:
    """Construct compact, grounded Stage 2 prompt payload for a single section."""
    sec_payload = {
        "section_id": scan_sec["section_id"],
        "heading": scan_sec["heading"],
        "stage1_metrics": {
            "word_count": scan_sec["metrics"]["word_count"],
            "burstiness_cv": scan_sec["metrics"]["burstiness_cv"],
            "para_len_cv": scan_sec["metrics"]["para_len_cv"],
            "mattr": scan_sec["metrics"]["mattr"],
            "compression_ratio": scan_sec["metrics"]["compression_ratio"],
            "em_dash_per_1k": scan_sec["metrics"]["em_dash_per_1k"],
            "slop_density_per_1k": scan_sec["slop_density_per_1k"],
            "rule_counts": scan_sec["rule_counts"],
            "offline_baseline_risk": offline_sec["risk_score"],
            "offline_baseline_bucket": offline_sec["bucket"],
        },
        "paragraphs": [
            {
                "para_id": p["para_id"],
                "word_count": p["word_count"],
                "is_list_item": p["is_list_item"],
                "is_bold_lead_bullet": p["is_bold_lead_bullet"],
                "stage1_hits": [
                    {"rule_id": h["rule_id"], "name": h["name"], "count": h["count"], "examples": h["examples"]}
                    for h in p["hits"]
                ],
                "text": p["text"],
            }
            for p in scan_sec["paragraphs"]
        ],
    }

    schema_instruction = """Return a single JSON object with this EXACT structure:
{
  "section_bucket": "Human Written | AI-Written Proper | AI-Written Slop",
  "section_risk_score": 0.0,
  "section_predictability_score": 1,
  "section_substance_score": 5,
  "section_rationale": "Concise 1-2 sentence editorial assessment referencing both prose and Stage 1 metrics.",
  "paragraphs": [
    {
      "para_id": "S01-P01",
      "bucket": "Human Written | AI-Written Proper | AI-Written Slop",
      "risk_score": 0.0,
      "predictability_score": 1,
      "substance_score": 5,
      "diagnosis": "Specific reason this paragraph feels human, AI-proper, or AI-slop.",
      "suggested_fix_or_rewrite": "Keep as-is. OR crisp natural rewrite / polish suggestion."
    }
  ]
}"""

    return (
        f"{schema_instruction}\n\n"
        f"INPUT SECTION DATA:\n{json.dumps(sec_payload, ensure_ascii=False, indent=2)}"
    )


def _extract_json_object(raw_text: str) -> Dict[str, Any]:
    """Robustly parse JSON returned by Gemini even if wrapped in code fences."""
    cleaned = raw_text.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.I)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        start = cleaned.find("{")
        end = cleaned.rfind("}")
        if start != -1 and end != -1 and end > start:
            return json.loads(cleaned[start:end + 1])
        raise


def _call_gemini_json(
    prompt: str,
    api_key: str,
    model: str,
    timeout_sec: int,
    max_retries: int = 3,
) -> Dict[str, Any]:
    """Invoke Google AI Studio Gemini REST API with exponential backoff on 429/5xx."""
    url = GEMINI_ENDPOINT_TMPL.format(model=model)
    headers = {
        "Content-Type": "application/json",
        "x-goog-api-key": api_key,
    }
    body = {
        "system_instruction": {"parts": [{"text": SYSTEM_PROMPT}]},
        "contents": [{"role": "user", "parts": [{"text": prompt}]}],
        "generationConfig": {
            "temperature": 0.15,
            "responseMimeType": "application/json",
        },
    }

    last_err: Optional[Exception] = None
    for attempt in range(max_retries):
        try:
            resp = requests.post(url, headers=headers, json=body, timeout=timeout_sec)
            if resp.status_code == 200:
                payload = resp.json()
                candidates = payload.get("candidates", [])
                if not candidates:
                    raise ValueError(f"Empty Gemini candidates response: {payload}")
                parts = candidates[0].get("content", {}).get("parts", [])
                text = "".join(p.get("text", "") for p in parts)
                return _extract_json_object(text)

            if resp.status_code in (429, 500, 502, 503, 504):
                wait_s = min(30.0, (2 ** attempt) * 3.0)
                time.sleep(wait_s)
                last_err = RuntimeError(f"HTTP {resp.status_code}: {resp.text[:250]}")
                continue

            raise RuntimeError(f"Gemini API error HTTP {resp.status_code}: {resp.text[:300]}")
        except requests.RequestException as exc:
            last_err = exc
            time.sleep(min(20.0, (2 ** attempt) * 2.0))

    raise RuntimeError(f"Gemini API failed after {max_retries} retries: {last_err}")


def _normalize_bucket(raw: Any, fallback: str) -> str:
    if not isinstance(raw, str):
        return fallback
    s = raw.strip()
    if s in VALID_BUCKETS:
        return s
    low = s.lower()
    if "slop" in low:
        return BUCKET_SLOP
    if "proper" in low or "non-slop" in low or "assisted" in low:
        return BUCKET_PROPER
    if "human" in low:
        return BUCKET_HUMAN
    return fallback


def _safe_float(val: Any, fallback: float, lo: float = 0.0, hi: float = 100.0) -> float:
    try:
        return round(max(lo, min(hi, float(val))), 1)
    except (TypeError, ValueError):
        return fallback


def _safe_int(val: Any, fallback: int, lo: int = 1, hi: int = 5) -> int:
    try:
        return max(lo, min(hi, int(round(float(val)))))
    except (TypeError, ValueError):
        return fallback


def run_hybrid_audit(
    scan_data: Dict[str, Any],
    rules: Dict[str, Any],
    project_root: Path,
    verbose: bool = True,
) -> Dict[str, Any]:
    """
    Execute Stage 2 Hybrid Audit (Deterministic Stage 1 + Gemini 2.5 Flash Stage 2).
    Automatically falls back to Stage 2A Offline if GEMINI_API_KEY is missing or
    per-section if any API request errors.
    """
    # Always compute Stage 2A deterministic baseline first
    offline_audit = build_offline_audit(scan_data, rules)
    cfg = get_gemini_config(project_root)

    if not cfg["api_key"]:
        if verbose:
            print("[ProseLens] No GEMINI_API_KEY found in .env/environment -> running in 100% Offline Mode.")
        return offline_audit

    min_interval = 60.0 / float(cfg["max_rpm"])
    last_call_ts = 0.0
    llm_success_sections = 0

    offline_secs_by_id = {s["section_id"]: s for s in offline_audit["sections"]}
    offline_paras_by_id = {p["para_id"]: p for p in offline_audit["paragraphs"]}

    merged_sections: List[Dict[str, Any]] = []
    merged_paragraphs: List[Dict[str, Any]] = []

    for scan_sec in scan_data["sections"]:
        sid = scan_sec["section_id"]
        base_sec = dict(offline_secs_by_id[sid])
        base_sec_paras = [dict(offline_paras_by_id[p["para_id"]]) for p in scan_sec["paragraphs"]]

        # Pace requests to stay safely inside AI Studio free-tier RPM
        elapsed = time.monotonic() - last_call_ts
        if last_call_ts > 0 and elapsed < min_interval:
            time.sleep(min_interval - elapsed)

        prompt = _build_section_prompt(scan_sec, base_sec, base_sec_paras)
        try:
            if verbose:
                print(f"[ProseLens] Hybrid Stage 2 ({cfg['model']}): auditing {sid} — {scan_sec['heading'][:50]}...")
            last_call_ts = time.monotonic()
            result = _call_gemini_json(
                prompt=prompt,
                api_key=cfg["api_key"],
                model=cfg["model"],
                timeout_sec=cfg["timeout_sec"],
            )

            # Blend section scores gently with Stage 1 mathematical anchor (70% LLM + 30% Stage 1)
            llm_sec_risk = _safe_float(result.get("section_risk_score"), base_sec["risk_score"])
            blended_risk = round(0.70 * llm_sec_risk + 0.30 * base_sec["risk_score"], 1)

            base_sec["bucket"] = _normalize_bucket(result.get("section_bucket"), base_sec["bucket"])
            base_sec["risk_score"] = blended_risk
            base_sec["predictability_score"] = _safe_int(
                result.get("section_predictability_score"), base_sec["predictability_score"]
            )
            base_sec["substance_score"] = _safe_int(
                result.get("section_substance_score"), base_sec["substance_score"]
            )
            if isinstance(result.get("section_rationale"), str) and result["section_rationale"].strip():
                base_sec["evidence_rationale"] = result["section_rationale"].strip()
            base_sec["source"] = f"hybrid:{cfg['model']}"

            # Merge paragraph-level outputs
            llm_p_map = {
                str(item.get("para_id", "")).strip(): item
                for item in result.get("paragraphs", [])
                if isinstance(item, dict)
            }
            for bp in base_sec_paras:
                lp = llm_p_map.get(bp["para_id"])
                if lp:
                    bp["bucket"] = _normalize_bucket(lp.get("bucket"), bp["bucket"])
                    llm_p_risk = _safe_float(lp.get("risk_score"), bp["risk_score"])
                    bp["risk_score"] = round(0.70 * llm_p_risk + 0.30 * bp["risk_score"], 1)
                    bp["predictability_score"] = _safe_int(
                        lp.get("predictability_score"), bp["predictability_score"]
                    )
                    bp["substance_score"] = _safe_int(
                        lp.get("substance_score"), bp["substance_score"]
                    )
                    if isinstance(lp.get("diagnosis"), str) and lp["diagnosis"].strip():
                        bp["diagnosis"] = lp["diagnosis"].strip()
                    if isinstance(lp.get("suggested_fix_or_rewrite"), str) and lp["suggested_fix_or_rewrite"].strip():
                        bp["suggested_fix_or_rewrite"] = lp["suggested_fix_or_rewrite"].strip()
                    bp["author_decision"] = "Pending" if bp["bucket"] != BUCKET_HUMAN else "Keep"
                    bp["source"] = f"hybrid:{cfg['model']}"

            llm_success_sections += 1
        except Exception as exc:
            if verbose:
                print(f"[ProseLens] Warning: Hybrid call failed on {sid} ({exc}). Using deterministic fallback.")

        merged_sections.append(base_sec)
        merged_paragraphs.extend(base_sec_paras)

    if llm_success_sections == 0:
        final_mode = "offline_fallback"
        final_model = f"{cfg['model']} (unavailable -> offline fallback)"
    elif llm_success_sections < len(scan_data["sections"]):
        final_mode = "hybrid_partial"
        final_model = f"{cfg['model']} ({llm_success_sections}/{len(scan_data['sections'])} sections)"
    else:
        final_mode = "hybrid"
        final_model = cfg["model"]

    return finalize_audit_summary(
        scan_data=scan_data,
        rules=rules,
        section_audits=merged_sections,
        paragraph_audits=merged_paragraphs,
        mode=final_mode,
        model_used=final_model,
    )
