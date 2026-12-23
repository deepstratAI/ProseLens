#!/usr/bin/env python3
"""
ProseLens — Stage 2A: Deterministic Offline 3-Bucket Scoring & Prescription Engine.

Converts Stage 1 stylometric scan data into a complete, fully populated `audit.json`
with ZERO external API calls or model weights:
  - 3-Bucket classification: "Human Written", "AI-Written Proper", "AI-Written Slop"
  - 5-Dimension normalized risk breakdown (0-100)
  - Predictability (1-5) and Substance proxy (1-5)
  - Auditable quantitative rationale and deterministic fix prescriptions

Also serves as the statistical baseline & automatic fallback for Hybrid Mode.
"""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any, Dict, List, Tuple

BUCKET_HUMAN = "Human Written"
BUCKET_PROPER = "AI-Written Proper"
BUCKET_SLOP = "AI-Written Slop"


def _clamp(val: float, lo: float = 0.0, hi: float = 100.0) -> float:
    return max(lo, min(hi, val))


def _compute_dimension_scores(
    metrics: Dict[str, Any],
    rule_counts: Dict[str, int],
    rules_by_id: Dict[str, Dict[str, Any]],
    thresholds: Dict[str, Any],
    word_count: int,
) -> Dict[str, float]:
    """Compute 0-100 normalized risk sub-scores across 5 orthogonal dimensions."""
    wc = max(1, word_count)

    lexical_pts = 0.0
    syntactic_pts = 0.0
    structural_pts = 0.0

    for rid, cnt in rule_counts.items():
        rule = rules_by_id.get(rid)
        if not rule or cnt <= 0:
            continue
        cat = rule["category"]
        w = float(rule["weight"])
        if rid == "P-01":
            # Score em-dash excess above cap_per_1k
            em_per_1k = metrics.get("em_dash_per_1k", 0.0)
            em_cap = float(rule.get("cap_per_1k", 4.0))
            if em_per_1k > em_cap:
                structural_pts += ((em_per_1k - em_cap) / max(1.0, em_cap)) * 35.0
            continue

        density = (cnt / wc) * 1000.0
        weighted_density = density * w

        if cat in ("Adverbs & Intensifiers", "Verbs & Metaphors", "Abstract Fluff"):
            lexical_pts += weighted_density
        elif cat == "Syntactic Crutches":
            if rid in ("S-06",):
                structural_pts += weighted_density * 2.5
            else:
                syntactic_pts += weighted_density
        elif cat == "Punctuation & Rhythm":
            if rid in ("P-03", "P-04"):
                structural_pts += weighted_density * 3.0
            else:
                syntactic_pts += weighted_density

    # Normalize densities to 0-100 curves
    lexical_score = _clamp(lexical_pts * 2.6)
    syntactic_score = _clamp(syntactic_pts * 2.8)
    structural_score = _clamp(structural_pts)

    # Cadence flatness (burstiness CV, adjacent delta, paragraph uniformity, readability variance)
    cadence = 0.0
    cv = metrics.get("burstiness_cv", 0.0)
    sent_cnt = metrics.get("sentence_count", 0)
    cv_flat = float(thresholds.get("burstiness_cv_flat", 0.36))
    cv_border = float(thresholds.get("burstiness_cv_borderline", 0.44))

    if sent_cnt >= 3:
        if cv < cv_flat:
            cadence += _clamp(((cv_flat - cv) / cv_flat) * 65.0 + 30.0, 30.0, 75.0)
        elif cv < cv_border:
            cadence += ((cv_border - cv) / max(0.01, cv_border - cv_flat)) * 30.0

        adj_delta = metrics.get("adjacent_len_delta", 0.0)
        if adj_delta < 5.5:
            cadence += _clamp((5.5 - adj_delta) * 7.5, 0.0, 25.0)

    para_cv = metrics.get("para_len_cv")
    para_flat = float(thresholds.get("para_cv_flat", 0.28))
    if para_cv is not None and para_cv < para_flat:
        cadence += _clamp(((para_flat - para_cv) / para_flat) * 30.0, 0.0, 25.0)

    fk_sd = metrics.get("fk_grade_sd")
    if fk_sd is not None and fk_sd < 1.3:
        cadence += _clamp((1.3 - fk_sd) * 14.0, 0.0, 18.0)

    opener_div = metrics.get("opener_diversity", 1.0)
    if opener_div < 0.65 and sent_cnt >= 4:
        cadence += (0.65 - opener_div) * 30.0

    cadence_score = _clamp(cadence)

    # Predictability proxy (compression ratio + MATTR + trigram repetition)
    pred = 0.0
    comp = metrics.get("compression_ratio", 0.55)
    comp_thresh = float(thresholds.get("compression_ratio_high", 0.44))
    # For prose >= ~80 words, lower zlib compression ratio => more repetitive/predictable
    if wc >= 80:
        if comp < comp_thresh:
            pred += _clamp(((comp_thresh - comp) / 0.14) * 60.0 + 20.0, 20.0, 70.0)
        elif comp < comp_thresh + 0.06:
            pred += ((comp_thresh + 0.06 - comp) / 0.06) * 20.0

    mattr = metrics.get("mattr", 0.78)
    mattr_low = float(thresholds.get("mattr_low", 0.68))
    if wc >= 50 and mattr < mattr_low:
        pred += _clamp(((mattr_low - mattr) / 0.16) * 45.0, 0.0, 40.0)

    tri = metrics.get("trigram_repeat_per_100w", 0.0)
    if tri > 1.5:
        pred += _clamp((tri - 1.5) * 12.0, 0.0, 25.0)

    pred_score = _clamp(pred)

    return {
        "lexical_slop": round(lexical_score, 1),
        "syntactic_crutches": round(syntactic_score, 1),
        "cadence_flatness": round(cadence_score, 1),
        "predictability_proxy": round(pred_score, 1),
        "structural_tells": round(structural_score, 1),
    }


def _weighted_composite(dims: Dict[str, float], weights: Dict[str, Any]) -> float:
    total_w = sum(float(weights.get(k, 0)) for k in dims) or 100.0
    base = sum(dims[k] * float(weights.get(k, 0)) for k in dims) / total_w
    polish_axis = 0.65 * dims["cadence_flatness"] + 0.35 * dims["predictability_proxy"]
    # Ensure clean-but-robotic prose ("AI-Written Proper") lands in the amber 28-48 band
    if polish_axis >= 35.0:
        base = max(base, min(48.0, 0.62 * polish_axis))
    return round(_clamp(base), 1)


def _classify_section(
    risk_score: float,
    dims: Dict[str, float],
    slop_density: float,
    thresholds: Dict[str, Any],
) -> str:
    slop_min = float(thresholds.get("slop_risk_min", 52.0))
    proper_min = float(thresholds.get("proper_risk_min", 26.0))
    slop_hard = float(thresholds.get("slop_density_hard_trigger", 38.0))

    polish_axis = 0.65 * dims["cadence_flatness"] + 0.35 * dims["predictability_proxy"]
    slop_axis = 0.50 * dims["lexical_slop"] + 0.50 * dims["syntactic_crutches"]

    if risk_score >= slop_min or slop_density >= slop_hard or (dims["lexical_slop"] >= 60 and dims["syntactic_crutches"] >= 50):
        return BUCKET_SLOP
    if risk_score >= proper_min or polish_axis >= 35.0 or slop_axis >= 32.0:
        return BUCKET_PROPER
    return BUCKET_HUMAN


def _score_paragraph(
    para: Dict[str, Any],
    sec_dims: Dict[str, float],
    sec_bucket: str,
    rules_by_id: Dict[str, Dict[str, Any]],
    thresholds: Dict[str, Any],
) -> Dict[str, Any]:
    """Deterministically score and classify a single paragraph."""
    wc = max(1, para["word_count"])
    hits = para.get("hits", [])
    metrics = para["metrics"]
    w_pts = float(para.get("weighted_slop_points", 0.0))
    density = float(para.get("slop_density_per_1k", 0.0))

    # Direct slop signal from matched rules in this paragraph
    slop_signal = _clamp(w_pts * 9.5 + min(density * 0.45, 35.0))

    # Local cadence / smoothness signal
    local_polish = 0.0
    if metrics["sentence_count"] >= 3 and metrics["burstiness_cv"] < float(thresholds.get("burstiness_cv_flat", 0.36)):
        local_polish += 30.0
    elif metrics["sentence_count"] >= 3 and metrics["burstiness_cv"] < float(thresholds.get("burstiness_cv_borderline", 0.44)):
        local_polish += 16.0
    if metrics["sentence_count"] >= 3 and metrics["adjacent_len_delta"] < 5.0:
        local_polish += 15.0
    if metrics["long_sentences_count"] >= 1:
        local_polish += 8.0
    # Blend small section-level cadence context (since paragraph uniformity is a section property)
    sec_cadence_ctx = 0.35 * sec_dims["cadence_flatness"] + 0.20 * sec_dims["predictability_proxy"]

    if hits:
        risk = round(_clamp(0.72 * slop_signal + 0.18 * local_polish + 0.10 * sec_cadence_ctx), 1)
    else:
        risk = round(_clamp(0.55 * local_polish + 0.45 * sec_cadence_ctx), 1)

    # Determine 3-bucket label
    has_high_sev = any(h["severity"] == "High" for h in hits)
    if (w_pts >= 6.0) or (len(hits) >= 2 and has_high_sev) or (risk >= 52.0 and hits):
        bucket = BUCKET_SLOP
    elif risk >= 26.0 or (len(hits) >= 1 and w_pts >= 2.5) or (sec_bucket == BUCKET_PROPER and local_polish >= 15.0):
        bucket = BUCKET_PROPER
    else:
        bucket = BUCKET_HUMAN

    # 1-5 scales
    pred_1_5 = int(round(_clamp(1.0 + (risk / 25.0), 1.0, 5.0)))
    # Offline substance proxy: higher when concrete (low buzzwords/fluff, high vocab richness)
    fluff_pts = sum(h["weight"] * h["count"] for h in hits if h["category"] in ("Abstract Fluff", "Adverbs & Intensifiers"))
    sub_base = 4.2 - (fluff_pts * 0.22) - (0.6 if bucket == BUCKET_SLOP else 0.0)
    if metrics["mattr"] >= 0.76 and wc >= 35:
        sub_base += 0.4
    substance_1_5 = int(round(_clamp(sub_base, 1.0, 5.0)))

    matched_tags = [f"{h['rule_id']} ({h['name'].split('(')[0].strip()} x{h['count']})" for h in hits]
    matched_str = "; ".join(matched_tags) if matched_tags else "None"

    # Build deterministic diagnosis & actionable fix prescription
    diag_parts = []
    fix_parts = []
    if hits:
        for h in hits[:3]:
            ex = ", ".join(f"'{e}'" for e in h["examples"][:2])
            diag_parts.append(f"{h['rule_id']}: {ex}")
            if h["prescription"] not in fix_parts:
                fix_parts.append(h["prescription"])
    if metrics["sentence_count"] >= 3 and metrics["burstiness_cv"] < float(thresholds.get("burstiness_cv_flat", 0.36)):
        diag_parts.append(f"Flat sentence rhythm (CV={metrics['burstiness_cv']:.2f})")
        fix_parts.append("Vary sentence length—pair a crisp 6–10 word sentence next to a longer analytical line.")
    if metrics["long_sentences_count"] >= 1:
        diag_parts.append(f"{metrics['long_sentences_count']} sentence(s) >35 words")
        fix_parts.append("Split sentences over 35 words into two tighter statements.")

    if not diag_parts:
        if bucket == BUCKET_PROPER:
            diagnosis = "Clean prose, but section-level cadence/uniformity shows mild synthetic polish."
            prescription = "Optional light humanizing pass: vary opening rhythm or add one concrete example."
        else:
            diagnosis = "Natural cadence and clean lexical profile; no AI-slop triggers."
            prescription = "Keep as-is."
    else:
        diagnosis = " | ".join(diag_parts)
        prescription = " ".join(fix_parts[:3])

    return {
        "para_id": para["para_id"],
        "doc_para_index": para["doc_para_index"],
        "section_id": para["section_id"],
        "section_heading": para["section_heading"],
        "word_count": para["word_count"],
        "bucket": bucket,
        "risk_score": risk,
        "predictability_score": pred_1_5,
        "substance_score": substance_1_5,
        "matched_rules": matched_str,
        "hit_count": sum(h["count"] for h in hits),
        "excerpt": para["text"],
        "diagnosis": diagnosis,
        "suggested_fix_or_rewrite": prescription,
        "author_decision": "Pending" if bucket != BUCKET_HUMAN else "Keep",
        "source": "offline_deterministic",
    }


def _overall_verdict(risk_index: float, pct_slop: float, pct_proper: float) -> str:
    if pct_slop >= 35.0 or risk_index >= 58.0:
        return "Heavy AI-Slop — Major Rewrite Required"
    if pct_slop >= 15.0 or risk_index >= 40.0:
        return "Moderate AI-Slop — Targeted Editing Needed"
    if pct_proper >= 35.0 or risk_index >= 24.0:
        return "Mostly Clean — Light Rhythm Polish Recommended"
    return "Human-Grade — Publish-Ready"


def build_offline_audit(scan_data: Dict[str, Any], rules: Dict[str, Any]) -> Dict[str, Any]:
    """Produce a complete Stage 2 `audit.json` deterministically without any LLM call."""
    thresholds = rules.get("thresholds", {})
    weights = rules.get("dimension_weights", {})
    rules_by_id = {p["id"]: p for p in rules.get("patterns", [])}

    section_audits: List[Dict[str, Any]] = []
    paragraph_audits: List[Dict[str, Any]] = []

    for sec in scan_data["sections"]:
        m = sec["metrics"]
        dims = _compute_dimension_scores(
            metrics=m,
            rule_counts=sec["rule_counts"],
            rules_by_id=rules_by_id,
            thresholds=thresholds,
            word_count=m["word_count"],
        )
        risk = _weighted_composite(dims, weights)
        bucket = _classify_section(risk, dims, sec["slop_density_per_1k"], thresholds)

        pred_1_5 = int(round(_clamp(1.0 + (risk / 25.0), 1.0, 5.0)))
        fluff_dim = 0.6 * dims["lexical_slop"] + 0.4 * dims["predictability_proxy"]
        sub_1_5 = int(round(_clamp(4.8 - (fluff_dim / 28.0), 1.0, 5.0)))

        # Score each paragraph in this section
        sec_para_results = []
        for p in sec["paragraphs"]:
            p_res = _score_paragraph(p, dims, bucket, rules_by_id, thresholds)
            sec_para_results.append(p_res)
            paragraph_audits.append(p_res)

        # Build concise section evidence rationale
        top_rules = sorted(sec["rule_counts"].items(), key=lambda kv: -kv[1])[:4]
        top_str = ", ".join(f"{rid}x{cnt}" for rid, cnt in top_rules) if top_rules else "None"

        notes = []
        if sec["slop_density_per_1k"] >= float(thresholds.get("slop_density_hard_trigger", 12.0)):
            notes.append(f"High slop density ({sec['slop_density_per_1k']:.1f}/1k words)")
        elif sec["slop_density_per_1k"] > 0:
            notes.append(f"Slop density {sec['slop_density_per_1k']:.1f}/1k")
        if m["sentence_count"] >= 3 and m["burstiness_cv"] < float(thresholds.get("burstiness_cv_flat", 0.36)):
            notes.append(f"Flat sentence rhythm (CV={m['burstiness_cv']:.2f})")
        if m["para_len_cv"] is not None and m["para_len_cv"] < float(thresholds.get("para_cv_flat", 0.28)):
            notes.append(f"Uniform paragraph blocks (Para CV={m['para_len_cv']:.2f})")
        if m["word_count"] >= 80 and m["compression_ratio"] < float(thresholds.get("compression_ratio_high", 0.44)):
            notes.append(f"High predictability compression ({m['compression_ratio']:.3f})")
        if not notes:
            notes.append("Varied cadence, rich vocabulary, and minimal template crutches.")

        section_audits.append({
            "section_id": sec["section_id"],
            "heading": sec["heading"],
            "heading_level": sec["heading_level"],
            "word_count": m["word_count"],
            "paragraph_count": sec["paragraph_count"],
            "bucket": bucket,
            "risk_score": risk,
            "predictability_score": pred_1_5,
            "substance_score": sub_1_5,
            "burstiness_cv": m["burstiness_cv"],
            "para_len_cv": m["para_len_cv"],
            "mattr": m["mattr"],
            "compression_ratio": m["compression_ratio"],
            "em_dash_per_1k": m["em_dash_per_1k"],
            "long_sentences_count": m["long_sentences_count"],
            "slop_density_per_1k": sec["slop_density_per_1k"],
            "dimension_scores": dims,
            "top_triggers": top_str,
            "evidence_rationale": " | ".join(notes),
            "source": "offline_deterministic",
        })

    return finalize_audit_summary(
        scan_data=scan_data,
        rules=rules,
        section_audits=section_audits,
        paragraph_audits=paragraph_audits,
        mode="offline",
        model_used="None (Deterministic Stylometry)",
    )


def finalize_audit_summary(
    scan_data: Dict[str, Any],
    rules: Dict[str, Any],
    section_audits: List[Dict[str, Any]],
    paragraph_audits: List[Dict[str, Any]],
    mode: str,
    model_used: str,
) -> Dict[str, Any]:
    """Aggregate word-weighted 3-bucket percentages, overall risk index, and metadata."""
    total_w = sum(p["word_count"] for p in paragraph_audits) or 1
    w_human = sum(p["word_count"] for p in paragraph_audits if p["bucket"] == BUCKET_HUMAN)
    w_proper = sum(p["word_count"] for p in paragraph_audits if p["bucket"] == BUCKET_PROPER)
    w_slop = sum(p["word_count"] for p in paragraph_audits if p["bucket"] == BUCKET_SLOP)

    pct_human = round((w_human / total_w) * 100.0, 1)
    pct_proper = round((w_proper / total_w) * 100.0, 1)
    # Ensure percentages sum cleanly to 100.0
    pct_slop = round(max(0.0, 100.0 - pct_human - pct_proper), 1)

    overall_risk = round(
        sum(s["risk_score"] * s["word_count"] for s in section_audits)
        / max(1, sum(s["word_count"] for s in section_audits)),
        1,
    )

    # Word-weighted document-level 5-dimension averages
    dim_keys = ["lexical_slop", "syntactic_crutches", "cadence_flatness", "predictability_proxy", "structural_tells"]
    sec_w_total = max(1, sum(s["word_count"] for s in section_audits))
    doc_dims = {
        k: round(
            sum(s["dimension_scores"][k] * s["word_count"] for s in section_audits) / sec_w_total,
            1,
        )
        for k in dim_keys
    }

    breaches = sum(1 for c in scan_data["concordance"] if c["status"] != "PASS")
    verdict = _overall_verdict(overall_risk, pct_slop, pct_proper)

    return {
        "schema_version": "1.0.0",
        "generated_at_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "mode": mode,
        "model_used": model_used,
        "ruleset_version": scan_data["ruleset_version"],
        "ruleset_name": scan_data["ruleset_name"],
        "document_summary": {
            "document_name": scan_data["document"]["document_name"],
            "title": scan_data["document"]["title"],
            "sha256": scan_data["document"]["sha256"],
            "total_words": scan_data["document"]["total_words"],
            "total_sections": scan_data["document"]["total_sections"],
            "total_paragraphs": scan_data["document"]["total_paragraphs"],
            "table_count_excluded": scan_data["document"]["table_count"],
            "overall_risk_index": overall_risk,
            "overall_verdict": verdict,
            "pct_human_written": pct_human,
            "pct_ai_written_proper": pct_proper,
            "pct_ai_written_slop": pct_slop,
            "rule_breaches_count": breaches,
            "flagged_paragraphs_count": sum(1 for p in paragraph_audits if p["bucket"] != BUCKET_HUMAN),
            "slop_paragraphs_count": sum(1 for p in paragraph_audits if p["bucket"] == BUCKET_SLOP),
            "dimension_scores": doc_dims,
            "document_metrics": scan_data["document"]["metrics"],
        },
        "sections": section_audits,
        "paragraphs": paragraph_audits,
        "concordance": scan_data["concordance"],
        "config_snapshot": {
            "thresholds": rules.get("thresholds", {}),
            "dimension_weights": rules.get("dimension_weights", {}),
        },
    }
