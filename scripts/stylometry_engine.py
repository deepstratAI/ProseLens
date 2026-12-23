#!/usr/bin/env python3
"""
ProseLens — Stage 1: Deterministic Stylometric & AI-Slop Forensics Engine.

100% local, zero-model Python analyzer. Evaluates:
  - 22 universal AI-slop patterns from rules/universal_slop_rules.yaml
    (normalized to density per 1,000 words)
  - Abbreviation-safe sentence segmentation
  - Multi-scale cadence & burstiness (sentence-length CV, adjacent length delta,
    paragraph-length CV, opener diversity, Flesch-Kincaid readability variance)
  - Length-invariant lexical diversity (MATTR, hapax legomena ratio, 3-gram repetition)
  - Information-theoretic predictability proxy (fixed-window zlib compression ratio
    and Shannon word entropy)
"""

from __future__ import annotations

import math
import re
import zlib
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Dict, List, Tuple

import yaml

# Common English abbreviations protected before sentence splitting
ABBREVIATIONS = {
    "mr", "mrs", "ms", "dr", "prof", "sr", "jr", "st", "vs", "etc", "fig",
    "no", "nos", "inc", "ltd", "corp", "co", "dept", "est", "approx",
    "jan", "feb", "mar", "apr", "jun", "jul", "aug", "sep", "sept", "oct",
    "nov", "dec", "vol", "rev", "ed", "al", "eg", "ie", "cf", "p", "pp",
}

ABBR_RE = re.compile(
    r"\b(" + "|".join(sorted(ABBREVIATIONS, key=len, reverse=True)) + r")\.",
    re.I,
)
INITIALISM_RE = re.compile(r"\b(?:[A-Z]\.){2,}")
DECIMAL_RE = re.compile(r"(\d)\.(\d)")
SENT_BOUNDARY_RE = re.compile(r"(?<=[.!?])(?:[\"'\u201d\u2019)\]]*)\s+(?=[A-Z0-9\"'\u201c\u2018(\[])")

WORD_RE = re.compile(r"[A-Za-z]+(?:['’-][A-Za-z]+)*")
VOWEL_GROUP_RE = re.compile(r"[aeiouy]+", re.I)

NEGATIVE_OPENER_RE = re.compile(
    r"^(?:(?:most|many|some|the|this|that|these|those|we|they|people|companies|writers|leaders|governments|markets|systems|it)\s+){0,3}"
    r"(?:do\s+not|does\s+not|did\s+not|is\s+not|are\s+not|was\s+not|were\s+not|"
    r"cannot|can't|won't|don't|doesn't|didn't|isn't|aren't|never|no\s+longer|not\s+every|not\s+all)\b",
    re.I,
)

FORTUNE_COOKIE_RE = re.compile(
    r"^[^.;!?\n]{4,55}[;—–]\s*[^.;!?\n]{4,55}[.!]$"
)


def load_rules(rules_path: Path) -> Dict[str, Any]:
    """Load and compile YAML ruleset."""
    with Path(rules_path).open("r", encoding="utf-8") as f:
        rules = yaml.safe_load(f)

    compiled_patterns = []
    for pat in rules.get("patterns", []):
        entry = dict(pat)
        mtype = pat.get("match_type")
        if mtype == "word_list":
            terms = [re.escape(t.strip()) for t in pat.get("terms", []) if t.strip()]
            entry["_regexes"] = [re.compile(r"\b(?:" + "|".join(terms) + r")\b", re.I)] if terms else []
        elif mtype == "phrase_list":
            terms = [re.escape(t.strip()) for t in pat.get("terms", []) if t.strip()]
            entry["_regexes"] = [re.compile(r"\b(?:" + "|".join(terms) + r")\b", re.I)] if terms else []
        elif mtype == "regex_list":
            entry["_regexes"] = [re.compile(rx, re.I) for rx in pat.get("patterns", [])]
        else:
            entry["_regexes"] = []
        compiled_patterns.append(entry)

    rules["_compiled_patterns"] = compiled_patterns
    return rules


def split_sentences(text: str) -> List[str]:
    """Abbreviation-safe English sentence splitter."""
    if not text.strip():
        return []
    sentinel = "\uE000"
    protected = DECIMAL_RE.sub(rf"\1{sentinel}\2", text)
    protected = INITIALISM_RE.sub(lambda m: m.group(0).replace(".", sentinel), protected)
    protected = ABBR_RE.sub(lambda m: m.group(1) + sentinel, protected)
    # Also protect e.g. / i.e. explicitly
    protected = re.sub(r"\b([ei])\.([eg])\.", rf"\1{sentinel}\2{sentinel}", protected, flags=re.I)

    raw_sents = SENT_BOUNDARY_RE.split(protected.strip())
    sentences = []
    for s in raw_sents:
        restored = s.replace(sentinel, ".").strip()
        if restored and len(WORD_RE.findall(restored)) >= 2:
            sentences.append(restored)
    return sentences


def _count_syllables(word: str) -> int:
    w = re.sub(r"[^a-z]", "", word.lower())
    if not w:
        return 0
    if len(w) <= 3:
        return 1
    w = re.sub(r"(?:[^laeiouy]es|ed|[^laeiouy]e)$", "", w)
    w = re.sub(r"^y", "", w)
    groups = VOWEL_GROUP_RE.findall(w)
    return max(1, len(groups))


def flesch_kincaid_grade(words: List[str], sentences: List[str]) -> float:
    """Compute Flesch-Kincaid Grade Level for prose readability tracking."""
    if not words or not sentences:
        return 0.0
    syllables = sum(_count_syllables(w) for w in words)
    wps = len(words) / len(sentences)
    spw = syllables / len(words)
    grade = 0.39 * wps + 11.8 * spw - 15.59
    return round(max(0.0, grade), 2)


def compute_mattr(words: List[str], window: int = 50) -> float:
    """Moving-Average Type-Token Ratio (length-invariant lexical diversity)."""
    n = len(words)
    if n == 0:
        return 0.0
    if n <= window:
        return round(len(set(words)) / n, 4)
    counts = Counter(words[:window])
    unique = len(counts)
    total_ttr = unique / window
    steps = n - window
    for i in range(steps):
        out_w = words[i]
        in_w = words[i + window]
        counts[out_w] -= 1
        if counts[out_w] == 0:
            del counts[out_w]
            unique -= 1
        if counts[in_w] == 0:
            unique += 1
        counts[in_w] += 1
        total_ttr += unique / window
    return round(total_ttr / (steps + 1), 4)


def compute_shannon_entropy(words: List[str]) -> float:
    """Shannon entropy (bits) of the token distribution."""
    n = len(words)
    if n == 0:
        return 0.0
    counts = Counter(words)
    ent = -sum((c / n) * math.log2(c / n) for c in counts.values())
    return round(ent, 3)


def compute_compression_ratio(text: str, window_chars: int = 600) -> float:
    """
    Fixed-window zlib compression ratio (information-theoretic predictability proxy).
    Lower values indicate tighter compression -> higher syntactic/lexical predictability.
    Using fixed 600-char windows eliminates document-length bias.
    """
    norm = " ".join(text.lower().split())
    if len(norm) < 120:
        raw = norm.encode("utf-8")
        return round(len(zlib.compress(raw, level=9)) / max(1, len(raw)), 4)

    if len(norm) <= window_chars:
        raw = norm.encode("utf-8")
        return round(len(zlib.compress(raw, level=9)) / len(raw), 4)

    step = window_chars // 2
    ratios = []
    for start in range(0, len(norm) - window_chars + 1, step):
        chunk = norm[start:start + window_chars].encode("utf-8")
        ratios.append(len(zlib.compress(chunk, level=9)) / len(chunk))
    return round(sum(ratios) / len(ratios), 4) if ratios else 0.0


def compute_trigram_repeat_rate(words: List[str]) -> float:
    """Repeated 3-gram phrases per 100 words."""
    if len(words) < 6:
        return 0.0
    trigrams = [tuple(words[i:i + 3]) for i in range(len(words) - 2)]
    counts = Counter(trigrams)
    repeated = sum(c - 1 for c in counts.values() if c > 1)
    return round((repeated / len(words)) * 100.0, 2)


def _match_patterns_on_paragraph(
    para: Dict[str, Any],
    compiled_patterns: List[Dict[str, Any]],
    is_section_closer: bool,
    in_bold_lead_stack: bool,
) -> List[Dict[str, Any]]:
    """Run all 22 universal rules against a single paragraph and return structured hits."""
    text = para["text"]
    sentences = split_sentences(text)
    words = WORD_RE.findall(text.lower())
    wc = len(words)
    hits: List[Dict[str, Any]] = []

    for rule in compiled_patterns:
        rid = rule["id"]
        mtype = rule["match_type"]

        if mtype in ("word_list", "phrase_list", "regex_list"):
            matched_snippets: List[str] = []
            for rx in rule["_regexes"]:
                for m in rx.finditer(text):
                    snip = m.group(0).strip()
                    if snip:
                        matched_snippets.append(snip)
            if matched_snippets:
                hits.append({
                    "rule_id": rid,
                    "category": rule["category"],
                    "name": rule["name"],
                    "severity": rule["severity"],
                    "weight": float(rule["weight"]),
                    "count": len(matched_snippets),
                    "examples": list(dict.fromkeys(matched_snippets))[:5],
                    "prescription": rule["prescription"],
                })

        elif mtype == "structural":
            skey = rule.get("structural_key")

            if skey == "staccato_mic_drop":
                if not para["is_list_item"] and len(sentences) == 1 and 2 <= wc <= 8:
                    hits.append({
                        "rule_id": rid,
                        "category": rule["category"],
                        "name": rule["name"],
                        "severity": rule["severity"],
                        "weight": float(rule["weight"]),
                        "count": 1,
                        "examples": [text[:80]],
                        "prescription": rule["prescription"],
                    })

            elif skey == "negative_first_openers":
                if not para["is_list_item"] and wc >= 10 and NEGATIVE_OPENER_RE.search(text):
                    first_words = " ".join(text.split()[:9])
                    hits.append({
                        "rule_id": rid,
                        "category": rule["category"],
                        "name": rule["name"],
                        "severity": rule["severity"],
                        "weight": float(rule["weight"]),
                        "count": 1,
                        "examples": [first_words + "..."],
                        "prescription": rule["prescription"],
                    })

            elif skey == "em_dash_overuse":
                em_count = text.count("—") + len(re.findall(r"\s--\s", text))
                multi_em_sents = [s for s in sentences if (s.count("—") + len(re.findall(r"\s--\s", s))) >= 2]
                if em_count > 0:
                    # Flag paragraph if >=2 em-dashes in one sentence or >=3 in one paragraph;
                    # still record raw count for document/section per-1k density tracking
                    flagged_count = len(multi_em_sents) if multi_em_sents else (1 if em_count >= 3 else 0)
                    hits.append({
                        "rule_id": rid,
                        "category": rule["category"],
                        "name": rule["name"],
                        "severity": rule["severity"],
                        "weight": float(rule["weight"]),
                        "count": em_count,
                        "para_flag_count": flagged_count,
                        "examples": [f"{em_count} em-dash(es)" + (f" ({len(multi_em_sents)} multi-dash sentence)" if multi_em_sents else "")],
                        "prescription": rule["prescription"],
                    })

            elif skey == "bold_lead_bullet_stacks":
                if in_bold_lead_stack:
                    hits.append({
                        "rule_id": rid,
                        "category": rule["category"],
                        "name": rule["name"],
                        "severity": rule["severity"],
                        "weight": float(rule["weight"]),
                        "count": 1,
                        "examples": [text[:70] + ("..." if len(text) > 70 else "")],
                        "prescription": rule["prescription"],
                    })

            elif skey == "fortune_cookie_closers":
                if is_section_closer and sentences:
                    last_s = sentences[-1].strip()
                    last_wc = len(WORD_RE.findall(last_s))
                    if 4 <= last_wc <= 16 and FORTUNE_COOKIE_RE.match(last_s):
                        hits.append({
                            "rule_id": rid,
                            "category": rule["category"],
                            "name": rule["name"],
                            "severity": rule["severity"],
                            "weight": float(rule["weight"]),
                            "count": 1,
                            "examples": [last_s],
                            "prescription": rule["prescription"],
                        })

    return hits


def _compute_text_stats(
    paragraphs: List[Dict[str, Any]],
    long_sent_threshold: int = 35,
) -> Dict[str, Any]:
    """Compute multi-scale stylometric features across a list of paragraphs."""
    full_text = " ".join(p["text"] for p in paragraphs)
    words = WORD_RE.findall(full_text.lower())
    word_count = len(words)
    sentences = []
    para_grades = []
    prose_para_lens = []
    openers = []

    for p in paragraphs:
        p_sents = split_sentences(p["text"])
        sentences.extend(p_sents)
        p_words = WORD_RE.findall(p["text"].lower())
        if p_words:
            openers.append(p_words[0])
        if not p["is_list_item"] and len(p_words) >= 12:
            prose_para_lens.append(len(p_words))
            if p_sents:
                para_grades.append(flesch_kincaid_grade(p_words, p_sents))

    sent_lens = [len(WORD_RE.findall(s)) for s in sentences]
    if len(sent_lens) >= 2:
        mean_sl = sum(sent_lens) / len(sent_lens)
        sd_sl = math.sqrt(sum((x - mean_sl) ** 2 for x in sent_lens) / len(sent_lens))
        burstiness_cv = round(sd_sl / mean_sl, 3) if mean_sl > 0 else 0.0
        adj_deltas = [abs(sent_lens[i] - sent_lens[i - 1]) for i in range(1, len(sent_lens))]
        adj_delta_mean = round(sum(adj_deltas) / len(adj_deltas), 2)
    else:
        mean_sl = float(sent_lens[0]) if sent_lens else 0.0
        sd_sl = 0.0
        burstiness_cv = 0.0
        adj_delta_mean = 0.0

    if len(prose_para_lens) >= 2:
        mean_pl = sum(prose_para_lens) / len(prose_para_lens)
        sd_pl = math.sqrt(sum((x - mean_pl) ** 2 for x in prose_para_lens) / len(prose_para_lens))
        para_len_cv = round(sd_pl / mean_pl, 3) if mean_pl > 0 else 0.0
    else:
        para_len_cv = None

    if len(para_grades) >= 2:
        mean_g = sum(para_grades) / len(para_grades)
        fk_grade_sd = round(math.sqrt(sum((x - mean_g) ** 2 for x in para_grades) / len(para_grades)), 2)
    else:
        fk_grade_sd = None

    fk_grade = flesch_kincaid_grade(words, sentences)
    mattr = compute_mattr(words, window=50)
    counts = Counter(words)
    hapax_ratio = round(sum(1 for c in counts.values() if c == 1) / max(1, len(counts)), 3)
    trigram_repeat = compute_trigram_repeat_rate(words)
    comp_ratio = compute_compression_ratio(full_text)
    entropy = compute_shannon_entropy(words)
    opener_div = round(len(set(openers)) / max(1, len(openers)), 3) if openers else 1.0

    em_dash_count = full_text.count("—") + len(re.findall(r"\s--\s", full_text))
    em_dash_per_1k = round((em_dash_count / max(1, word_count)) * 1000.0, 2)

    long_sents = [s for s in sentences if len(WORD_RE.findall(s)) > long_sent_threshold]

    return {
        "word_count": word_count,
        "sentence_count": len(sentences),
        "avg_sentence_len": round(mean_sl, 1),
        "sentence_len_sd": round(sd_sl, 1),
        "burstiness_cv": burstiness_cv,
        "adjacent_len_delta": adj_delta_mean,
        "para_len_cv": para_len_cv,
        "fk_grade": fk_grade,
        "fk_grade_sd": fk_grade_sd,
        "mattr": mattr,
        "hapax_ratio": hapax_ratio,
        "trigram_repeat_per_100w": trigram_repeat,
        "compression_ratio": comp_ratio,
        "word_entropy": entropy,
        "opener_diversity": opener_div,
        "em_dash_count": em_dash_count,
        "em_dash_per_1k": em_dash_per_1k,
        "long_sentences_count": len(long_sents),
        "long_sentence_examples": [s[:160] + ("..." if len(s) > 160 else "") for s in long_sents[:4]],
    }


def _find_bold_lead_stack_indices(paragraphs: List[Dict[str, Any]]) -> set:
    """Identify indices belonging to a stack of >=3 consecutive bold-lead bullets."""
    flagged = set()
    run: List[int] = []
    for idx, p in enumerate(paragraphs):
        if p.get("is_bold_lead_bullet"):
            run.append(idx)
        else:
            if len(run) >= 3:
                flagged.update(run)
            run = []
    if len(run) >= 3:
        flagged.update(run)
    return flagged


def scan_document(parsed_doc: Dict[str, Any], rules: Dict[str, Any]) -> Dict[str, Any]:
    """
    Execute Stage 1 deterministic stylometric & slop scan across an ingested document.
    Returns the complete `scan.json` structure.
    """
    compiled = rules["_compiled_patterns"]
    long_thresh = int(rules.get("thresholds", {}).get("long_sentence_words", 35))

    concordance_map: Dict[str, Dict[str, Any]] = {}
    for rule in compiled:
        concordance_map[rule["id"]] = {
            "rule_id": rule["id"],
            "category": rule["category"],
            "name": rule["name"],
            "severity": rule["severity"],
            "weight": float(rule["weight"]),
            "cap_per_1k": float(rule.get("cap_per_1k", 1.0)),
            "actual_count": 0,
            "examples": [],
            "locations": [],
            "prescription": rule["prescription"],
        }

    all_paragraphs: List[Dict[str, Any]] = []
    scanned_sections: List[Dict[str, Any]] = []

    for sec in parsed_doc["sections"]:
        paras = sec["paragraphs"]
        all_paragraphs.extend(paras)
        stack_indices = _find_bold_lead_stack_indices(paras)
        sec_stats = _compute_text_stats(paras, long_sent_threshold=long_thresh)

        scanned_paras = []
        sec_rule_counts: Dict[str, int] = defaultdict(int)
        sec_weighted_hits = 0.0

        for idx, p in enumerate(paras):
            is_closer = (idx == len(paras) - 1) and not p["is_list_item"]
            in_stack = idx in stack_indices
            p_hits = _match_patterns_on_paragraph(p, compiled, is_closer, in_stack)
            p_stats = _compute_text_stats([p], long_sent_threshold=long_thresh)

            # Calculate weighted slop score for this paragraph
            p_weighted = 0.0
            for h in p_hits:
                rid = h["rule_id"]
                cnt = h["count"]
                # For P-01 (em-dash), only add paragraph penalty if flagged (>=2/sent or >=3/para)
                effective_cnt = h.get("para_flag_count", cnt) if rid == "P-01" else cnt
                p_weighted += effective_cnt * h["weight"]
                sec_rule_counts[rid] += cnt

                # Update document-wide concordance
                c_entry = concordance_map[rid]
                c_entry["actual_count"] += cnt
                for ex in h["examples"]:
                    if ex not in c_entry["examples"] and len(c_entry["examples"]) < 8:
                        c_entry["examples"].append(ex)
                if p["para_id"] not in c_entry["locations"]:
                    c_entry["locations"].append(p["para_id"])

            sec_weighted_hits += p_weighted

            # Filter out benign 1-em-dash non-flags from paragraph hit tags
            display_hits = [
                h for h in p_hits
                if not (h["rule_id"] == "P-01" and h.get("para_flag_count", 0) == 0)
            ]

            scanned_paras.append({
                "para_id": p["para_id"],
                "doc_para_index": p["doc_para_index"],
                "section_id": sec["section_id"],
                "section_heading": sec["heading"],
                "text": p["text"],
                "word_count": p_stats["word_count"],
                "is_list_item": p["is_list_item"],
                "is_bold_lead_bullet": p["is_bold_lead_bullet"],
                "metrics": p_stats,
                "hits": display_hits,
                "weighted_slop_points": round(p_weighted, 2),
                "slop_density_per_1k": round((p_weighted / max(1, p_stats["word_count"])) * 1000.0, 2),
            })

        # Add section-level em-dash density penalty if section exceeds cap_per_1k
        sec_wc = max(1, sec_stats["word_count"])
        em_cap = concordance_map.get("P-01", {}).get("cap_per_1k", 4.0)
        if sec_stats["em_dash_per_1k"] > em_cap:
            excess_dashes = sec_stats["em_dash_count"] - (em_cap * sec_wc / 1000.0)
            sec_weighted_hits += max(0.0, excess_dashes) * 2.5

        sec_slop_density = round((sec_weighted_hits / sec_wc) * 1000.0, 2)

        scanned_sections.append({
            "section_id": sec["section_id"],
            "heading": sec["heading"],
            "heading_level": sec["heading_level"],
            "paragraph_count": len(paras),
            "metrics": sec_stats,
            "rule_counts": dict(sec_rule_counts),
            "weighted_slop_points": round(sec_weighted_hits, 2),
            "slop_density_per_1k": sec_slop_density,
            "paragraphs": scanned_paras,
        })

    doc_stats = _compute_text_stats(all_paragraphs, long_sent_threshold=long_thresh)
    doc_wc = max(1, doc_stats["word_count"])

    # Finalize concordance densities and pass/fail badges
    concordance_list = []
    for rid, c in concordance_map.items():
        density = round((c["actual_count"] / doc_wc) * 1000.0, 2)
        cap = c["cap_per_1k"]
        if cap == 0.0 and c["actual_count"] > 0:
            status = "ZERO TOLERANCE BREACH"
        elif density > cap and c["actual_count"] > 0:
            status = "OVER CAP"
        else:
            status = "PASS"
        concordance_list.append({
            "rule_id": c["rule_id"],
            "category": c["category"],
            "name": c["name"],
            "severity": c["severity"],
            "weight": c["weight"],
            "actual_count": c["actual_count"],
            "per_1k_density": density,
            "max_cap_per_1k": cap,
            "status": status,
            "examples": c["examples"],
            "locations": c["locations"][:15],
            "prescription": c["prescription"],
        })

    return {
        "schema_version": "1.0.0",
        "ruleset_version": rules.get("ruleset_version", "1.0.0"),
        "ruleset_name": rules.get("ruleset_name", "ProseLens Universal"),
        "document": {
            "document_name": parsed_doc["document_name"],
            "source_path": parsed_doc["source_path"],
            "sha256": parsed_doc["sha256"],
            "title": parsed_doc["title"],
            "table_count": parsed_doc["table_count"],
            "total_sections": len(scanned_sections),
            "total_paragraphs": parsed_doc["total_paragraphs"],
            "total_words": doc_stats["word_count"],
            "metrics": doc_stats,
        },
        "sections": scanned_sections,
        "concordance": concordance_list,
    }
