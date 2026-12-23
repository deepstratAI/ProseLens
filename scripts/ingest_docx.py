#!/usr/bin/env python3
"""
ProseLens — Stage 0: Direct .docx Ingestion Module.

Reads Microsoft Word (.docx) manuscripts directly in memory via python-docx
without lossy Markdown conversion, preserving exact Heading hierarchy (H1-H4),
paragraph coordinates, list/bullet metadata, and native bold-lead bullet runs
while cleanly separating Word tables from prose scoring.
"""

from __future__ import annotations

import hashlib
import re
from pathlib import Path
from typing import Any, Dict, List, Optional

from docx import Document

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

HEADING_STYLE_RE = re.compile(r"^(?:heading|toc\s*heading)\s*([1-6])$", re.I)
BOLD_LEAD_TEXT_RE = re.compile(r"^[A-Z0-9][^\n:]{1,55}:\s+\S")


def compute_sha256(file_path: Path) -> str:
    """Compute SHA-256 hex digest of a file for audit reproducibility."""
    h = hashlib.sha256()
    with file_path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _get_paragraph_style(p_elem) -> str:
    pPr = p_elem.find(f"{W_NS}pPr")
    if pPr is None:
        return ""
    pStyle = pPr.find(f"{W_NS}pStyle")
    if pStyle is None:
        return ""
    return pStyle.attrib.get(f"{W_NS}val", "")


def _get_outline_level(p_elem) -> Optional[int]:
    pPr = p_elem.find(f"{W_NS}pPr")
    if pPr is None:
        return None
    outline = pPr.find(f"{W_NS}outlineLvl")
    if outline is None:
        return None
    val = outline.attrib.get(f"{W_NS}val")
    if val is not None and val.isdigit():
        lvl = int(val) + 1  # Word outlineLvl is 0-indexed
        if 1 <= lvl <= 6:
            return lvl
    return None


def _is_list_paragraph(p_elem, style_name: str) -> bool:
    if "list" in style_name.lower() or "bullet" in style_name.lower():
        return True
    pPr = p_elem.find(f"{W_NS}pPr")
    if pPr is not None and pPr.find(f"{W_NS}numPr") is not None:
        return True
    return False


def _is_run_bold(r_elem) -> bool:
    rPr = r_elem.find(f"{W_NS}rPr")
    if rPr is None:
        return False
    b = rPr.find(f"{W_NS}b")
    if b is None:
        return False
    val = b.attrib.get(f"{W_NS}val", "true").lower()
    return val not in ("0", "false", "off")


def _extract_element_text(elem) -> str:
    """Extract text strictly from Word leaf <w:t> / <w:tab> / <w:br> nodes (avoids python-docx 1.1+ itertext tripling)."""
    parts: List[str] = []
    for node in elem.iter():
        tag = node.tag.split("}")[-1]
        if tag == "t" and node.text:
            parts.append(node.text)
        elif tag in ("tab", "br", "cr"):
            parts.append(" ")
    return "".join(parts)


def _detect_bold_lead(p_elem, text: str, is_list: bool) -> bool:
    """Detect '**Bold Lead:** explanation' structure from native Word runs or text."""
    if not is_list:
        return False
    runs = p_elem.findall(f"{W_NS}r")
    first_nonempty_bold = False
    bold_prefix = []
    for r in runs:
        r_text = _extract_element_text(r)
        if not r_text.strip():
            continue
        if _is_run_bold(r):
            first_nonempty_bold = True
            bold_prefix.append(r_text)
        else:
            break
    if first_nonempty_bold:
        prefix = "".join(bold_prefix).strip()
        # Bold phrase followed by colon or em-dash, and followed by non-bold body text
        if len(prefix) <= 65 and len(text) > len(prefix) + 12:
            if prefix.endswith((":", "—", "-", "–")) or text[len(prefix):].lstrip().startswith((":", "—", "–")):
                return True
    # Fallback heuristic for Markdown-pasted bullets inside Word
    clean = re.sub(r"^[\u2022\-\*]\s+", "", text.strip())
    return bool(BOLD_LEAD_TEXT_RE.match(clean)) and len(clean.split()) >= 8


def _detect_heading_level(p_elem, style_name: str, text: str) -> Optional[int]:
    norm_style = style_name.replace("_", " ").strip()
    m = HEADING_STYLE_RE.match(norm_style)
    if m:
        return min(int(m.group(1)), 4)
    # Also handle Word's compact style IDs like "Heading1", "Heading2"
    m2 = re.match(r"^Heading([1-6])$", style_name, re.I)
    if m2:
        return min(int(m2.group(1)), 4)
    if style_name.lower() == "title":
        return 1
    if style_name.lower() == "subtitle":
        return 2
    outline = _get_outline_level(p_elem)
    if outline is not None and outline <= 4:
        return outline
    # Standalone short fully-bold paragraph acting as a heading (fallback for unstyled docs)
    words = text.split()
    if 2 <= len(words) <= 12 and len(text) <= 85 and not text.endswith((".", "?", "!", ";", ",")):
        runs = [r for r in p_elem.findall(f"{W_NS}r") if _extract_element_text(r).strip()]
        if runs and all(_is_run_bold(r) for r in runs) and not _is_list_paragraph(p_elem, style_name):
            return 2
    return None


def parse_docx(docx_path: Path) -> Dict[str, Any]:
    """
    Parse a .docx file into a structured document dictionary:
      {
        "document_name": str,
        "source_path": str,
        "sha256": str,
        "title": str,
        "table_count": int,
        "total_paragraphs": int,
        "total_words": int,
        "sections": [
          {
            "section_id": "S01",
            "heading": str,
            "heading_level": int,
            "paragraphs": [
              {
                "para_id": "S01-P01",
                "doc_para_index": int,
                "text": str,
                "word_count": int,
                "is_list_item": bool,
                "is_bold_lead_bullet": bool,
              }
            ]
          }
        ]
      }
    """
    docx_path = Path(docx_path)
    if not docx_path.exists():
        raise FileNotFoundError(f"Input .docx file not found: {docx_path}")

    doc = Document(str(docx_path))
    sha256 = compute_sha256(docx_path)

    doc_title = docx_path.stem.replace("_", " ").replace("-", " ").strip()
    table_count = 0
    doc_para_idx = 0

    sections: List[Dict[str, Any]] = []
    current_section: Optional[Dict[str, Any]] = None

    def start_section(heading: str, level: int) -> Dict[str, Any]:
        sec_num = len(sections) + 1
        sec = {
            "section_id": f"S{sec_num:02d}",
            "heading": heading.strip(),
            "heading_level": level,
            "paragraphs": [],
        }
        sections.append(sec)
        return sec

    for block in doc.element.body:
        tag = block.tag.split("}")[-1]
        if tag == "tbl":
            table_count += 1
            continue
        if tag != "p":
            continue

        raw_text = _extract_element_text(block)
        text = " ".join(raw_text.split()).strip()
        if not text:
            continue

        # Ignore horizontal rule divider lines
        if len(text) >= 3 and set(text) <= {"-", "=", "_", "*", "—"}:
            continue

        style_name = _get_paragraph_style(block)
        heading_lvl = _detect_heading_level(block, style_name, text)

        if heading_lvl is not None:
            if heading_lvl == 1 and doc_para_idx == 0 and not sections:
                doc_title = text
                continue
            if current_section is not None and not current_section["paragraphs"]:
                current_section["heading"] = text
                current_section["heading_level"] = heading_lvl
            else:
                current_section = start_section(text, heading_lvl)
            continue

        if current_section is None:
            current_section = start_section("Opening / Introduction", 1)

        doc_para_idx += 1
        is_list = _is_list_paragraph(block, style_name)
        is_bold_lead = _detect_bold_lead(block, text, is_list)
        word_count = len(re.findall(r"[A-Za-z0-9']+", text))
        p_num = len(current_section["paragraphs"]) + 1

        current_section["paragraphs"].append({
            "para_id": f"{current_section['section_id']}-P{p_num:02d}",
            "doc_para_index": doc_para_idx,
            "text": text,
            "word_count": word_count,
            "is_list_item": is_list,
            "is_bold_lead_bullet": is_bold_lead,
        })

    # Drop any trailing empty sections (e.g., heading at the very end with no body)
    sections = [s for s in sections if s["paragraphs"]]
    # Re-index section_id / para_id cleanly if any empty section was pruned
    for s_idx, sec in enumerate(sections, 1):
        sec["section_id"] = f"S{s_idx:02d}"
        for p_idx, p in enumerate(sec["paragraphs"], 1):
            p["para_id"] = f"{sec['section_id']}-P{p_idx:02d}"

    total_paragraphs = sum(len(s["paragraphs"]) for s in sections)
    total_words = sum(p["word_count"] for s in sections for p in s["paragraphs"])

    return {
        "document_name": docx_path.name,
        "source_path": str(docx_path),
        "sha256": sha256,
        "title": doc_title,
        "table_count": table_count,
        "total_paragraphs": total_paragraphs,
        "total_words": total_words,
        "sections": sections,
    }
