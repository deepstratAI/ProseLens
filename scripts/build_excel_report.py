#!/usr/bin/env python3
"""
ProseLens — Stage 3: Visual + Granular Excel Dashboard Generator.

Builds a polished, 5-tab .xlsx workbook from `audit.json`:
  1. 1_Executive_Dashboard   — KPI cards, live formula 3-bucket table, 5-dimension
                               profile, and 3 native Excel charts (zero overlap)
  2. 2_Section_Scorecard     — Section-level metrics + conditional-format heatmap
  3. 3_Paragraph_Forensics   — Granular paragraph queue with excerpts, diagnosis,
                               rewrites/prescriptions, and Author_Decision dropdown
  4. 4_Signal_Concordance    — All 22 rules with counts, per-1k density, caps & badges
  5. 5_Methodology_&_Config  — Full audit metadata, SHA-256 hash, weights & thresholds
"""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any, Dict, List

from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from scripts import __version__
from scripts.scoring_engine import BUCKET_HUMAN, BUCKET_PROPER, BUCKET_SLOP

# --- Palette Constants ---
NAVY_HEX = "1B365D"
SLATE_HEX = "2C5282"
ICE_HEX = "F4F7FA"
WHITE_HEX = "FFFFFF"
BORDER_HEX = "D5DDE5"
DARK_TEXT_HEX = "1E293B"
MUTED_TEXT_HEX = "475569"

FILL_NAVY = PatternFill("solid", fgColor=NAVY_HEX)
FILL_SLATE = PatternFill("solid", fgColor=SLATE_HEX)
FILL_ICE = PatternFill("solid", fgColor=ICE_HEX)
FILL_WHITE = PatternFill("solid", fgColor=WHITE_HEX)

FILL_HUMAN = PatternFill("solid", fgColor="D4EFDF")
FONT_HUMAN = Font(name="Calibri", size=10, bold=True, color="145A32")

FILL_PROPER = PatternFill("solid", fgColor="FCF3CF")
FONT_PROPER = Font(name="Calibri", size=10, bold=True, color="7D6608")

FILL_SLOP = PatternFill("solid", fgColor="FADBD8")
FONT_SLOP = Font(name="Calibri", size=10, bold=True, color="78281F")

FONT_TITLE = Font(name="Calibri", size=15, bold=True, color=WHITE_HEX)
FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="DCE6F1")
FONT_SEC_HDR = Font(name="Calibri", size=11, bold=True, color=NAVY_HEX)
FONT_TBL_HDR = Font(name="Calibri", size=10, bold=True, color=WHITE_HEX)
FONT_BODY = Font(name="Calibri", size=10, color=DARK_TEXT_HEX)
FONT_BODY_BOLD = Font(name="Calibri", size=10, bold=True, color=DARK_TEXT_HEX)
FONT_KPI_LABEL = Font(name="Calibri", size=9, bold=True, color=MUTED_TEXT_HEX)
FONT_KPI_VAL = Font(name="Calibri", size=16, bold=True, color=NAVY_HEX)

THIN_SIDE = Side(style="thin", color=BORDER_HEX)
MED_NAVY = Side(style="medium", color=NAVY_HEX)
BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_CARD = Border(left=THIN_SIDE, right=THIN_SIDE, top=MED_NAVY, bottom=THIN_SIDE)


def _estimate_row_height(texts: List[str], widths: List[float], min_h: float = 20.0, max_h: float = 165.0) -> float:
    """Estimate generous row height so wrapped prose excerpts never clip."""
    max_lines = 1
    for txt, w in zip(texts, widths):
        if not txt:
            continue
        s = str(txt)
        eff_chars = max(10, int(w * 0.92))
        lines = 0
        for part in s.splitlines() or [""]:
            lines += max(1, math.ceil(len(part) / eff_chars))
        if lines > max_lines:
            max_lines = lines
    return min(max_h, max(min_h, max_lines * 14.5 + 8.0))


def _style_bucket_cell(cell, bucket: str) -> None:
    if bucket == BUCKET_HUMAN:
        cell.fill = FILL_HUMAN
        cell.font = FONT_HUMAN
    elif bucket == BUCKET_PROPER:
        cell.fill = FILL_PROPER
        cell.font = FONT_PROPER
    elif bucket == BUCKET_SLOP:
        cell.fill = FILL_SLOP
        cell.font = FONT_SLOP
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _configure_print(ws, landscape: bool = True) -> None:
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _add_risk_color_scale(ws, cell_range: str) -> None:
    rule = ColorScaleRule(
        start_type="num", start_value=0, start_color="D4EFDF",
        mid_type="num", mid_value=40, mid_color="FCF3CF",
        end_type="num", end_value=80, end_color="FADBD8",
    )
    ws.conditional_formatting.add(cell_range, rule)


def _build_dashboard_tab(wb: Workbook, audit: Dict[str, Any]) -> None:
    ws = wb.active
    ws.title = "1_Executive_Dashboard"
    ws.views.sheetView[0].showGridLines = False
    _configure_print(ws, landscape=True)
    ws.page_setup.fitToHeight = 1  # Keep the entire visual dashboard on 1 crisp landscape page

    summary = audit["document_summary"]
    dims = summary["dimension_scores"]
    weights = audit["config_snapshot"]["dimension_weights"]
    sec_count = len(audit["sections"])
    para_count = len(audit["paragraphs"])

    # Set clean 12-column dashboard grid (A..L)
    col_widths = [18, 13, 13, 13, 19, 3, 22, 11, 10, 12, 14, 28]
    for idx, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    # --- Banner (Rows 1-2) ---
    ws.merge_cells("A1:L1")
    ws["A1"] = f"PROSELENS — AI-SLOP & STYLOMETRIC FORENSICS REPORT"
    ws["A1"].font = FONT_TITLE
    ws["A1"].fill = FILL_NAVY
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:L2")
    ws["A2"] = (
        f"Document: {summary['document_name']}   |   Mode: {audit['mode'].upper()}   |   "
        f"Model: {audit['model_used']}   |   Generated: {audit['generated_at_utc']}"
    )
    ws["A2"].font = FONT_SUBTITLE
    ws["A2"].fill = FILL_SLATE
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 10

    # --- KPI Strip (Rows 4-5) ---
    risk_idx = summary["overall_risk_index"]
    risk_fill = FILL_SLOP if risk_idx >= 52 else (FILL_PROPER if risk_idx >= 26 else FILL_HUMAN)
    risk_font_color = "78281F" if risk_idx >= 52 else ("7D6608" if risk_idx >= 26 else "145A32")

    kpis = [
        ("A", "B", "OVERALL RISK INDEX", f"{risk_idx:.1f} / 100", risk_fill, risk_font_color),
        ("C", "D", "HUMAN WRITTEN", f"{summary['pct_human_written']:.1f}%", FILL_HUMAN, "145A32"),
        ("E", "E", "AI-WRITTEN PROPER", f"{summary['pct_ai_written_proper']:.1f}%", FILL_PROPER, "7D6608"),
        ("G", "H", "AI-WRITTEN SLOP", f"{summary['pct_ai_written_slop']:.1f}%", FILL_SLOP, "78281F"),
        ("I", "J", "DOCUMENT SCOPE", f"{summary['total_words']:,} w / {sec_count} sec", FILL_ICE, NAVY_HEX),
        ("K", "L", "RULE BREACHES", f"{summary['rule_breaches_count']} / {len(audit['concordance'])} rules", FILL_ICE, NAVY_HEX),
    ]
    ws.row_dimensions[4].height = 18
    ws.row_dimensions[5].height = 28

    for c_start, c_end, label, val, fill, val_color in kpis:
        if c_start != c_end:
            ws.merge_cells(f"{c_start}4:{c_end}4")
            ws.merge_cells(f"{c_start}5:{c_end}5")
        lbl_cell = ws[f"{c_start}4"]
        lbl_cell.value = label
        lbl_cell.font = FONT_KPI_LABEL
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center")
        lbl_cell.fill = FILL_ICE

        val_cell = ws[f"{c_start}5"]
        val_cell.value = val
        val_cell.font = Font(name="Calibri", size=14, bold=True, color=val_color)
        val_cell.alignment = Alignment(horizontal="center", vertical="center")
        val_cell.fill = fill

        for col_i in range(ws[f"{c_start}4"].column, ws[f"{c_end}4"].column + 1):
            ws.cell(4, col_i).border = BORDER_CARD
            ws.cell(5, col_i).border = BORDER_CELL

    ws.row_dimensions[6].height = 8

    # --- Verdict Bar (Row 7) ---
    ws.merge_cells("A7:L7")
    ws["A7"] = (
        f"OVERALL VERDICT:  {summary['overall_verdict']}   "
        f"(Flagged Paragraphs: {summary['flagged_paragraphs_count']} of {para_count} | "
        f"High-Slop Paragraphs: {summary['slop_paragraphs_count']})"
    )
    ws["A7"].font = Font(name="Calibri", size=11, bold=True, color=risk_font_color)
    ws["A7"].fill = risk_fill
    ws["A7"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col_i in range(1, 13):
        ws.cell(7, col_i).border = BORDER_CELL
    ws.row_dimensions[7].height = 24
    ws.row_dimensions[8].height = 10

    # --- Table A (Left, A9:E14): 3-Bucket Composition (Live Formulas!) ---
    ws.merge_cells("A9:E9")
    ws["A9"] = "3-Bucket Authorship & Craft Breakdown (Word-Weighted)"
    ws["A9"].font = FONT_SEC_HDR
    ws.row_dimensions[9].height = 20

    bucket_headers = ["Bucket", "Paragraphs", "Words", "Word Share", "Editorial Action"]
    for idx, h in enumerate(bucket_headers, 1):
        c = ws.cell(10, idx, h)
        c.fill = FILL_NAVY
        c.font = FONT_TBL_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER_CELL
    ws.row_dimensions[10].height = 22

    last_p_row = max(2, para_count + 1)
    bucket_rows = [
        (BUCKET_HUMAN, "Keep as-is"),
        (BUCKET_PROPER, "Light rhythm polish"),
        (BUCKET_SLOP, "Mandatory rewrite"),
    ]
    for offset, (bname, action) in enumerate(bucket_rows):
        r = 11 + offset
        ws.row_dimensions[r].height = 21
        c1 = ws.cell(r, 1, bname)
        _style_bucket_cell(c1, bname)

        c2 = ws.cell(r, 2, f"=COUNTIF('3_Paragraph_Forensics'!$D$2:$D${last_p_row}, A{r})")
        c3 = ws.cell(r, 3, f"=SUMIF('3_Paragraph_Forensics'!$D$2:$D${last_p_row}, A{r}, '3_Paragraph_Forensics'!$C$2:$C${last_p_row})")
        c4 = ws.cell(r, 4, f"=IF($C$14=0, 0, C{r}/$C$14)")
        c5 = ws.cell(r, 5, action)

        c2.number_format = "#,##0"
        c3.number_format = "#,##0"
        c4.number_format = "0.0%"
        for c in (c2, c3, c4):
            c.font = FONT_BODY
            c.alignment = Alignment(horizontal="right", vertical="center")
        c5.font = FONT_BODY
        c5.alignment = Alignment(horizontal="left", vertical="center")
        for col_i in range(1, 6):
            ws.cell(r, col_i).border = BORDER_CELL

    # Total Row (Row 14)
    ws.row_dimensions[14].height = 22
    ws.cell(14, 1, "Total Document").font = FONT_BODY_BOLD
    ws.cell(14, 2, "=SUM(B11:B13)").number_format = "#,##0"
    ws.cell(14, 3, "=SUM(C11:C13)").number_format = "#,##0"
    ws.cell(14, 4, "=SUM(D11:D13)").number_format = "0.0%"
    ws.cell(14, 5, f"Tables excluded: {summary['table_count_excluded']}")
    for col_i in range(1, 6):
        cell = ws.cell(14, col_i)
        cell.fill = FILL_ICE
        cell.font = FONT_BODY_BOLD
        cell.border = BORDER_CELL
        if col_i in (2, 3, 4):
            cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cell.alignment = Alignment(horizontal="left", vertical="center")

    # --- Table B (Right, G9:L15): 5-Dimension Risk Profile ---
    ws.merge_cells("G9:L9")
    ws["G9"] = "5-Dimension Stylometric Risk Profile (0–100 Scale)"
    ws["G9"].font = FONT_SEC_HDR

    dim_headers = ["Dimension", "Score", "Weight", "Weighted", "Signal Status", "What It Measures"]
    for idx, h in enumerate(dim_headers, 7):
        c = ws.cell(10, idx, h)
        c.fill = FILL_NAVY
        c.font = FONT_TBL_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER_CELL

    dim_meta = [
        ("lexical_slop", "Lexical Slop", "Banned verbs, fillers, buzzwords"),
        ("syntactic_crutches", "Syntactic Crutches", "Antithesis, participle tails, triads"),
        ("cadence_flatness", "Cadence Flatness", "Burstiness CV, paragraph uniformity"),
        ("predictability_proxy", "Predictability Proxy", "Compression ratio, MATTR, repeats"),
        ("structural_tells", "Structural Tells", "Em-dash spikes, bold bullet stacks"),
    ]
    for offset, (key, label, desc) in enumerate(dim_meta):
        r = 11 + offset
        ws.row_dimensions[r].height = 21
        val = float(dims.get(key, 0.0))
        wt = float(weights.get(key, 20.0)) / 100.0
        status = "High" if val >= 55 else ("Moderate" if val >= 28 else "Clean")

        ws.cell(r, 7, label).font = FONT_BODY_BOLD
        c_sc = ws.cell(r, 8, val)
        c_sc.number_format = "0.0"
        c_wt = ws.cell(r, 9, wt)
        c_wt.number_format = "0%"
        c_wd = ws.cell(r, 10, f"=H{r}*I{r}")
        c_wd.number_format = "0.0"
        c_st = ws.cell(r, 11, status)
        c_ds = ws.cell(r, 12, desc)

        for col_i in (8, 9, 10):
            ws.cell(r, col_i).font = FONT_BODY
            ws.cell(r, col_i).alignment = Alignment(horizontal="right", vertical="center")
        c_st.alignment = Alignment(horizontal="center", vertical="center")
        if status == "High":
            c_st.fill, c_st.font = FILL_SLOP, FONT_SLOP
        elif status == "Moderate":
            c_st.fill, c_st.font = FILL_PROPER, FONT_PROPER
        else:
            c_st.fill, c_st.font = FILL_HUMAN, FONT_HUMAN
        c_ds.font = Font(name="Calibri", size=9, color=MUTED_TEXT_HEX)
        c_ds.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        for col_i in range(7, 13):
            ws.cell(r, col_i).border = BORDER_CELL

    ws.row_dimensions[16].height = 10

    # --- Chart 1 (A17): 3-Bucket Word Share Pie Chart ---
    pie = PieChart()
    pie.title = "3-Bucket Word Share (%)"
    pie.style = 10
    pie_labels = Reference(ws, min_col=1, min_row=11, max_row=13)
    pie_data = Reference(ws, min_col=3, min_row=10, max_row=13)
    pie.add_data(pie_data, titles_from_data=True)
    pie.set_categories(pie_labels)
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.dataLabels.showVal = False
    pie.dataLabels.showCatName = False
    pie.dataLabels.showSerName = False
    pie.dataLabels.showLegendKey = False
    pie.legend.position = "b"
    pie.width = 14.5
    pie.height = 7.6

    slice_colors = ["27AE60", "F39C12", "E74C3C"]
    if pie.series:
        for i, hex_c in enumerate(slice_colors):
            pt = DataPoint(idx=i)
            pt.graphicalProperties.solidFill = hex_c
            pie.series[0].data_points.append(pt)
    ws.add_chart(pie, "A17")

    # --- Chart 2 (G17): 5-Dimension Risk Profile Horizontal Bar Chart ---
    dim_bar = BarChart()
    dim_bar.type = "bar"
    dim_bar.style = 10
    dim_bar.title = "5-Dimension Stylometric Risk Profile (0–100)"
    dim_bar.y_axis.title = None
    dim_bar.x_axis.title = "Risk Score"
    dim_bar.x_axis.scaling.min = 0
    dim_bar.x_axis.scaling.max = 100
    dim_bar.legend = None
    d_cats = Reference(ws, min_col=7, min_row=11, max_row=15)
    d_vals = Reference(ws, min_col=8, min_row=10, max_row=15)
    dim_bar.add_data(d_vals, titles_from_data=True)
    dim_bar.set_categories(d_cats)
    dim_bar.dataLabels = DataLabelList()
    dim_bar.dataLabels.showVal = True
    dim_bar.dataLabels.showCatName = False
    dim_bar.dataLabels.showSerName = False
    dim_bar.dataLabels.showLegendKey = False
    if dim_bar.series:
        dim_bar.series[0].graphicalProperties.solidFill = SLATE_HEX
    dim_bar.width = 18.5
    dim_bar.height = 7.6
    ws.add_chart(dim_bar, "G17")

    # --- Chart 3 (A33): Section-by-Section Risk Timeline ---
    if sec_count >= 1:
        ws_sec = wb["2_Section_Scorecard"]
        sec_chart = BarChart()
        sec_chart.type = "col"
        sec_chart.style = 10
        sec_chart.title = "Section-by-Section AI-Slop Risk Timeline (0–100)"
        sec_chart.y_axis.title = "Risk Score"
        sec_chart.x_axis.title = "Document Section"
        sec_chart.y_axis.scaling.min = 0
        sec_chart.y_axis.scaling.max = 100
        sec_chart.legend = None

        s_cats = Reference(ws_sec, min_col=1, min_row=2, max_row=sec_count + 1)
        s_vals = Reference(ws_sec, min_col=6, min_row=1, max_row=sec_count + 1)
        sec_chart.add_data(s_vals, titles_from_data=True)
        sec_chart.set_categories(s_cats)
        sec_chart.dataLabels = DataLabelList()
        sec_chart.dataLabels.showVal = True
        sec_chart.dataLabels.showCatName = False
        sec_chart.dataLabels.showSerName = False
        sec_chart.dataLabels.showLegendKey = False

        if sec_chart.series:
            for idx, sec in enumerate(audit["sections"]):
                pt = DataPoint(idx=idx)
                b = sec["bucket"]
                pt.graphicalProperties.solidFill = (
                    "E74C3C" if b == BUCKET_SLOP else ("F39C12" if b == BUCKET_PROPER else "27AE60")
                )
                sec_chart.series[0].data_points.append(pt)

        sec_chart.width = 34.0
        sec_chart.height = 7.8
        ws.add_chart(sec_chart, "A33")


def _build_section_scorecard_tab(wb: Workbook, audit: Dict[str, Any]) -> None:
    ws = wb.create_sheet("2_Section_Scorecard")
    _configure_print(ws, landscape=True)

    headers = [
        "Section_ID", "Section_Heading", "Words", "Paras", "Bucket",
        "Risk_Score", "Pred (1-5)", "Sub (1-5)", "Burstiness_CV",
        "Para_Len_CV", "MATTR", "Compression", "EmDash/1k",
        "Long_Sents", "Slop_Density/1k", "Top_Triggers", "Evidence_Rationale",
    ]
    col_widths = [11, 28, 8, 7, 17, 11, 10, 10, 13, 12, 9, 12, 11, 11, 15, 22, 44]

    ws.append(headers)
    ws.row_dimensions[1].height = 28
    for idx, cell in enumerate(ws[1], 1):
        cell.fill = FILL_NAVY
        cell.font = FONT_TBL_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_CELL
        ws.column_dimensions[get_column_letter(idx)].width = col_widths[idx - 1]

    for r_idx, s in enumerate(audit["sections"], 2):
        row_vals = [
            s["section_id"],
            s["heading"],
            s["word_count"],
            s["paragraph_count"],
            s["bucket"],
            s["risk_score"],
            s["predictability_score"],
            s["substance_score"],
            s["burstiness_cv"],
            s["para_len_cv"] if s["para_len_cv"] is not None else "—",
            s["mattr"],
            s["compression_ratio"],
            s["em_dash_per_1k"],
            s["long_sentences_count"],
            s["slop_density_per_1k"],
            s["top_triggers"],
            s["evidence_rationale"],
        ]
        ws.append(row_vals)
        ws.row_dimensions[r_idx].height = _estimate_row_height(
            [s["heading"], s["top_triggers"], s["evidence_rationale"]],
            [28, 22, 44],
            min_h=24.0,
            max_h=95.0,
        )
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(r_idx, c_idx)
            cell.font = FONT_BODY
            cell.border = BORDER_CELL
            if c_idx == 1:
                cell.font = FONT_BODY_BOLD
                cell.alignment = Alignment(horizontal="center", vertical="top")
            elif c_idx == 5:
                _style_bucket_cell(cell, s["bucket"])
            elif c_idx in (3, 4, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15):
                cell.alignment = Alignment(horizontal="right", vertical="top")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        ws.cell(r_idx, 3).number_format = "#,##0"
        ws.cell(r_idx, 6).number_format = "0.0"
        ws.cell(r_idx, 9).number_format = "0.00"
        if isinstance(ws.cell(r_idx, 10).value, (int, float)):
            ws.cell(r_idx, 10).number_format = "0.00"
        ws.cell(r_idx, 11).number_format = "0.00"
        ws.cell(r_idx, 12).number_format = "0.000"
        ws.cell(r_idx, 13).number_format = "0.0"
        ws.cell(r_idx, 15).number_format = "0.0"

    if len(audit["sections"]) >= 1:
        max_r = len(audit["sections"]) + 1
        _add_risk_color_scale(ws, f"F2:F{max_r}")
        _add_risk_color_scale(ws, f"O2:O{max_r}")

    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions


def _build_paragraph_forensics_tab(wb: Workbook, audit: Dict[str, Any]) -> None:
    ws = wb.create_sheet("3_Paragraph_Forensics")
    _configure_print(ws, landscape=True)

    headers = [
        "Para_ID", "Section_Heading", "Words", "Bucket", "Risk_Score",
        "Pred (1-5)", "Sub (1-5)", "Matched_Rules", "Original_Excerpt",
        "Diagnosis", "Suggested_Fix_or_Rewrite", "Author_Decision",
    ]
    col_widths = [11, 22, 8, 17, 11, 10, 9, 26, 46, 34, 44, 15]

    ws.append(headers)
    ws.row_dimensions[1].height = 28
    for idx, cell in enumerate(ws[1], 1):
        cell.fill = FILL_NAVY
        cell.font = FONT_TBL_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_CELL
        ws.column_dimensions[get_column_letter(idx)].width = col_widths[idx - 1]

    for r_idx, p in enumerate(audit["paragraphs"], 2):
        excerpt = p["excerpt"]
        if len(excerpt) > 550:
            excerpt = excerpt[:547] + "..."
        row_vals = [
            p["para_id"],
            p["section_heading"],
            p["word_count"],
            p["bucket"],
            p["risk_score"],
            p["predictability_score"],
            p["substance_score"],
            p["matched_rules"],
            excerpt,
            p["diagnosis"],
            p["suggested_fix_or_rewrite"],
            p["author_decision"],
        ]
        ws.append(row_vals)
        ws.row_dimensions[r_idx].height = _estimate_row_height(
            [p["section_heading"], p["matched_rules"], excerpt, p["diagnosis"], p["suggested_fix_or_rewrite"]],
            [22, 26, 46, 34, 44],
            min_h=24.0,
            max_h=170.0,
        )

        zebra = FILL_ICE if r_idx % 2 == 1 else FILL_WHITE
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(r_idx, c_idx)
            cell.font = FONT_BODY
            cell.border = BORDER_CELL
            if c_idx == 1:
                cell.font = FONT_BODY_BOLD
                cell.fill = zebra
                cell.alignment = Alignment(horizontal="center", vertical="top")
            elif c_idx == 4:
                _style_bucket_cell(cell, p["bucket"])
            elif c_idx in (3, 5, 6, 7):
                cell.fill = zebra
                cell.alignment = Alignment(horizontal="right", vertical="top")
            elif c_idx == 12:
                cell.fill = zebra
                cell.font = FONT_BODY_BOLD
                cell.alignment = Alignment(horizontal="center", vertical="top")
            else:
                cell.fill = zebra
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        ws.cell(r_idx, 3).number_format = "#,##0"
        ws.cell(r_idx, 5).number_format = "0.0"

    if len(audit["paragraphs"]) >= 1:
        max_r = len(audit["paragraphs"]) + 1
        _add_risk_color_scale(ws, f"E2:E{max_r}")
        dv = DataValidation(
            type="list",
            formula1='"Keep,Accept,Modify,Reject,False Positive,Pending"',
            allow_blank=True,
            showDropDown=False,
        )
        ws.add_data_validation(dv)
        dv.add(f"L2:L{max_r}")

    ws.freeze_panes = "E2"
    ws.auto_filter.ref = ws.dimensions


def _build_concordance_tab(wb: Workbook, audit: Dict[str, Any]) -> None:
    ws = wb.create_sheet("4_Signal_Concordance")
    _configure_print(ws, landscape=True)

    headers = [
        "Rule_ID", "Category", "Pattern_Name", "Severity", "Actual_Count",
        "Density_per_1k", "Max_Cap_per_1k", "Status", "Matched_Examples",
        "Locations", "Editorial_Guidance",
    ]
    col_widths = [10, 21, 34, 10, 13, 14, 14, 22, 34, 22, 42]

    ws.append(headers)
    ws.row_dimensions[1].height = 28
    for idx, cell in enumerate(ws[1], 1):
        cell.fill = FILL_NAVY
        cell.font = FONT_TBL_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_CELL
        ws.column_dimensions[get_column_letter(idx)].width = col_widths[idx - 1]

    # Sort breaches to the top, then by actual_count descending
    status_rank = {"ZERO TOLERANCE BREACH": 0, "OVER CAP": 1, "PASS": 2}
    ordered = sorted(
        audit["concordance"],
        key=lambda c: (status_rank.get(c["status"], 3), -c["actual_count"], c["rule_id"]),
    )

    for r_idx, c in enumerate(ordered, 2):
        examples_str = "; ".join(c["examples"]) if c["examples"] else "—"
        locs_str = ", ".join(c["locations"]) if c["locations"] else "—"
        row_vals = [
            c["rule_id"],
            c["category"],
            c["name"],
            c["severity"],
            c["actual_count"],
            c["per_1k_density"],
            c["max_cap_per_1k"],
            c["status"],
            examples_str,
            locs_str,
            c["prescription"],
        ]
        ws.append(row_vals)
        ws.row_dimensions[r_idx].height = _estimate_row_height(
            [c["name"], examples_str, locs_str, c["prescription"]],
            [34, 34, 22, 42],
            min_h=22.0,
            max_h=90.0,
        )

        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(r_idx, c_idx)
            cell.font = FONT_BODY
            cell.border = BORDER_CELL
            if c_idx == 1:
                cell.font = FONT_BODY_BOLD
                cell.alignment = Alignment(horizontal="center", vertical="top")
            elif c_idx == 4:
                cell.alignment = Alignment(horizontal="center", vertical="top")
            elif c_idx in (5, 6, 7):
                cell.alignment = Alignment(horizontal="right", vertical="top")
            elif c_idx == 8:
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                if c["status"] == "ZERO TOLERANCE BREACH":
                    cell.fill, cell.font = FILL_SLOP, FONT_SLOP
                elif c["status"] == "OVER CAP":
                    cell.fill, cell.font = FILL_PROPER, FONT_PROPER
                else:
                    cell.fill, cell.font = FILL_HUMAN, FONT_HUMAN
            else:
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        ws.cell(r_idx, 5).number_format = "#,##0"
        ws.cell(r_idx, 6).number_format = "0.00"
        ws.cell(r_idx, 7).number_format = "0.00"

    ws.freeze_panes = "D2"
    ws.auto_filter.ref = ws.dimensions


def _build_methodology_tab(wb: Workbook, audit: Dict[str, Any]) -> None:
    ws = wb.create_sheet("5_Methodology_&_Config")
    _configure_print(ws, landscape=True)

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["C"].width = 62

    ws.merge_cells("A1:C1")
    ws["A1"] = "PROSELENS — AUDIT METADATA, 3-BUCKET METHODOLOGY & CONFIGURATION"
    ws["A1"].font = FONT_TITLE
    ws["A1"].fill = FILL_NAVY
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    s = audit["document_summary"]
    doc_m = s["document_metrics"]
    rows = [
        ("Run Metadata", "", ""),
        ("Tool & Version", f"ProseLens v{__version__}", "github.com/deepstratai/ProseLens"),
        ("Generated (UTC)", audit["generated_at_utc"], "ISO-8601 audit timestamp"),
        ("Execution Mode", audit["mode"], "hybrid = Stage 1 Python + Stage 2 Gemini | offline = 100% local deterministic"),
        ("Stage 2 Model", audit["model_used"], "Configured via GEMINI_MODEL in .env (never hardcoded)"),
        ("Ruleset", f"{audit['ruleset_name']} (v{audit['ruleset_version']})", "Editable YAML taxonomy under rules/universal_slop_rules.yaml"),
        ("Input Document", s["document_name"], f"SHA-256: {s['sha256']}"),
        ("Document Stats", f"{s['total_words']:,} words | {s['total_sections']} sections | {s['total_paragraphs']} paras",
         f"Avg Sent Len: {doc_m['avg_sentence_len']}w | Burstiness CV: {doc_m['burstiness_cv']} | MATTR: {doc_m['mattr']} | Compression: {doc_m['compression_ratio']} | FK Grade: {doc_m['fk_grade']}"),
        ("", "", ""),
        ("3-Bucket Classification Rubric", "", ""),
        (BUCKET_HUMAN, "Low AI Signal + High Specificity", "Natural cadence variation, concrete voice, minimal template crutches. Keep as-is."),
        (BUCKET_PROPER, "Clean Prose + Synthetic Smoothness", "Few obvious clichés, but uniform rhythm, tight predictability, or textbook symmetry. Optional light polish."),
        (BUCKET_SLOP, "High Slop Density / Cliché Crutches", "Dense taxonomy triggers (antithesis, banned verbs, filler adverbs, bullet stacks, aphorisms). Rewrite recommended."),
        ("", "", ""),
        ("Active Thresholds & Weights", "", ""),
    ]

    for k, v in audit["config_snapshot"]["thresholds"].items():
        rows.append((f"threshold.{k}", str(v), "Configured in rules/universal_slop_rules.yaml"))
    for k, v in audit["config_snapshot"]["dimension_weights"].items():
        rows.append((f"weight.{k}", f"{v}%", "Composite risk index dimension weight"))

    for r_idx, (c1, c2, c3) in enumerate(rows, 3):
        ws.cell(r_idx, 1, c1)
        ws.cell(r_idx, 2, c2)
        ws.cell(r_idx, 3, c3)
        ws.row_dimensions[r_idx].height = 22
        if c1 and not c2 and not c3:
            ws.merge_cells(f"A{r_idx}:C{r_idx}")
            ws.cell(r_idx, 1).fill = FILL_SLATE
            ws.cell(r_idx, 1).font = FONT_TBL_HDR
            ws.cell(r_idx, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        elif c1:
            for col_i in range(1, 4):
                cell = ws.cell(r_idx, col_i)
                cell.border = BORDER_CELL
                cell.font = FONT_BODY_BOLD if col_i == 1 else FONT_BODY
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if c1 in (BUCKET_HUMAN, BUCKET_PROPER, BUCKET_SLOP):
                _style_bucket_cell(ws.cell(r_idx, 1), c1)
                ws.cell(r_idx, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)


def build_excel_report(audit: Dict[str, Any], output_path: Path) -> Path:
    """Generate the complete 5-tab ProseLens Excel workbook."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    # Create data tabs first so Dashboard charts & formulas can reference them cleanly
    _build_section_scorecard_tab(wb, audit)
    _build_paragraph_forensics_tab(wb, audit)
    _build_concordance_tab(wb, audit)
    _build_methodology_tab(wb, audit)
    # Now populate Tab 1 (wb.active) which references Tabs 2 & 3
    _build_dashboard_tab(wb, audit)

    wb.save(str(output_path))
    return output_path
