"""Official TPWD Summary Report (.xlsx) and Landowner Report (.docx) generators."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import List, Optional, Sequence

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from .core import (
    CHICAGO_TZ,
    TIER_HIGHLY_LIKELY,
    TIER_LIKELY,
    TIER_NEED_MORE_DATA,
    TIER_POSSIBLE,
    SiteAnalysis,
)
from .reference import ReferenceCatalog


def _thin_border() -> Border:
    side = Side(border_style="thin", color="CBD5E1")
    return Border(left=side, right=side, top=side, bottom=side)


def generate_tpwd_summary_xlsx(
    analyses: Sequence[SiteAnalysis],
    output_path: Path,
    chapter_name: str = "",
    volunteer_hours: Optional[float] = None,
    catalog: Optional[ReferenceCatalog] = None,
) -> Path:
    """Generate a TPWD BAT Project Summary Report Excel workbook (.xlsx).

    Follows the official TPWD Summary Report Template layout:
    - Strictly avoids merged cells in data rows.
    - Reports hierarchical species presence (each species appears only in its
      highest achieved likelihood category per site).
    - Includes a Chapter Totals row plus a detailed Species & QA Diagnostics tab.
    """
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    cat = catalog or ReferenceCatalog()

    resolved_chapter = chapter_name or next(
        (a.landowner.chapter_name for a in analyses if a.landowner.chapter_name),
        "TMN Chapter",
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary Report"

    header_fill = PatternFill("solid", fgColor="1E3A5F")
    total_fill = PatternFill("solid", fgColor="DBEAFE")
    week_fill = PatternFill("solid", fgColor="F1F5F9")
    note_fill = PatternFill("solid", fgColor="FEF3C7")

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    regular_font = Font(name="Calibri", size=11, color="0F172A")
    italic_font = Font(name="Calibri", size=10, italic=True, color="475569")
    border = _thin_border()

    # Row 1: Protocol compliance banner (single cell, NOT merged per TPWD instructions)
    ws["A1"] = (
        "IMPORTANT: Do NOT merge cells or combine likelihood categories. "
        "Species are categorized hierarchically (Highly Likely > Likely > Possible > Need More Data) "
        "per TPWD BAT Project SOP (updated 28 May 2026)."
    )
    ws["A1"].font = Font(name="Calibri", size=10, bold=True, color="92400E")
    ws["A1"].fill = note_fill

    # Row 2: Optional chapter metadata
    ws["A2"] = f"Generated: {datetime.now(CHICAGO_TZ).strftime('%Y-%m-%d %H:%M %Z')}"
    ws["A2"].font = italic_font
    if volunteer_hours is not None:
        ws["B2"] = f"Volunteer Hours: {volunteer_hours}"
        ws["B2"].font = bold_font

    # Row 3: Exact TPWD Summary Report columns A–J
    headers = [
        resolved_chapter,
        "Number of Recordings that met criteria (Both 15 pulses AND .860 or higher ratio)",
        "Number of Recordings that did not meet criteria",
        "Number of NO ID recordings",
        "Number of Species that were Highly Likely Present",
        "Number of Species that were Likely Present",
        "Number of Species that were Possibly Present",
        "Number of Species that were Auto ID'ed but not enough data to confirm",
        "Total Number of Auto ID'ed species",
        "Species (6-letter KPro codes) run through Auto-ID for this location",
    ]
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col_idx, value=text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[3].height = 48

    # Compute chapter-wide rollup for Row 4
    total_met = sum(a.met_criteria_count for a in analyses)
    total_not_met = sum(a.did_not_meet_criteria_count for a in analyses)
    total_no_id = sum(a.no_id_count for a in analyses)

    site_tier_maps = [a.hierarchical_tiers(cat) for a in analyses]
    sum_hl = sum(len(t[TIER_HIGHLY_LIKELY]) for t in site_tier_maps)
    sum_lk = sum(len(t[TIER_LIKELY]) for t in site_tier_maps)
    sum_pos = sum(len(t[TIER_POSSIBLE]) for t in site_tier_maps)
    sum_nmd = sum(len(t[TIER_NEED_MORE_DATA]) for t in site_tier_maps)
    sum_total_sp = sum_hl + sum_lk + sum_pos + sum_nmd

    all_tested = sorted({code for a in analyses for code in a.species_tested})

    summary_vals = [
        "Summary For All Reporting Periods / Locations",
        total_met,
        total_not_met,
        total_no_id,
        sum_hl,
        sum_lk,
        sum_pos,
        sum_nmd,
        sum_total_sp,
        ", ".join(all_tested),
    ]
    for col_idx, val in enumerate(summary_vals, start=1):
        cell = ws.cell(row=4, column=col_idx, value=val)
        cell.font = bold_font
        cell.fill = total_fill
        cell.border = border
        cell.alignment = Alignment(
            horizontal="left" if col_idx in (1, 10) else "center",
            vertical="center",
            wrap_text=True,
        )
    ws.row_dimensions[4].height = 28

    # Per-site rows (two rows per site matching official TPWD template: counts row + species-codes row)
    row_cursor = 6
    for idx, (analysis, tiers) in enumerate(zip(analyses, site_tier_maps), start=1):
        week_num = analysis.landowner.week_number or idx
        week_label = f"Week {week_num} - {analysis.date_range_str}"
        site_label = (
            f"Location Name: {analysis.landowner.site_label}"
            if analysis.landowner.grts_id
            else f"Location Name: {analysis.label}"
        )

        hl_codes = [s.kpro_code for s in tiers[TIER_HIGHLY_LIKELY]]
        lk_codes = [s.kpro_code for s in tiers[TIER_LIKELY]]
        pos_codes = [s.kpro_code for s in tiers[TIER_POSSIBLE]]
        nmd_codes = [s.kpro_code for s in tiers[TIER_NEED_MORE_DATA]]
        total_sp = len(hl_codes) + len(lk_codes) + len(pos_codes) + len(nmd_codes)

        # Counts row
        counts_row = [
            week_label,
            analysis.met_criteria_count,
            analysis.did_not_meet_criteria_count,
            analysis.no_id_count,
            len(hl_codes),
            len(lk_codes),
            len(pos_codes),
            len(nmd_codes),
            total_sp,
            ", ".join(analysis.species_tested),
        ]
        for col_idx, val in enumerate(counts_row, start=1):
            cell = ws.cell(row=row_cursor, column=col_idx, value=val)
            cell.font = bold_font if col_idx == 1 else regular_font
            cell.fill = week_fill
            cell.border = border
            cell.alignment = Alignment(
                horizontal="left" if col_idx in (1, 10) else "center",
                vertical="center",
                wrap_text=True,
            )
        ws.row_dimensions[row_cursor].height = 24

        # Species codes row
        species_row = [
            site_label,
            f"NOISE excluded: {analysis.noise_count} files",
            "",
            "",
            ", ".join(hl_codes),
            ", ".join(lk_codes),
            ", ".join(pos_codes),
            ", ".join(nmd_codes),
            "",
            analysis.landowner.landowner_name or "",
        ]
        for col_idx, val in enumerate(species_row, start=1):
            cell = ws.cell(row=row_cursor + 1, column=col_idx, value=val)
            cell.font = italic_font if col_idx == 2 else regular_font
            cell.border = border
            cell.alignment = Alignment(
                horizontal="left",
                vertical="center",
                wrap_text=True,
            )
        ws.row_dimensions[row_cursor + 1].height = 28
        row_cursor += 3  # blank spacer row between deployments (matches TPWD template)

    col_widths = [38, 18, 18, 16, 22, 22, 22, 22, 16, 42]
    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A5"

    # Second tab: Detailed Species Metrics & Curation QA
    ws_qa = wb.create_sheet("Species Details & QA")
    qa_headers = [
        "Site / Period",
        "Date Range",
        "KPro Code",
        "NABat Code",
        "Common Name",
        "Scientific Name",
        "Highest Tier (Hierarchical)",
        "Total Files",
        "Highly Likely Files",
        "Likely Files",
        "Possible Files",
        "Need More Data Files",
        "Max Pulses",
        "Max Match Ratio",
        "Manual Vetted Files",
    ]
    for col_idx, text in enumerate(qa_headers, start=1):
        cell = ws_qa.cell(row=1, column=col_idx, value=text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws_qa.row_dimensions[1].height = 30

    qa_row = 2
    for analysis in analyses:
        breakdown = analysis.species_breakdown(cat)
        for stats in breakdown.values():
            vals = [
                analysis.label,
                analysis.date_range_str,
                stats.kpro_code,
                stats.nabat_code,
                stats.common_name,
                stats.scientific_name,
                stats.highest_tier,
                stats.total_files,
                stats.highly_likely_files,
                stats.likely_files,
                stats.possible_files,
                stats.nmd_files,
                stats.max_pulses,
                round(stats.max_match_ratio, 3),
                stats.manual_vetted_files,
            ]
            for col_idx, val in enumerate(vals, start=1):
                cell = ws_qa.cell(row=qa_row, column=col_idx, value=val)
                cell.font = regular_font
                cell.border = border
                cell.alignment = Alignment(
                    horizontal="left" if col_idx in (1, 2, 5, 6, 7) else "center",
                    vertical="center",
                )
            qa_row += 1

    # Append curation advisories at the bottom of QA sheet
    alerts = [
        (a.label, msg) for a in analyses for msg in a.curation_alerts
    ]
    if alerts:
        qa_row += 1
        title_cell = ws_qa.cell(row=qa_row, column=1, value="TPWD Curation Advisories")
        title_cell.font = bold_font
        title_cell.fill = note_fill
        qa_row += 1
        for site_lbl, msg in alerts:
            ws_qa.cell(row=qa_row, column=1, value=site_lbl).font = bold_font
            ws_qa.cell(row=qa_row, column=2, value=msg).font = regular_font
            qa_row += 1

    qa_widths = [24, 22, 12, 12, 24, 26, 22, 11, 14, 12, 12, 14, 11, 14, 14]
    for idx, width in enumerate(qa_widths, start=1):
        ws_qa.column_dimensions[get_column_letter(idx)].width = width
    ws_qa.freeze_panes = "A2"

    wb.save(out)
    return out


def _shade_cell(cell, hex_color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    tc_pr.append(shd)


def generate_landowner_report_docx(
    analysis: SiteAnalysis,
    output_path: Path,
    catalog: Optional[ReferenceCatalog] = None,
    include_scientific_names: bool = False,
    report_date: Optional[str] = None,
) -> Path:
    """Generate a standardized TPWD / TMN BAT Project Landowner Report (.docx)."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    cat = catalog or ReferenceCatalog()
    lo = analysis.landowner

    tiers = analysis.hierarchical_tiers(cat)
    date_str = report_date or datetime.now(CHICAGO_TZ).strftime("%B %d, %Y")
    full_name = lo.landowner_name.strip() or "Valued Landowner"
    first_name = full_name.split()[0] if full_name != "Valued Landowner" else "Landowner"
    chapter = lo.chapter_name.strip() or "Texas Master Naturalist Chapter"
    analyst = lo.analyst_names.strip() or "Chapter Acoustic Analysis Team"
    grts_quad = lo.site_label

    doc = Document()

    # Clean margins
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.85)
        section.right_margin = Inches(0.85)

    style_normal = doc.styles["Normal"]
    style_normal.font.name = "Calibri"
    style_normal.font.size = Pt(11)

    # Header banner
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_after = Pt(2)
    r1 = title_p.add_run("Texas Nature Trackers & Texas Master Naturalists")
    r1.bold = True
    r1.font.size = Pt(15)
    r1.font.color.rgb = RGBColor(0x1E, 0x3A, 0x5F)

    sub_p = doc.add_paragraph()
    sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_p.paragraph_format.space_after = Pt(14)
    r2 = sub_p.add_run("BAT Project Data Summary")
    r2.bold = True
    r2.font.size = Pt(13)
    r2.font.color.rgb = RGBColor(0x0F, 0x76, 0x6E)

    # Address + Date block
    addr_p = doc.add_paragraph()
    addr_p.paragraph_format.space_after = Pt(10)
    addr_lines: List[str] = [f"{full_name}    —    {date_str}"]
    if lo.title.strip():
        addr_lines.append(lo.title.strip())
    if lo.place_name.strip():
        addr_lines.append(lo.place_name.strip())
    if lo.address.strip():
        # Support Bill Sewell's "$" address line-split convention as well as newlines
        for part in lo.address.replace("$", "\n").splitlines():
            if part.strip():
                addr_lines.append(part.strip())
    addr_p.add_run("\n".join(addr_lines))

    # Official TPWD letter text
    doc.add_paragraph(f"Dear {first_name},")

    place_ref = f"yourselves ({lo.place_name.strip()})" if lo.place_name.strip() else "yourselves"
    doc.add_paragraph(
        "Thank you for helping improve our understanding of Texas's more than thirty bat species "
        "by allowing us to record bat echolocation calls on your property. With the aid of private "
        f"landowners, like {place_ref}, and public land managers, we are gaining a better "
        "understanding of bat distribution across Texas. With many bat species under pressure, "
        "your participation provides essential real-time data that has previously been lacking."
    )
    doc.add_paragraph("We are pleased to share the enclosed report of our findings from your property.")
    doc.add_paragraph(
        "Over the course of the monitoring deployment, we used an electronic acoustic bat detector "
        "designed to capture the echolocation calls of bats flying overhead or near the device. "
        "This specialized equipment captures the ultrasonic calls made by bats, which are inaudible "
        "to the human ear."
    )
    doc.add_paragraph(
        "We analyzed the recordings from your property with software designed to identify potentially "
        "present bat species. The software employs advanced methods to match the recordings with a "
        "curated library of verified bat calls. While this system is effective, it is not infallible. "
        "The results indicate which bat species are likely to be present, although definitive "
        "identification requires physical examination of individual bats. However, combining software "
        "analysis with conservative reporting criteria and manual verification provides high confidence "
        "in the findings presented below."
    )

    sig_p = doc.add_paragraph()
    sig_p.paragraph_format.space_after = Pt(14)
    sig_p.add_run(f"Sincerely,\nTexas Nature Trackers Team\n{chapter}\nAnalyst(s): {analyst}")

    # Summary heading
    sum_h = doc.add_paragraph()
    sum_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sum_h.paragraph_format.space_before = Pt(6)
    sum_h.paragraph_format.space_after = Pt(6)
    rh = sum_h.add_run(f'Summary Report for "{full_name}"')
    rh.bold = True
    rh.font.size = Pt(13)
    rh.font.color.rgb = RGBColor(0x1E, 0x3A, 0x5F)

    meta_p = doc.add_paragraph()
    meta_p.paragraph_format.space_after = Pt(8)
    meta_runs = [
        ("NABat GRTS Cell Number_Quadrant: ", grts_quad),
        ("\nChapter Name: ", chapter),
        ("\nMonitoring Period: ", analysis.date_range_str),
        (
            "\nBat Call Files Analyzed: ",
            f"{len(analysis.non_noise_recordings):,} bat call files "
            f"({analysis.no_id_count:,} unidentifiable NO ID; {analysis.noise_count:,} noise files filtered)",
        ),
    ]
    for lbl, val in meta_runs:
        rb = meta_p.add_run(lbl)
        rb.bold = True
        meta_p.add_run(val)

    tbl_label = doc.add_paragraph()
    tbl_label.paragraph_format.space_after = Pt(4)
    rl = tbl_label.add_run("Bat Species Present*")
    rl.bold = True

    # 4-column presence likelihood table matching official TPWD / Bill Sewell layout
    table = doc.add_table(rows=2, cols=4)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    tier_cols = [
        (TIER_HIGHLY_LIKELY, "Highly Likely", "1E3A5F"),
        (TIER_LIKELY, "Likely", "0F766E"),
        (TIER_POSSIBLE, "Possible", "B45309"),
        (TIER_NEED_MORE_DATA, "Need More Data", "475569"),
    ]
    for col_idx, (tier_key, title_text, color_hex) in enumerate(tier_cols):
        hdr_cell = table.cell(0, col_idx)
        _shade_cell(hdr_cell, color_hex)
        hp = hdr_cell.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hr = hp.add_run(title_text)
        hr.bold = True
        hr.font.size = Pt(10.5)
        hr.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

        body_cell = table.cell(1, col_idx)
        bp = body_cell.paragraphs[0]
        species_items = tiers[tier_key]
        if not species_items:
            r_none = bp.add_run("None detected")
            r_none.italic = True
            r_none.font.size = Pt(10)
            r_none.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
        else:
            lines: List[str] = []
            for st in species_items:
                if include_scientific_names and st.scientific_name:
                    lines.append(f"{st.common_name} ({st.scientific_name})")
                else:
                    lines.append(st.common_name)
            r_sp = bp.add_run("\n".join(lines))
            r_sp.font.size = Pt(10.5)

    # Official TPWD footnotes
    foot = doc.add_paragraph()
    foot.paragraph_format.space_before = Pt(10)
    foot.paragraph_format.space_after = Pt(6)
    footnotes = [
        ("*Highly Likely: ", "Indicates the bat is present to the best of our acoustic analysis ability (≥15 pulses & ≥0.860 match ratio)."),
        ("\nLikely: ", "Indicates the bat is probably present (≥15 pulses & 0.750–0.859 match ratio)."),
        ("\nPossible: ", "Indicates the bat may be present (5–14 pulses with ≥0.600 match ratio, or ≥15 pulses with 0.600–0.749 match ratio)."),
        ("\nNeed More Data: ", "Indicates that while calls were present, automated analysis was inconclusive (<0.600 match ratio or <5 pulses)."),
    ]
    for bold_part, rest in footnotes:
        rb = foot.add_run(bold_part)
        rb.bold = True
        rb.font.size = Pt(9.5)
        rr = foot.add_run(rest)
        rr.font.size = Pt(9.5)

    if analysis.curation_alerts:
        note_p = doc.add_paragraph()
        note_p.paragraph_format.space_before = Pt(4)
        rn_title = note_p.add_run("Regional Acoustic Curation Note: ")
        rn_title.bold = True
        rn_title.font.size = Pt(9.5)
        rn_body = note_p.add_run(" ".join(analysis.curation_alerts))
        rn_body.italic = True
        rn_body.font.size = Pt(9.5)

    doc.save(out)
    return out
