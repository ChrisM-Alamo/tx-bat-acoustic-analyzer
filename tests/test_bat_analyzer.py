"""Automated tests for the TPWD/TMN Texas Bat Acoustic Monitoring toolkit."""

from __future__ import annotations

import csv
from datetime import date
from pathlib import Path

import openpyxl
import pytest
from docx import Document

from bat_analyzer.core import (
    TIER_HIGHLY_LIKELY,
    TIER_LIKELY,
    TIER_NEED_MORE_DATA,
    TIER_NO_ID,
    TIER_NOISE,
    TIER_POSSIBLE,
    LandownerInfo,
    SOPThresholds,
    analyze_file,
    classify_recording,
    export_cleaned_csv,
    extract_grts_quad,
    parse_recording_datetime,
)
from bat_analyzer.reference import ReferenceCatalog
from bat_analyzer.reports import generate_landowner_report_docx, generate_tpwd_summary_xlsx
from bat_analyzer.workflows import (
    execute_nabat_renames,
    execute_noise_cleanup,
    generate_kpro_batch_bundle,
    plan_nabat_renames,
    plan_noise_cleanup,
    stage_sd_card,
)


def test_sop_likelihood_classification_boundaries():
    # Exact May 28, 2026 TPWD thresholds
    assert classify_recording("TADBRA", 15, 0.860) == TIER_HIGHLY_LIKELY
    assert classify_recording("TADBRA", 143, 0.902) == TIER_HIGHLY_LIKELY
    assert classify_recording("TADBRA", 15, 0.859) == TIER_LIKELY
    assert classify_recording("PERSUB", 22, 0.750) == TIER_LIKELY
    assert classify_recording("LASBOR", 5, 1.000) == TIER_POSSIBLE
    assert classify_recording("LASINT", 14, 0.600) == TIER_POSSIBLE
    # High pulse count with moderate ratio (0.600-0.749): inclusive default vs strict
    assert classify_recording("EPTFUS", 20, 0.680) == TIER_POSSIBLE
    assert (
        classify_recording("EPTFUS", 20, 0.680, SOPThresholds(inclusive_high_pulse_possible=False))
        == TIER_NEED_MORE_DATA
    )
    # Below thresholds
    assert classify_recording("LASINT", 4, 1.000) == TIER_NEED_MORE_DATA
    assert classify_recording("NYCHUM", 40, 0.599) == TIER_NEED_MORE_DATA
    # Special classes
    assert classify_recording("Noise", 0, 0.0) == TIER_NOISE
    assert classify_recording("NOISE", 0, 0.0) == TIER_NOISE
    assert classify_recording("NoID", 0, 0.0) == TIER_NO_ID
    assert classify_recording("NO ID", 0, 0.0) == TIER_NO_ID


def test_filename_timestamp_and_acoustic_night_rollover():
    # 00:44 AM on June 22 belongs to the acoustic survey night of June 21 (DATE-12)
    dt, night = parse_recording_datetime({}, None, None, None, "SMU13897_20240622_004401.wav")
    assert dt is not None
    assert dt.tzinfo is not None and str(dt.tzinfo) == "America/Chicago"
    assert night == date(2024, 6, 21)

    # 22:06 PM on April 30 stays on survey night April 30
    dt2, night2 = parse_recording_datetime({}, None, None, None, "20240430_220626T.WAV")
    assert dt2 is not None
    assert night2 == date(2024, 4, 30)


def test_grts_quad_extraction_variants():
    assert extract_grts_quad("D:/Data/22413.00_NE/id.csv") == ("22413", "NE")
    assert extract_grts_quad("75090_SE") == ("75090", "SE")
    assert extract_grts_quad("142043 SW") == ("142043", "SW")
    assert extract_grts_quad("22413NE") == ("22413", "NE")


def test_reference_catalog_lookup_and_aliases():
    cat = ReferenceCatalog()
    assert len(cat.chapters()) >= 35
    assert cat.to_kpro_code("LABO") == "LASBOR"
    assert cat.to_kpro_code("LASBLO") == "LASFRA"
    assert cat.common_name("TADBRA") == "Mexican Free-tailed Bat"

    hits = cat.lookup_grts(grts_id="75090", quadrant="SE", chapter="Alamo")
    assert len(hits) == 1
    assert "MORMEG" in hits[0].final_kpro_codes
    assert "MYOTHY" not in hits[0].final_kpro_codes


def test_end_to_end_kpro_csv_and_reports(tmp_path: Path):
    site_dir = tmp_path / "75090_SE"
    site_dir.mkdir()
    id_csv = site_dir / "id.csv"

    rows = [
        {"FOLDER": "75090_SE", "IN FILE": "SMU_20240610_221000.wav", "AUTO ID*": "TADBRA", "PULSES": "30", "MATCHING": "28", "MATCH RATIO": "0.933", "MANUAL ID": ""},
        {"FOLDER": "75090_SE", "IN FILE": "SMU_20240610_221500.wav", "AUTO ID*": "TADBRA", "PULSES": "8", "MATCHING": "6", "MATCH RATIO": "0.750", "MANUAL ID": ""},
        {"FOLDER": "75090_SE", "IN FILE": "SMU_20240610_222000.wav", "AUTO ID*": "PERSUB", "PULSES": "20", "MATCHING": "16", "MATCH RATIO": "0.800", "MANUAL ID": ""},
        {"FOLDER": "75090_SE", "IN FILE": "SMU_20240611_011500.wav", "AUTO ID*": "LASBOR", "PULSES": "9", "MATCHING": "8", "MATCH RATIO": "0.889", "MANUAL ID": ""},
        {"FOLDER": "75090_SE", "IN FILE": "SMU_20240611_013000.wav", "AUTO ID*": "NYCHUM", "PULSES": "10", "MATCHING": "5", "MATCH RATIO": "0.500", "MANUAL ID": ""},
        {"FOLDER": "75090_SE", "IN FILE": "SMU_20240611_020000.wav", "AUTO ID*": "NO ID", "PULSES": "0", "MATCHING": "0", "MATCH RATIO": "0", "MANUAL ID": ""},
        {"FOLDER": "75090_SE", "IN FILE": "SMU_20240611_030000.wav", "AUTO ID*": "NOISE", "PULSES": "0", "MATCHING": "0", "MATCH RATIO": "0", "MANUAL ID": ""},
    ]
    with id_csv.open("w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)

    lo = LandownerInfo(
        landowner_name="Jane Doe",
        chapter_name="Alamo Area",
        analyst_names="Chris M",
        address="100 Main St$San Antonio, TX 78205",
    )
    analyses = analyze_file(id_csv, landowner=lo)
    assert len(analyses) == 1
    a = analyses[0]
    assert a.noise_count == 1
    assert a.no_id_count == 1
    assert a.met_criteria_count == 1
    assert a.did_not_meet_criteria_count == 4

    # Hierarchical check: TADBRA appears ONLY in Highly Likely, not duplicated in Possible
    tiers = a.hierarchical_tiers()
    assert [s.kpro_code for s in tiers[TIER_HIGHLY_LIKELY]] == ["TADBRA"]
    assert [s.kpro_code for s in tiers[TIER_LIKELY]] == ["PERSUB"]
    assert [s.kpro_code for s in tiers[TIER_POSSIBLE]] == ["LASBOR"]
    assert [s.kpro_code for s in tiers[TIER_NEED_MORE_DATA]] == ["NYCHUM"]

    # Cleaned CSV excludes NOISE but keeps NO ID
    cleaned_csv = export_cleaned_csv(a, tmp_path / "cleaned_id.csv")
    with cleaned_csv.open("r", encoding="utf-8") as f:
        out_rows = list(csv.DictReader(f))
    assert len(out_rows) == 6
    assert all(r["AUTO ID*"] != "NOISE" for r in out_rows)
    assert any(r["AUTO ID*"] == "NO ID" for r in out_rows)

    # TPWD Summary Excel workbook has zero merged cells and correct totals
    xlsx_out = generate_tpwd_summary_xlsx(analyses, tmp_path / "TPWD_Summary.xlsx", volunteer_hours=6.5)
    wb = openpyxl.load_workbook(xlsx_out)
    ws = wb["Summary Report"]
    assert len(ws.merged_cells.ranges) == 0
    assert ws["B4"].value == 1  # met criteria
    assert ws["C4"].value == 4  # below criteria
    assert ws["D4"].value == 1  # NO ID
    assert ws["I4"].value == 4  # total unique species

    # Landowner Word report
    docx_out = generate_landowner_report_docx(a, tmp_path / "Landowner.docx")
    doc = Document(docx_out)
    full_text = "\n".join(p.text for p in doc.paragraphs)
    assert "Dear Jane," in full_text
    assert "75090_SE" in full_text
    assert len(doc.tables) == 1
    assert "Mexican Free-tailed Bat" in doc.tables[0].cell(1, 0).text


def test_disk_workflows_stage_rename_noise_and_kpro_bundle(tmp_path: Path):
    # 1. Stage SD card (skips macOS ._* junk)
    sd_data = tmp_path / "SD_CARD" / "DATA"
    sd_data.mkdir(parents=True)
    (sd_data / "SMU13897_20240619_221000.wav").write_bytes(b"RIFFdemo1")
    (sd_data / "SMU13897_20240619_221500.wav").write_bytes(b"RIFFdemo2")
    (sd_data / "._SMU13897_20240619_221000.wav").write_bytes(b"junk")

    staged_dir, copied = stage_sd_card(sd_data, tmp_path / "LOCAL", "75090", "SE")
    assert staged_dir == tmp_path / "LOCAL" / "75090_SE"
    assert len(copied) == 2

    # 2. NABat rename
    renames = plan_nabat_renames(staged_dir, "75090", "SE")
    assert len(renames) == 2
    assert renames[0][1].name == "75090_SE_20240619_221000.wav"
    assert execute_nabat_renames(renames, dry_run=False) == 2

    # 3. Safe NOISE cleanup (quarantine mode + NOISE/ dir + ._* file)
    noise_dir = staged_dir / "NOISE"
    noise_dir.mkdir()
    (noise_dir / "junk_noise.wav").write_bytes(b"noise")
    (staged_dir / "._mac_temp.wav").write_bytes(b"temp")
    id_csv = tmp_path / "id.csv"
    with id_csv.open("w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["IN FILE", "AUTO ID*", "PULSES", "MATCH RATIO"])
        w.writeheader()
        w.writerow({"IN FILE": "75090_SE_20240619_221500.wav", "AUTO ID*": "NOISE", "PULSES": "0", "MATCH RATIO": "0"})

    plan = plan_noise_cleanup(staged_dir, id_csv)
    assert len(plan.noise_wav_files) == 1
    assert len(plan.noise_directories) == 1
    assert len(plan.dot_underscore_files) == 1

    res = execute_noise_cleanup(plan, quarantine_dir=tmp_path / "QUARANTINE", dry_run=False)
    assert res == {"wavs_processed": 1, "dot_files_processed": 1, "noise_dirs_processed": 1}
    assert (staged_dir / "75090_SE_20240619_221000.wav").exists()
    assert not (staged_dir / "75090_SE_20240619_221500.wav").exists()
    assert (tmp_path / "QUARANTINE" / "75090_SE_20240619_221500.wav").exists()

    # 4. KPro CLI batch bundle
    bundle = generate_kpro_batch_bundle(
        staged_dir, tmp_path / "KPRO_OUT", ["TADBRA", "LASBOR"], tmp_path / "SCRIPTS", site_label="75090_SE"
    )
    assert bundle["settings_ini"].exists()
    assert bundle["windows_bat"].exists()
    assert bundle["unix_sh"].exists()
    assert "Species=LASBOR,TADBRA" in bundle["settings_ini"].read_text(encoding="utf-8")
