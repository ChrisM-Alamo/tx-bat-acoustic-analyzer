"""Command-line interface for the Texas Bat Acoustic Monitoring Automation Toolkit."""

from __future__ import annotations

import argparse
import csv
import json
import sys
from pathlib import Path
from typing import Dict, List, Optional

from .core import (
    TIER_HIGHLY_LIKELY,
    TIER_LIKELY,
    TIER_NEED_MORE_DATA,
    TIER_POSSIBLE,
    LandownerInfo,
    SOPThresholds,
    SiteAnalysis,
    analyze_file,
    discover_kpro_inputs,
    export_cleaned_csv,
    extract_grts_quad,
)
from .reference import ReferenceCatalog
from .reports import generate_landowner_report_docx, generate_tpwd_summary_xlsx
from .workflows import (
    execute_nabat_renames,
    execute_noise_cleanup,
    find_kaleidoscope_cli,
    generate_kpro_batch_bundle,
    lookup_site_species_checklist,
    plan_nabat_renames,
    plan_noise_cleanup,
    stage_sd_card,
)


def _load_landowners_csv(path: Optional[Path]) -> Dict[str, LandownerInfo]:
    """Load optional landowner mapping CSV keyed by GRTS_QUAD (e.g., 75090_SE)."""
    mapping: Dict[str, LandownerInfo] = {}
    if not path or not path.exists():
        return mapping
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            grts = (row.get("grts_id") or row.get("GRTS") or "").strip().replace(".00", "")
            quad = (row.get("quadrant") or row.get("Quadrant") or "").strip().upper()
            key = f"{grts}_{quad}" if grts and quad else grts
            if not key:
                continue
            week_raw = (row.get("week_number") or row.get("Week") or "").strip()
            week_num = int(week_raw) if week_raw.isdigit() else None
            mapping[key] = LandownerInfo(
                week_number=week_num,
                landowner_name=(row.get("landowner_name") or row.get("Landowner") or "").strip(),
                title=(row.get("title") or row.get("Title") or "").strip(),
                grts_id=grts,
                quadrant=quad,
                place_name=(row.get("place_name") or row.get("Place Name") or "").strip(),
                address=(row.get("address") or row.get("Address") or "").strip(),
                chapter_name=(row.get("chapter_name") or row.get("Chapter") or "").strip(),
                analyst_names=(row.get("analyst_names") or row.get("Analyst") or "").strip(),
            )
    return mapping


def _safe_filename(text: str) -> str:
    cleaned = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in text.strip())
    return cleaned.strip("_") or "site"


def cmd_analyze(args: argparse.Namespace) -> int:
    catalog = ReferenceCatalog()
    input_path = Path(args.input).expanduser().resolve()
    out_dir = Path(args.output).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    thresholds = SOPThresholds(
        inclusive_high_pulse_possible=not args.strict_possible,
    )
    landowners_map = _load_landowners_csv(
        Path(args.landowners).expanduser().resolve() if args.landowners else None
    )

    files = discover_kpro_inputs(input_path)
    if not files:
        print(f"No KPro CSV or Excel files found at: {input_path}", file=sys.stderr)
        return 1

    all_analyses: List[SiteAnalysis] = []
    for fpath in files:
        g, q = extract_grts_quad(str(fpath))
        key = f"{g}_{q}" if g and q else g
        lo = landowners_map.get(key)
        if lo is None:
            lo = LandownerInfo(
                landowner_name=args.landowner or "",
                grts_id=args.grts or g,
                quadrant=(args.quadrant or q).upper(),
                place_name=args.place or "",
                address=args.address or "",
                chapter_name=args.chapter or "",
                analyst_names=args.analyst or "",
            )
        else:
            if args.chapter and not lo.chapter_name:
                lo.chapter_name = args.chapter
            if args.analyst and not lo.analyst_names:
                lo.analyst_names = args.analyst

        analyses = analyze_file(
            fpath,
            thresholds=thresholds,
            catalog=catalog,
            landowner=lo,
            split_mode=args.split,
        )
        all_analyses.extend(analyses)

    cleaned_dir = out_dir / "cleaned_csv"
    reports_dir = out_dir / "landowner_reports"

    for idx, analysis in enumerate(all_analyses, start=1):
        slug = _safe_filename(analysis.site_id or f"site_{idx}")
        csv_out = cleaned_dir / f"{slug}_cleaned_id.csv"
        export_cleaned_csv(
            analysis,
            csv_out,
            sort_by_date_first=args.sort_by_date,
            include_sop_tier_column=args.include_tier_col,
        )

        docx_name = _safe_filename(analysis.landowner.landowner_name or slug)
        docx_out = reports_dir / f"{slug}_{docx_name}_Landowner_Report.docx"
        generate_landowner_report_docx(
            analysis,
            docx_out,
            catalog=catalog,
            include_scientific_names=args.scientific_names,
        )

        tiers = analysis.hierarchical_tiers(catalog)
        print(f"\n[{analysis.label}] ({analysis.date_range_str})")
        print(
            f"  Total={analysis.total_rows} | NOISE={analysis.noise_count} | "
            f"NO ID={analysis.no_id_count} | Met Criteria={analysis.met_criteria_count} | "
            f"Below Criteria={analysis.did_not_meet_criteria_count}"
        )
        for tier_name in (
            TIER_HIGHLY_LIKELY,
            TIER_LIKELY,
            TIER_POSSIBLE,
            TIER_NEED_MORE_DATA,
        ):
            items = [f"{s.kpro_code} ({s.common_name})" for s in tiers[tier_name]]
            print(f"  {tier_name:15s}: {', '.join(items) if items else 'None'}")
        for alert in analysis.curation_alerts:
            print(f"  [!] {alert}")

    summary_xlsx = out_dir / "TPWD_Summary_Report.xlsx"
    generate_tpwd_summary_xlsx(
        all_analyses,
        summary_xlsx,
        chapter_name=args.chapter or "",
        volunteer_hours=args.hours,
        catalog=catalog,
    )

    print(f"\nDone! Outputs written to: {out_dir}")
    print(f"  - TPWD Summary Report : {summary_xlsx}")
    print(f"  - Cleaned CSV folder  : {cleaned_dir}")
    print(f"  - Landowner DOCX dir  : {reports_dir}")
    return 0


def cmd_clean_noise(args: argparse.Namespace) -> int:
    wav_dir = Path(args.wav_dir).expanduser().resolve()
    id_csv = Path(args.id_csv).expanduser().resolve() if args.id_csv else None
    plan = plan_noise_cleanup(wav_dir, id_csv)

    mb = plan.total_bytes / (1024 * 1024)
    print(f"NOISE Cleanup Plan for {wav_dir}:")
    print(f"  NOISE WAV files matched : {len(plan.noise_wav_files)}")
    print(f"  macOS ._* files found   : {len(plan.dot_underscore_files)}")
    print(f"  NOISE/ folders found    : {len(plan.noise_directories)}")
    print(f"  Estimated space freed   : {mb:.2f} MB")

    if not args.execute:
        print("\nDry-run only. Re-run with --execute (and optionally --quarantine DIR) to apply.")
        return 0

    q_dir = Path(args.quarantine).expanduser().resolve() if args.quarantine else None
    result = execute_noise_cleanup(plan, quarantine_dir=q_dir, dry_run=False)
    mode = f"moved to {q_dir}" if q_dir else "permanently deleted"
    print(f"\nCompleted ({mode}): {json.dumps(result)}")
    return 0


def cmd_stage_sd(args: argparse.Namespace) -> int:
    dest, files = stage_sd_card(
        Path(args.sd_dir).expanduser().resolve(),
        Path(args.dest).expanduser().resolve(),
        args.grts,
        args.quadrant,
        dry_run=args.dry_run,
    )
    verb = "Would copy" if args.dry_run else "Copied"
    print(f"{verb} {len(files)} audio files -> {dest}")
    return 0


def cmd_rename_nabat(args: argparse.Namespace) -> int:
    renames = plan_nabat_renames(
        Path(args.wav_dir).expanduser().resolve(),
        args.grts,
        args.site_name,
    )
    print(f"Planned {len(renames)} NABat renames:")
    for src, dst in renames[:10]:
        print(f"  {src.name}  ->  {dst.name}")
    if len(renames) > 10:
        print(f"  ... and {len(renames) - 10} more")

    if not args.execute:
        print("\nDry-run only. Re-run with --execute to rename files.")
        return 0
    done = execute_nabat_renames(renames, dry_run=False)
    print(f"Renamed {done} files.")
    return 0


def cmd_grts_lookup(args: argparse.Namespace) -> int:
    catalog = ReferenceCatalog()
    hits = catalog.lookup_grts(
        grts_id=args.grts,
        quadrant=args.quadrant,
        chapter=args.chapter,
    )
    if not hits:
        print("No matching GRTS site found in TPWD curated species table.")
        return 1
    for rule in hits:
        print(f"\n{rule.chapter} | {rule.county} County | GRTS {rule.site_code}")
        print(f"  SAWG Base      : {', '.join(rule.sawg_species) or 'None'}")
        print(f"  Bats to Add    : {', '.join(rule.bats_to_add) or 'None'}")
        print(f"  Bats Subtract  : {', '.join(rule.bats_to_subtract) or 'None'}")
        print(f"  Final NABat (4): {', '.join(rule.final_nabat_codes)}")
        print(f"  Final KPro  (6): {', '.join(rule.final_kpro_codes)}")
        for alert in catalog.acoustic_complex_alerts(rule.final_kpro_codes):
            print(f"  [!] {alert}")
    return 0


def cmd_kpro_batch(args: argparse.Namespace) -> int:
    catalog = ReferenceCatalog()
    species: List[str] = []
    if args.species:
        species = [catalog.to_kpro_code(s) for s in args.species.split(",") if s.strip()]
    elif args.grts:
        rule = lookup_site_species_checklist(
            catalog, args.grts, quadrant=args.quadrant or "", chapter=args.chapter or ""
        )
        if rule:
            species = list(rule.final_kpro_codes)

    if not species:
        print(
            "No species codes provided or matched for GRTS. Pass --grts or --species.",
            file=sys.stderr,
        )
        return 1

    bundle = generate_kpro_batch_bundle(
        Path(args.input_wav_dir).expanduser().resolve(),
        Path(args.output_kpro_dir).expanduser().resolve(),
        species,
        Path(args.script_dir).expanduser().resolve(),
        site_label=args.label or "",
        delete_noise_in_kpro=args.delete_noise,
    )
    cli_path = find_kaleidoscope_cli()
    print("Generated Kaleidoscope Pro batch bundle:")
    for k, v in bundle.items():
        print(f"  {k:12s}: {v}")
    if cli_path:
        print(f"\nDetected local kaleidoscope-cli at: {cli_path}")
    else:
        print("\nNote: kaleidoscope-cli not detected locally (requires Kaleidoscope Pro license).")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="bat_analyzer",
        description="TPWD/TMN Texas Bat Acoustic Monitoring Cross-Platform Automation Tool",
    )
    sub = parser.add_subparsers(dest="command")

    # analyze
    p_an = sub.add_parser("analyze", help="Filter, sort, rank KPro outputs & generate TPWD/Landowner reports")
    p_an.add_argument("input", help="Path to KPro id.csv, .xlsx file, or folder of GRTS_QUAD subfolders")
    p_an.add_argument("-o", "--output", default="bat_output", help="Output folder for reports & cleaned CSVs")
    p_an.add_argument("--split", choices=["single", "week", "gap"], default="single", help="How to split multi-week spreadsheets")
    p_an.add_argument("--chapter", default="", help="TMN Chapter Name (e.g., 'Alamo Area')")
    p_an.add_argument("--analyst", default="", help="Analyst name(s)")
    p_an.add_argument("--landowner", default="", help="Landowner full name (for single-site runs)")
    p_an.add_argument("--grts", default="", help="GRTS ID number (e.g., 75090)")
    p_an.add_argument("--quadrant", default="", help="Quadrant (NW, NE, SW, SE)")
    p_an.add_argument("--place", default="", help="Property / Place name")
    p_an.add_argument("--address", default="", help="Mailing address (use $ for line breaks)")
    p_an.add_argument("--landowners", default="", help="Optional CSV mapping grts_id,quadrant,landowner_name,address,...")
    p_an.add_argument("--hours", type=float, default=None, help="Volunteer hours for TPWD Summary Report")
    p_an.add_argument("--sort-by-date", action="store_true", help="Sort cleaned CSV by DATE first (default: AUTO ID -> Match Ratio)")
    p_an.add_argument("--include-tier-col", action="store_true", help="Append SOP_LIKELIHOOD & SURVEY_NIGHT helper columns to cleaned CSV")
    p_an.add_argument("--scientific-names", action="store_true", help="Include scientific names in Landowner Word report")
    p_an.add_argument("--strict-possible", action="store_true", help="Restrict Possible tier strictly to 5-14 pulses (default includes >=15 pulses @ 0.60-0.749)")
    p_an.set_defaults(func=cmd_analyze)

    # clean-noise
    p_cn = sub.add_parser("clean-noise", help="Dry-run or safely clean NOISE WAVs, NOISE/ dirs, and ._* files")
    p_cn.add_argument("wav_dir", help="Folder containing WAV files or NOISE/ subfolders")
    p_cn.add_argument("--id-csv", default="", help="Optional KPro id.csv to match NOISE-labeled WAV files")
    p_cn.add_argument("--quarantine", default="", help="Move NOISE files to this folder instead of deleting")
    p_cn.add_argument("--execute", action="store_true", help="Actually perform cleanup (default is dry-run)")
    p_cn.set_defaults(func=cmd_clean_noise)

    # stage-sd
    p_sd = sub.add_parser("stage-sd", help="Safely copy WAV files off an SD card into a GRTS_QUAD folder")
    p_sd.add_argument("sd_dir", help="SD card or DATA/ source directory")
    p_sd.add_argument("dest", help="Destination parent folder on local/external drive")
    p_sd.add_argument("--grts", required=True, help="GRTS ID number")
    p_sd.add_argument("--quadrant", required=True, help="Quadrant (NW, NE, SW, SE)")
    p_sd.add_argument("--dry-run", action="store_true", help="Preview files without copying")
    p_sd.set_defaults(func=cmd_stage_sd)

    # rename-nabat
    p_rn = sub.add_parser("rename-nabat", help="Batch-rename WAV files to NABat GRTSID_SITENAME_YYYYMMDD_HHMMSS.wav")
    p_rn.add_argument("wav_dir", help="Folder of WAV files")
    p_rn.add_argument("--grts", required=True, help="GRTS ID number")
    p_rn.add_argument("--site-name", required=True, help="Site / Quadrant name (e.g., SE)")
    p_rn.add_argument("--execute", action="store_true", help="Apply renames (default is dry-run)")
    p_rn.set_defaults(func=cmd_rename_nabat)

    # grts-lookup
    p_gl = sub.add_parser("grts-lookup", help="Look up TPWD curated bat species checklist by Chapter/GRTS")
    p_gl.add_argument("--chapter", default="", help="TMN Chapter name (partial match allowed)")
    p_gl.add_argument("--grts", default="", help="GRTS cell number")
    p_gl.add_argument("--quadrant", default="", help="Quadrant (NW, NE, SW, SE)")
    p_gl.set_defaults(func=cmd_grts_lookup)

    # kpro-batch
    p_kb = sub.add_parser("kpro-batch", help="Generate Kaleidoscope Pro settings.ini and Win/Mac/Linux CLI batch scripts")
    p_kb.add_argument("input_wav_dir", help="Input WAV directory")
    p_kb.add_argument("output_kpro_dir", help="Output directory for KPro results")
    p_kb.add_argument("--script-dir", default="kpro_scripts", help="Directory where scripts/INI will be written")
    p_kb.add_argument("--grts", default="", help="GRTS ID to look up curated TPWD species list")
    p_kb.add_argument("--quadrant", default="", help="Quadrant (NW, NE, SW, SE)")
    p_kb.add_argument("--chapter", default="", help="TMN Chapter name")
    p_kb.add_argument("--species", default="", help="Explicit comma-separated species codes (overrides --grts)")
    p_kb.add_argument("--label", default="", help="Site label for output filenames")
    p_kb.add_argument("--delete-noise", action="store_true", help="Enable DeleteNoise in KPro settings")
    p_kb.set_defaults(func=cmd_kpro_batch)

    # gui
    p_gui = sub.add_parser("gui", help="Launch the cross-platform desktop GUI")
    p_gui.set_defaults(func=lambda _args: _launch_gui())

    return parser


def _launch_gui() -> int:
    from .gui import run_gui

    run_gui()
    return 0


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if not getattr(args, "command", None):
        return _launch_gui()
    return int(args.func(args))


if __name__ == "__main__":
    raise SystemExit(main())
