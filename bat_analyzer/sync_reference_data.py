"""Convert the TPWD curated GRTS species Excel workbook into canonical CSV and JS bundles.

Usage:
    python -m bat_analyzer.sync_reference_data path/to/Species_Lists_xChapterxGRTS_2026.xlsx
"""

from __future__ import annotations

import csv
import json
import re
import sys
from pathlib import Path
from typing import Dict, List, Set

import openpyxl

PACKAGE_DIR = Path(__file__).resolve().parent
DATA_DIR = PACKAGE_DIR / "data"
REPO_ROOT = PACKAGE_DIR.parent
WEB_DATA_DIR = REPO_ROOT / "web" / "data"

SPECIES_CSV = DATA_DIR / "texas_bat_species.csv"
GRTS_CSV = DATA_DIR / "tpwd_grts_species_2026.csv"
WEB_REF_JS = WEB_DATA_DIR / "reference_data.js"

IGNORE_TOKENS = {"NONE", "LISTED", "SAWG", "GRTS", "TPWD", "DATA", "NOTE", "NOTES"}


def load_species_maps() -> tuple[List[Dict[str, str]], Dict[str, Dict[str, str]]]:
    rows: List[Dict[str, str]] = []
    lookup: Dict[str, Dict[str, str]] = {}
    with SPECIES_CSV.open("r", encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            cleaned = {k.strip(): (v or "").strip() for k, v in row.items()}
            rows.append(cleaned)
            for key in [cleaned["kpro_code"], cleaned["nabat_code"]]:
                if key:
                    lookup[key.upper()] = cleaned
            for alias in cleaned.get("aliases", "").split("|"):
                alias = alias.strip().upper()
                if alias:
                    lookup[alias] = cleaned
    return rows, lookup


def parse_codes(raw: object, lookup: Dict[str, Dict[str, str]]) -> List[str]:
    if raw is None:
        return []
    text = str(raw).upper()
    codes: List[str] = []
    seen: Set[str] = set()
    for tok in re.findall(r"\b[A-Z]{4,6}\b", text):
        if tok in IGNORE_TOKENS:
            continue
        info = lookup.get(tok)
        canonical_nabat = info["nabat_code"] if info else tok
        if canonical_nabat not in seen:
            seen.add(canonical_nabat)
            codes.append(canonical_nabat)
    return codes


def format_grts(raw: object) -> str:
    if raw is None:
        return ""
    s = str(raw).strip()
    if not s:
        return ""
    try:
        val = float(s)
        if val.is_integer():
            return str(int(val))
        return s
    except ValueError:
        return s


def extract_grts_csv(xlsx_path: Path) -> List[Dict[str, str]]:
    _, lookup = load_species_maps()
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    grts_rows: List[Dict[str, str]] = []

    for sheet_name in wb.sheetnames:
        if "note" in sheet_name.lower():
            continue
        ws = wb[sheet_name]
        for row in ws.iter_rows(values_only=True):
            if not row or all(cell is None or str(cell).strip() == "" for cell in row):
                continue
            c0 = str(row[0] or "").strip()
            c2 = str(row[2] or "").strip() if len(row) > 2 else ""
            # Skip header row
            if c0.lower() == "chapter" or c2.lower() == "grts":
                continue
            grts_id = format_grts(row[2] if len(row) > 2 else None)
            quadrant = str(row[3] or "").strip().upper() if len(row) > 3 else ""
            if not grts_id and not (len(row) > 5 and row[5]):
                continue

            chapter = c0 or sheet_name.strip()
            county = str(row[1] or "").strip() if len(row) > 1 else ""
            notes = str(row[4] or "").strip() if len(row) > 4 else ""
            sawg = parse_codes(row[5] if len(row) > 5 else None, lookup)
            adds = parse_codes(row[6] if len(row) > 6 else None, lookup)
            subs = parse_codes(row[7] if len(row) > 7 else None, lookup)
            sources = str(row[8] or "").strip() if len(row) > 8 else ""

            final_nabat: List[str] = []
            for code in sawg + adds:
                if code not in subs and code not in final_nabat:
                    final_nabat.append(code)
            final_nabat.sort()

            final_kpro: List[str] = []
            for code in final_nabat:
                info = lookup.get(code)
                kpro = info["kpro_code"] if info else code
                if kpro not in final_kpro:
                    final_kpro.append(kpro)
            final_kpro.sort()

            grts_rows.append(
                {
                    "chapter": chapter,
                    "county": county,
                    "grts_id": grts_id,
                    "quadrant": quadrant,
                    "sawg_species": ", ".join(sawg),
                    "bats_to_add": ", ".join(adds),
                    "bats_to_subtract": ", ".join(subs),
                    "final_nabat_codes": ", ".join(final_nabat),
                    "final_kpro_codes": ", ".join(final_kpro),
                    "sources": sources,
                    "notes": notes,
                }
            )

    DATA_DIR.mkdir(parents=True, exist_ok=True)
    fieldnames = [
        "chapter",
        "county",
        "grts_id",
        "quadrant",
        "sawg_species",
        "bats_to_add",
        "bats_to_subtract",
        "final_nabat_codes",
        "final_kpro_codes",
        "sources",
        "notes",
    ]
    with GRTS_CSV.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(grts_rows)
    return grts_rows


def build_web_bundle() -> None:
    species_rows, _ = load_species_maps()
    grts_rows: List[Dict[str, str]] = []
    if GRTS_CSV.exists():
        with GRTS_CSV.open("r", encoding="utf-8-sig", newline="") as f:
            grts_rows = list(csv.DictReader(f))

    payload = {
        "species": species_rows,
        "grts": grts_rows,
        "sop_version": "TPWD/TMN BAT Project SOP (7.30.2026) — Thresholds Updated 28 May 2026",
    }
    WEB_DATA_DIR.mkdir(parents=True, exist_ok=True)
    js_content = (
        "// Auto-generated from bat_analyzer/data/*.csv — do not edit manually.\n"
        f"window.TX_BAT_REFERENCE = {json.dumps(payload, separators=(',', ':'))};\n"
    )
    WEB_REF_JS.write_text(js_content, encoding="utf-8")


def main(argv: List[str] | None = None) -> int:
    args = argv if argv is not None else sys.argv[1:]
    if args:
        xlsx_path = Path(args[0]).expanduser().resolve()
        rows = extract_grts_csv(xlsx_path)
        print(f"Extracted {len(rows)} GRTS rows to {GRTS_CSV}")
    build_web_bundle()
    print(f"Built web reference bundle at {WEB_REF_JS}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
