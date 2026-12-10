"""Core Kaleidoscope Pro ingestion, filtering, sorting, and SOP likelihood ranking engine.

Implements the TPWD / Texas Master Naturalist BAT Project Standard Operating Procedure
(SOP 7.30.2026; Likelihood Table updated 28 May 2026):
- Strips NOISE recordings (counted for reporting) while preserving NO ID for NABat upload.
- Parses explicit DATE/TIME or filename timestamps in America/Chicago and computes
  acoustic survey nights (DATE-12: recordings before 12:00 noon belong to the prior night).
- Classifies each species recording into Highly Likely, Likely, Possible, or Need More Data.
- Applies TPWD hierarchical species rollup (each species reported only at its highest tier).
- Exports cleaned, sorted KPro-Viewer-compatible CSV files ready for Kaleidoscope Lite/Pro.
"""

from __future__ import annotations

import csv
import re
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Tuple
from zoneinfo import ZoneInfo

import openpyxl

from .reference import ReferenceCatalog

CHICAGO_TZ = ZoneInfo("America/Chicago")

TIER_HIGHLY_LIKELY = "Highly Likely"
TIER_LIKELY = "Likely"
TIER_POSSIBLE = "Possible"
TIER_NEED_MORE_DATA = "Need More Data"
TIER_NO_ID = "NO ID"
TIER_NOISE = "NOISE"

TIER_ORDER = (
    TIER_HIGHLY_LIKELY,
    TIER_LIKELY,
    TIER_POSSIBLE,
    TIER_NEED_MORE_DATA,
)
TIER_RANK = {tier: idx for idx, tier in enumerate(TIER_ORDER)}

NOISE_TOKENS = {"NOISE"}
NOID_TOKENS = {"NOID", "NO ID", "NO_ID", "NO-ID", "UNKNOWN", ""}

# Filename timestamp patterns: SMU13897_20240619_051206.wav, 20240430_220626T.WAV, etc.
FILENAME_TS_RE = re.compile(r"(20\d{2})(\d{2})(\d{2})[_-](\d{2})(\d{2})(\d{2})")
# GRTS + Quadrant pattern in folder or filename: 75090_SE, 142043.00_SW, 22413 NE, 22413NE
GRTS_QUAD_RE = re.compile(r"\b(\d{4,7})(?:\.00?)?[\s_-]?(NW|NE|SW|SE)\b", re.IGNORECASE)


@dataclass(frozen=True)
class SOPThresholds:
    """TPWD BAT Project presence-likelihood thresholds (updated 28 May 2026)."""

    highly_likely_min_pulses: int = 15
    highly_likely_min_ratio: float = 0.860
    likely_min_pulses: int = 15
    likely_min_ratio: float = 0.750
    possible_min_pulses: int = 5
    possible_min_ratio: float = 0.600
    # When True (default), recordings with >=15 pulses and match ratio 0.600-0.749
    # are classified as Possible rather than dropping below 5-14 pulse calls into NMD.
    inclusive_high_pulse_possible: bool = True


@dataclass
class BatRecording:
    """Normalized representation of a single Kaleidoscope Pro output row."""

    raw_row: Dict[str, str]
    folder: str
    in_file: str
    out_file_fs: str
    out_file_zc: str
    raw_auto_id: str
    auto_id: str  # Canonical 6-letter KPro code, "NO ID", or "NOISE"
    pulses: int
    matching: int
    match_ratio: float
    manual_id: str
    recorded_at: Optional[datetime]  # America/Chicago timezone-aware
    survey_night: Optional[date]  # DATE-12 acoustic night (noon-to-noon)
    tier: str
    source_file: str = ""

    @property
    def is_noise(self) -> bool:
        return self.tier == TIER_NOISE

    @property
    def is_no_id(self) -> bool:
        return self.tier == TIER_NO_ID

    @property
    def is_species_id(self) -> bool:
        return self.tier in TIER_RANK

    @property
    def meets_primary_criteria(self) -> bool:
        """TPWD Summary Report Column B: Both >= 15 pulses AND >= 0.860 match ratio."""
        return self.tier == TIER_HIGHLY_LIKELY


@dataclass
class LandownerInfo:
    """Optional site / landowner metadata for TPWD Summary & Landowner reports."""

    week_number: Optional[int] = None
    landowner_name: str = ""
    title: str = ""
    grts_id: str = ""
    quadrant: str = ""
    place_name: str = ""
    address: str = ""
    chapter_name: str = ""
    analyst_names: str = ""
    species_tested: List[str] = field(default_factory=list)

    @property
    def site_label(self) -> str:
        if self.grts_id and self.quadrant:
            return f"{self.grts_id}_{self.quadrant.upper()}"
        return self.grts_id or self.place_name or self.landowner_name or "Unknown_Site"


@dataclass
class SpeciesStats:
    """Per-species aggregate metrics within a site/week analysis."""

    kpro_code: str
    nabat_code: str
    common_name: str
    scientific_name: str
    highest_tier: str
    total_files: int
    highly_likely_files: int
    likely_files: int
    possible_files: int
    nmd_files: int
    max_pulses: int
    max_match_ratio: float
    manual_vetted_files: int = 0


@dataclass
class SiteAnalysis:
    """Aggregated TPWD SOP analysis for a single deployment site or sampling week."""

    site_id: str
    label: str
    start_date: Optional[date]
    end_date: Optional[date]
    recordings: List[BatRecording]
    headers: List[str]
    thresholds: SOPThresholds
    landowner: LandownerInfo = field(default_factory=LandownerInfo)
    species_tested: List[str] = field(default_factory=list)
    curation_alerts: List[str] = field(default_factory=list)

    @property
    def total_rows(self) -> int:
        return len(self.recordings)

    @property
    def noise_count(self) -> int:
        return sum(1 for r in self.recordings if r.is_noise)

    @property
    def no_id_count(self) -> int:
        return sum(1 for r in self.recordings if r.is_no_id)

    @property
    def species_recordings(self) -> List[BatRecording]:
        return [r for r in self.recordings if r.is_species_id]

    @property
    def non_noise_recordings(self) -> List[BatRecording]:
        return [r for r in self.recordings if not r.is_noise]

    @property
    def met_criteria_count(self) -> int:
        """Recordings meeting Highly Likely criteria (>=15 pulses & >=0.860 ratio)."""
        return sum(1 for r in self.recordings if r.meets_primary_criteria)

    @property
    def did_not_meet_criteria_count(self) -> int:
        """Species-identified recordings below Highly Likely criteria."""
        return sum(
            1
            for r in self.recordings
            if r.is_species_id and not r.meets_primary_criteria
        )

    def species_breakdown(
        self, catalog: Optional[ReferenceCatalog] = None
    ) -> Dict[str, SpeciesStats]:
        cat = catalog or ReferenceCatalog()
        grouped: Dict[str, List[BatRecording]] = defaultdict(list)
        for rec in self.species_recordings:
            grouped[rec.auto_id].append(rec)

        result: Dict[str, SpeciesStats] = {}
        for code, recs in sorted(grouped.items()):
            best_tier = min((r.tier for r in recs), key=lambda t: TIER_RANK[t])
            result[code] = SpeciesStats(
                kpro_code=code,
                nabat_code=cat.to_nabat_code(code),
                common_name=cat.common_name(code),
                scientific_name=cat.scientific_name(code),
                highest_tier=best_tier,
                total_files=len(recs),
                highly_likely_files=sum(1 for r in recs if r.tier == TIER_HIGHLY_LIKELY),
                likely_files=sum(1 for r in recs if r.tier == TIER_LIKELY),
                possible_files=sum(1 for r in recs if r.tier == TIER_POSSIBLE),
                nmd_files=sum(1 for r in recs if r.tier == TIER_NEED_MORE_DATA),
                max_pulses=max(r.pulses for r in recs),
                max_match_ratio=max(r.match_ratio for r in recs),
                manual_vetted_files=sum(1 for r in recs if r.manual_id),
            )
        return result

    def hierarchical_tiers(
        self, catalog: Optional[ReferenceCatalog] = None
    ) -> Dict[str, List[SpeciesStats]]:
        """Group species strictly by their highest achieved tier (TPWD hierarchy rule)."""
        tiers: Dict[str, List[SpeciesStats]] = {t: [] for t in TIER_ORDER}
        for stats in self.species_breakdown(catalog).values():
            tiers[stats.highest_tier].append(stats)
        for t in TIER_ORDER:
            tiers[t].sort(key=lambda s: s.kpro_code)
        return tiers

    @property
    def date_range_str(self) -> str:
        if self.start_date and self.end_date:
            if self.start_date == self.end_date:
                return self.start_date.strftime("%b %d, %Y")
            if self.start_date.year == self.end_date.year:
                if self.start_date.month == self.end_date.month:
                    return (
                        f"{self.start_date.strftime('%b %d')}-"
                        f"{self.end_date.strftime('%d, %Y')}"
                    )
                return (
                    f"{self.start_date.strftime('%b %d')} - "
                    f"{self.end_date.strftime('%b %d, %Y')}"
                )
            return (
                f"{self.start_date.strftime('%b %d, %Y')} - "
                f"{self.end_date.strftime('%b %d, %Y')}"
            )
        return "Dates not detected"


def extract_grts_quad(text: str) -> Tuple[str, str]:
    """Extract (grts_id, quadrant) from a folder path or file name if present."""
    match = GRTS_QUAD_RE.search(text or "")
    if not match:
        return "", ""
    return match.group(1), match.group(2).upper()


def _norm_header(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", (name or "").strip().lower())


def _pick_col(headers: Sequence[str], candidates: Sequence[str]) -> Optional[str]:
    norm_map = {_norm_header(h): h for h in headers}
    for cand in candidates:
        nc = _norm_header(cand)
        if nc in norm_map:
            return norm_map[nc]
    return None


def _safe_int(value: object) -> int:
    if value is None:
        return 0
    s = str(value).strip()
    if not s:
        return 0
    try:
        return int(round(float(s)))
    except ValueError:
        return 0


def _safe_float(value: object) -> float:
    if value is None:
        return 0.0
    s = str(value).strip().rstrip("%")
    if not s:
        return 0.0
    try:
        val = float(s)
        if str(value).strip().endswith("%") and val > 1.0:
            val /= 100.0
        return val
    except ValueError:
        return 0.0


def _parse_date_str(val: str) -> Optional[date]:
    s = (val or "").strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y", "%Y/%m/%d", "%Y%m%d"):
        try:
            return datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


def _parse_time_str(val: str) -> Optional[time]:
    s = (val or "").strip()
    if not s:
        return None
    for fmt in ("%H:%M:%S", "%H:%M", "%I:%M:%S %p", "%I:%M %p"):
        try:
            return datetime.strptime(s, fmt).time()
        except ValueError:
            continue
    return None


def parse_recording_datetime(
    row: Dict[str, str],
    date_col: Optional[str],
    time_col: Optional[str],
    date12_col: Optional[str],
    in_file: str,
) -> Tuple[Optional[datetime], Optional[date]]:
    """Parse recording timestamp in America/Chicago and acoustic survey night (DATE-12)."""
    parsed_dt: Optional[datetime] = None
    explicit_date12: Optional[date] = None

    if date12_col and row.get(date12_col):
        explicit_date12 = _parse_date_str(row[date12_col])

    raw_date = row.get(date_col, "") if date_col else ""
    raw_time = row.get(time_col, "") if time_col else ""
    d_obj = _parse_date_str(raw_date)
    t_obj = _parse_time_str(raw_time)

    if d_obj and t_obj:
        parsed_dt = datetime.combine(d_obj, t_obj, tzinfo=CHICAGO_TZ)
    elif d_obj:
        parsed_dt = datetime.combine(d_obj, time(0, 0), tzinfo=CHICAGO_TZ)

    # Fallback: parse timestamp embedded in WAV filename (e.g., SMU13897_20240619_051206.wav)
    if parsed_dt is None and in_file:
        m = FILENAME_TS_RE.search(in_file)
        if m:
            try:
                parsed_dt = datetime(
                    int(m.group(1)),
                    int(m.group(2)),
                    int(m.group(3)),
                    int(m.group(4)),
                    int(m.group(5)),
                    int(m.group(6)),
                    tzinfo=CHICAGO_TZ,
                )
            except ValueError:
                parsed_dt = None

    if explicit_date12 is not None:
        survey_night = explicit_date12
    elif parsed_dt is not None:
        # Acoustic night (DATE-12): midnight through 11:59 AM belongs to previous night
        survey_night = (parsed_dt - timedelta(hours=12)).date()
    else:
        survey_night = None

    return parsed_dt, survey_night


def normalize_auto_id(raw_value: str, catalog: Optional[ReferenceCatalog] = None) -> str:
    token = (raw_value or "").strip()
    upper = token.upper()
    if upper in NOISE_TOKENS:
        return TIER_NOISE
    if upper in NOID_TOKENS:
        return TIER_NO_ID
    if catalog is not None:
        return catalog.to_kpro_code(upper)
    return upper


def classify_recording(
    auto_id: str,
    pulses: int,
    match_ratio: float,
    thresholds: Optional[SOPThresholds] = None,
) -> str:
    """Classify a single recording according to TPWD BAT Project SOP (28 May 2026)."""
    th = thresholds or SOPThresholds()
    upper = (auto_id or "").strip().upper()
    if upper in NOISE_TOKENS:
        return TIER_NOISE
    if upper in NOID_TOKENS:
        return TIER_NO_ID

    if pulses >= th.highly_likely_min_pulses and match_ratio >= th.highly_likely_min_ratio:
        return TIER_HIGHLY_LIKELY
    if pulses >= th.likely_min_pulses and match_ratio >= th.likely_min_ratio:
        return TIER_LIKELY
    if pulses >= th.possible_min_pulses and match_ratio >= th.possible_min_ratio:
        if th.inclusive_high_pulse_possible or pulses < th.likely_min_pulses:
            return TIER_POSSIBLE
    return TIER_NEED_MORE_DATA


def read_kpro_table(file_path: Path) -> Tuple[List[str], List[Dict[str, str]]]:
    """Read a Kaleidoscope Pro id.csv or Excel (.xlsx/.xlsm) output table."""
    path = Path(file_path)
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        ws = wb.active
        rows_iter = ws.iter_rows(values_only=True)
        raw_headers = next(rows_iter, None)
        if not raw_headers:
            wb.close()
            return [], []
        headers = [str(h).strip() if h is not None else f"Col{i+1}" for i, h in enumerate(raw_headers)]
        rows: List[Dict[str, str]] = []
        for raw_row in rows_iter:
            if raw_row is None or all(v is None or str(v).strip() == "" for v in raw_row):
                continue
            row_dict: Dict[str, str] = {}
            for idx, h in enumerate(headers):
                val = raw_row[idx] if idx < len(raw_row) else None
                if isinstance(val, datetime):
                    row_dict[h] = val.strftime("%Y-%m-%d %H:%M:%S")
                elif isinstance(val, date):
                    row_dict[h] = val.strftime("%Y-%m-%d")
                elif val is None:
                    row_dict[h] = ""
                else:
                    row_dict[h] = str(val).strip()
            rows.append(row_dict)
        wb.close()
        return headers, rows

    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        headers = [h.strip() for h in (reader.fieldnames or []) if h is not None]
        rows = []
        for row in reader:
            cleaned = {k.strip(): (v or "").strip() for k, v in row.items() if k is not None}
            if any(cleaned.values()):
                rows.append(cleaned)
        return headers, rows


def read_idsummary_species(idsummary_path: Path, catalog: Optional[ReferenceCatalog] = None) -> List[str]:
    """Extract the list of 6-letter species codes tested from KPro's idsummary.csv."""
    path = Path(idsummary_path)
    if not path.exists():
        return []
    cat = catalog or ReferenceCatalog()
    headers, rows = read_kpro_table(path)
    if not headers:
        return []

    found: List[str] = []
    # KPro idsummary.csv either lists species codes as column headers (wide format)
    # or under a SPECIES / AUTO ID column (tall format).
    skip = {
        "FOLDER",
        "INDIR",
        "OUTDIR",
        "DATE",
        "DATE12",
        "TOTAL",
        "NOID",
        "NOISE",
        "FILES",
        "SITE",
        "SPECIES",
    }
    for h in headers:
        norm = _norm_header(h).upper()
        if norm in skip:
            continue
        sp = cat.resolve_species(h.strip())
        if sp and sp.kpro_code not in found:
            found.append(sp.kpro_code)

    if not found:
        sp_col = _pick_col(headers, ["AUTO ID*", "AUTO ID", "SPECIES", "Audio ID"])
        if sp_col:
            for row in rows:
                sp = cat.resolve_species(row.get(sp_col, ""))
                if sp and sp.kpro_code not in found:
                    found.append(sp.kpro_code)
    return sorted(found)


def load_recordings(
    file_path: Path,
    thresholds: Optional[SOPThresholds] = None,
    catalog: Optional[ReferenceCatalog] = None,
) -> Tuple[List[str], List[BatRecording]]:
    """Load and classify all rows from a KPro CSV or Excel file."""
    path = Path(file_path)
    th = thresholds or SOPThresholds()
    cat = catalog or ReferenceCatalog()
    headers, raw_rows = read_kpro_table(path)
    if not headers:
        return [], []

    folder_col = _pick_col(headers, ["FOLDER", "Folder", "INDIR"])
    in_file_col = _pick_col(headers, ["IN FILE", "In File", "Audio Recording Name", "FILENAME"])
    out_fs_col = _pick_col(headers, ["OUT FILE FS", "Out Files", "OUT FILE"])
    out_zc_col = _pick_col(headers, ["OUT FILE ZC", "Out File ZC"])
    auto_id_col = _pick_col(headers, ["AUTO ID*", "AUTO ID", "Audio ID", "AUTO_ID", "SPECIES"])
    pulses_col = _pick_col(headers, ["PULSES", "Pulses", "N"])
    matching_col = _pick_col(headers, ["MATCHING", "Matching"])
    ratio_col = _pick_col(headers, ["MATCH RATIO", "Match Ratio", "MATCH_RATIO"])
    manual_col = _pick_col(headers, ["MANUAL ID", "Manual ID", "MANUAL_ID"])
    date_col = _pick_col(headers, ["DATE", "Date", "Audio Recording Date"])
    time_col = _pick_col(headers, ["TIME", "Time", "Audio Recording Time"])
    date12_col = _pick_col(headers, ["DATE-12", "DATE 12", "Date-12"])

    recordings: List[BatRecording] = []
    for row in raw_rows:
        folder = row.get(folder_col, "") if folder_col else ""
        in_file = row.get(in_file_col, "") if in_file_col else ""
        out_fs = row.get(out_fs_col, "") if out_fs_col else ""
        out_zc = row.get(out_zc_col, "") if out_zc_col else ""
        raw_auto = row.get(auto_id_col, "") if auto_id_col else ""
        auto_id = normalize_auto_id(raw_auto, cat)
        pulses = _safe_int(row.get(pulses_col, "")) if pulses_col else 0
        matching = _safe_int(row.get(matching_col, "")) if matching_col else 0
        match_ratio = _safe_float(row.get(ratio_col, "")) if ratio_col else 0.0
        manual_id = (row.get(manual_col, "") if manual_col else "").strip()
        recorded_at, survey_night = parse_recording_datetime(
            row, date_col, time_col, date12_col, in_file or out_fs
        )
        tier = classify_recording(auto_id, pulses, match_ratio, th)
        recordings.append(
            BatRecording(
                raw_row=row,
                folder=folder,
                in_file=in_file,
                out_file_fs=out_fs,
                out_file_zc=out_zc,
                raw_auto_id=raw_auto,
                auto_id=auto_id,
                pulses=pulses,
                matching=matching,
                match_ratio=match_ratio,
                manual_id=manual_id,
                recorded_at=recorded_at,
                survey_night=survey_night,
                tier=tier,
                source_file=str(path),
            )
        )
    return headers, recordings


def split_recordings_by_session(
    recordings: Sequence[BatRecording],
    max_gap_days: int = 2,
    split_mode: str = "single",
) -> List[Tuple[str, List[BatRecording]]]:
    """Group recordings into one site or split multi-week spreadsheets automatically.

    ``split_mode`` options:
    - ``"single"``: keep all recordings together as one site/deployment.
    - ``"week"``: split by ISO Monday–Sunday sampling week of ``survey_night`` (DATE-12).
    - ``"gap"``: split whenever consecutive survey nights have a gap > ``max_gap_days``.
    """
    if not recordings:
        return []
    if split_mode == "single":
        return [("All_Recordings", list(recordings))]

    if split_mode == "week":
        buckets: Dict[str, List[BatRecording]] = defaultdict(list)
        for rec in recordings:
            if rec.survey_night is None:
                buckets["Undated"].append(rec)
            else:
                monday = rec.survey_night - timedelta(days=rec.survey_night.weekday())
                friday = monday + timedelta(days=4)
                key = f"Week_{monday.strftime('%Y%m%d')}_to_{friday.strftime('%Y%m%d')}"
                buckets[key].append(rec)
        return sorted(buckets.items(), key=lambda item: item[0])

    if split_mode == "gap":
        dated = [r for r in recordings if r.survey_night is not None]
        undated = [r for r in recordings if r.survey_night is None]
        dated.sort(key=lambda r: r.survey_night)  # type: ignore[arg-type]
        sessions: List[List[BatRecording]] = []
        for rec in dated:
            if not sessions:
                sessions.append([rec])
            else:
                prev_night = sessions[-1][-1].survey_night
                assert prev_night is not None and rec.survey_night is not None
                if (rec.survey_night - prev_night).days > max_gap_days:
                    sessions.append([rec])
                else:
                    sessions[-1].append(rec)
        result: List[Tuple[str, List[BatRecording]]] = []
        for idx, group in enumerate(sessions, start=1):
            d0 = group[0].survey_night
            d1 = group[-1].survey_night
            assert d0 is not None and d1 is not None
            label = f"Session_{idx}_{d0.strftime('%Y%m%d')}_to_{d1.strftime('%Y%m%d')}"
            result.append((label, group))
        if undated:
            result.append(("Undated", undated))
        return result

    raise ValueError(f"Unsupported split_mode: {split_mode}")


def analyze_file(
    file_path: Path,
    thresholds: Optional[SOPThresholds] = None,
    catalog: Optional[ReferenceCatalog] = None,
    landowner: Optional[LandownerInfo] = None,
    split_mode: str = "single",
) -> List[SiteAnalysis]:
    """Analyze a single KPro id.csv / Excel file into one or more SiteAnalysis objects."""
    path = Path(file_path)
    th = thresholds or SOPThresholds()
    cat = catalog or ReferenceCatalog()
    headers, recordings = load_recordings(path, th, cat)

    # Check for sibling idsummary.csv
    idsummary_path = path.parent / "idsummary.csv"
    species_tested = read_idsummary_species(idsummary_path, cat)

    # Infer GRTS_QUAD from path or folder name if not explicitly provided
    grts_id, quad = extract_grts_quad(str(path))
    if not grts_id and recordings:
        for rec in recordings:
            g, q = extract_grts_quad(f"{rec.folder} {rec.in_file}")
            if g:
                grts_id, quad = g, q
                break

    if not species_tested and grts_id:
        rules = cat.lookup_grts(grts_id=grts_id, quadrant=quad or None)
        if rules:
            species_tested = list(rules[0].final_kpro_codes)

    groups = split_recordings_by_session(recordings, split_mode=split_mode)
    analyses: List[SiteAnalysis] = []

    for idx, (group_name, group_recs) in enumerate(groups, start=1):
        nights = [r.survey_night for r in group_recs if r.survey_night is not None]
        start_d = min(nights) if nights else None
        end_d = max(nights) if nights else None

        lo = LandownerInfo(
            week_number=(landowner.week_number if landowner and landowner.week_number is not None else idx),
            landowner_name=landowner.landowner_name if landowner else "",
            title=landowner.title if landowner else "",
            grts_id=(landowner.grts_id if landowner and landowner.grts_id else grts_id),
            quadrant=(landowner.quadrant if landowner and landowner.quadrant else quad),
            place_name=landowner.place_name if landowner else "",
            address=landowner.address if landowner else "",
            chapter_name=landowner.chapter_name if landowner else "",
            analyst_names=landowner.analyst_names if landowner else "",
            species_tested=(
                list(landowner.species_tested)
                if landowner and landowner.species_tested
                else list(species_tested)
            ),
        )

        site_id = lo.site_label
        if len(groups) > 1:
            site_id = f"{site_id}_{group_name}" if lo.grts_id else group_name
        label = group_name if len(groups) > 1 else lo.site_label

        sp_codes = sorted({r.auto_id for r in group_recs if r.is_species_id})
        alerts = cat.acoustic_complex_alerts(sp_codes)

        analyses.append(
            SiteAnalysis(
                site_id=site_id,
                label=label,
                start_date=start_d,
                end_date=end_d,
                recordings=group_recs,
                headers=headers,
                thresholds=th,
                landowner=lo,
                species_tested=lo.species_tested,
                curation_alerts=alerts,
            )
        )
    return analyses


def discover_kpro_inputs(root_path: Path) -> List[Path]:
    """Find KPro id.csv (or .xlsx) files inside a single file or season folder."""
    path = Path(root_path)
    if path.is_file():
        return [path]
    found: List[Path] = []
    for candidate in sorted(path.rglob("id.csv")):
        if "_CLEANED" not in candidate.parent.name.upper():
            found.append(candidate)
    if not found:
        for ext in ("*.csv", "*.xlsx"):
            for candidate in sorted(path.rglob(ext)):
                name_low = candidate.name.lower()
                if any(skip in name_low for skip in ("idsummary", "meta", "summary_report", "cleaned")):
                    continue
                found.append(candidate)
    return found


def sort_recordings_for_review(
    recordings: Iterable[BatRecording],
    sort_by_date_first: bool = False,
) -> List[BatRecording]:
    """Sort non-noise recordings per SOP Appendix 7 Steps 18–20 / 28–32.

    - Single-site review (default): AUTO ID A→Z (NO ID last), MATCH RATIO desc, PULSES desc.
    - Multi-week review (``sort_by_date_first=True``): DATE asc, AUTO ID A→Z, MATCH RATIO desc.
    """
    non_noise = [r for r in recordings if not r.is_noise]

    def _key(r: BatRecording) -> tuple:
        id_sort = ("~" if r.is_no_id else r.auto_id)
        if sort_by_date_first:
            dt_sort = r.recorded_at.isoformat() if r.recorded_at else "9999-99-99"
            return (dt_sort, id_sort, -r.match_ratio, -r.pulses, r.in_file)
        return (id_sort, -r.match_ratio, -r.pulses, r.in_file)

    return sorted(non_noise, key=_key)


def export_cleaned_csv(
    analysis: SiteAnalysis,
    output_path: Path,
    sort_by_date_first: bool = False,
    include_sop_tier_column: bool = False,
) -> Path:
    """Write a cleaned, sorted, KPro-Viewer-compatible CSV (NOISE removed, NO ID kept)."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    sorted_recs = sort_recordings_for_review(
        analysis.recordings, sort_by_date_first=sort_by_date_first
    )

    headers = list(analysis.headers)
    if not headers:
        headers = [
            "FOLDER",
            "IN FILE",
            "OUT FILE FS",
            "OUT FILE ZC",
            "AUTO ID*",
            "PULSES",
            "MATCHING",
            "MATCH RATIO",
            "MANUAL ID",
        ]
    if include_sop_tier_column and "SOP_LIKELIHOOD" not in headers:
        headers.append("SOP_LIKELIHOOD")
    if include_sop_tier_column and "SURVEY_NIGHT" not in headers:
        headers.append("SURVEY_NIGHT")

    with out.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=headers, extrasaction="ignore")
        writer.writeheader()
        for rec in sorted_recs:
            row = dict(rec.raw_row)
            if include_sop_tier_column:
                row["SOP_LIKELIHOOD"] = rec.tier
                row["SURVEY_NIGHT"] = rec.survey_night.isoformat() if rec.survey_night else ""
            writer.writerow(row)
    return out
