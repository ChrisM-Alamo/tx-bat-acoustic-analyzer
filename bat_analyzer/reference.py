"""Reference data loader for Texas bat species and TPWD curated GRTS species lists.

All watchlists and species mappings are loaded dynamically from external CSV files
under ``bat_analyzer/data/`` using ``pathlib.Path`` relative to this module.
"""

from __future__ import annotations

import csv
import warnings
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Sequence

DATA_DIR = Path(__file__).resolve().parent / "data"
DEFAULT_SPECIES_CSV = DATA_DIR / "texas_bat_species.csv"
DEFAULT_GRTS_CSV = DATA_DIR / "tpwd_grts_species_2026.csv"


@dataclass(frozen=True)
class BatSpecies:
    kpro_code: str
    nabat_code: str
    aliases: tuple[str, ...]
    common_name: str
    scientific_name: str
    acoustic_group: str = ""
    curation_note: str = ""


@dataclass(frozen=True)
class GRTSSiteRule:
    chapter: str
    county: str
    grts_id: str
    quadrant: str
    sawg_species: tuple[str, ...]
    bats_to_add: tuple[str, ...]
    bats_to_subtract: tuple[str, ...]
    final_nabat_codes: tuple[str, ...]
    final_kpro_codes: tuple[str, ...]
    sources: str = ""
    notes: str = ""

    @property
    def site_code(self) -> str:
        return f"{self.grts_id}_{self.quadrant}" if self.quadrant else self.grts_id


def _split_csv_codes(value: str) -> tuple[str, ...]:
    if not value:
        return ()
    return tuple(tok.strip().upper() for tok in value.split(",") if tok.strip())


class ReferenceCatalog:
    """In-memory catalog backed by external Texas bat species and TPWD GRTS CSVs."""

    def __init__(
        self,
        species_csv: Optional[Path] = None,
        grts_csv: Optional[Path] = None,
    ) -> None:
        self.species_csv = Path(species_csv) if species_csv else DEFAULT_SPECIES_CSV
        self.grts_csv = Path(grts_csv) if grts_csv else DEFAULT_GRTS_CSV
        self.species_list: List[BatSpecies] = []
        self._by_code: Dict[str, BatSpecies] = {}
        self._by_scientific: Dict[str, BatSpecies] = {}
        self.grts_rows: List[GRTSSiteRule] = []
        self._load_species()
        self._load_grts()

    def _load_species(self) -> None:
        if not self.species_csv.exists():
            warnings.warn(
                f"Bat species reference CSV not found at {self.species_csv}. "
                "Continuing with raw species codes.",
                UserWarning,
                stacklevel=2,
            )
            return
        with self.species_csv.open("r", encoding="utf-8-sig", newline="") as f:
            for row in csv.DictReader(f):
                kpro = (row.get("kpro_code") or "").strip().upper()
                nabat = (row.get("nabat_code") or "").strip().upper()
                aliases = tuple(
                    a.strip().upper()
                    for a in (row.get("aliases") or "").split("|")
                    if a.strip()
                )
                common = (row.get("common_name") or "").strip()
                sci = (row.get("scientific_name") or "").strip()
                group = (row.get("acoustic_group") or "").strip().lower()
                note = (row.get("curation_note") or "").strip()
                if not (kpro or nabat):
                    continue
                sp = BatSpecies(
                    kpro_code=kpro,
                    nabat_code=nabat,
                    aliases=aliases,
                    common_name=common or kpro or nabat,
                    scientific_name=sci,
                    acoustic_group=group,
                    curation_note=note,
                )
                self.species_list.append(sp)
                for key in (kpro, nabat, *aliases):
                    if key:
                        self._by_code[key] = sp
                if sci:
                    self._by_scientific[sci.lower()] = sp

    def _load_grts(self) -> None:
        if not self.grts_csv.exists():
            warnings.warn(
                f"TPWD GRTS species list CSV not found at {self.grts_csv}. "
                "GRTS lookup will be unavailable.",
                UserWarning,
                stacklevel=2,
            )
            return
        with self.grts_csv.open("r", encoding="utf-8-sig", newline="") as f:
            for row in csv.DictReader(f):
                grts_id = (row.get("grts_id") or "").strip()
                if grts_id.endswith(".00"):
                    grts_id = grts_id[:-3]
                elif grts_id.endswith(".0"):
                    grts_id = grts_id[:-2]
                rule = GRTSSiteRule(
                    chapter=(row.get("chapter") or "").strip(),
                    county=(row.get("county") or "").strip(),
                    grts_id=grts_id,
                    quadrant=(row.get("quadrant") or "").strip().upper(),
                    sawg_species=_split_csv_codes(row.get("sawg_species") or ""),
                    bats_to_add=_split_csv_codes(row.get("bats_to_add") or ""),
                    bats_to_subtract=_split_csv_codes(row.get("bats_to_subtract") or ""),
                    final_nabat_codes=_split_csv_codes(row.get("final_nabat_codes") or ""),
                    final_kpro_codes=_split_csv_codes(row.get("final_kpro_codes") or ""),
                    sources=(row.get("sources") or "").strip(),
                    notes=(row.get("notes") or "").strip(),
                )
                self.grts_rows.append(rule)

    def resolve_species(self, code_or_name: str) -> Optional[BatSpecies]:
        token = (code_or_name or "").strip()
        if not token:
            return None
        upper = token.upper()
        if upper in self._by_code:
            return self._by_code[upper]
        return self._by_scientific.get(token.lower())

    def to_kpro_code(self, code: str) -> str:
        sp = self.resolve_species(code)
        return sp.kpro_code if sp else (code or "").strip().upper()

    def to_nabat_code(self, code: str) -> str:
        sp = self.resolve_species(code)
        return sp.nabat_code if sp else (code or "").strip().upper()

    def common_name(self, code: str) -> str:
        sp = self.resolve_species(code)
        return sp.common_name if sp else (code or "").strip()

    def scientific_name(self, code: str) -> str:
        sp = self.resolve_species(code)
        return sp.scientific_name if sp else ""

    def chapters(self) -> List[str]:
        return sorted({r.chapter for r in self.grts_rows if r.chapter})

    def lookup_grts(
        self,
        grts_id: Optional[str] = None,
        quadrant: Optional[str] = None,
        chapter: Optional[str] = None,
    ) -> List[GRTSSiteRule]:
        norm_grts = (grts_id or "").strip()
        if norm_grts.endswith(".00"):
            norm_grts = norm_grts[:-3]
        elif norm_grts.endswith(".0"):
            norm_grts = norm_grts[:-2]
        norm_quad = (quadrant or "").strip().upper()
        norm_chap = (chapter or "").strip().lower()

        matches: List[GRTSSiteRule] = []
        for row in self.grts_rows:
            if norm_chap and norm_chap not in row.chapter.lower():
                continue
            if norm_grts and row.grts_id != norm_grts:
                continue
            if norm_quad and row.quadrant != norm_quad:
                continue
            matches.append(row)
        return matches

    def acoustic_complex_alerts(self, species_codes: Sequence[str]) -> List[str]:
        """Return Dr. Samantha Leivers curation advisories for overlapping bat complexes."""
        resolved = [self.resolve_species(c) for c in species_codes]
        red_bats = sorted(
            {sp.kpro_code for sp in resolved if sp and sp.acoustic_group == "red_bat"}
        )
        yellow_bats = sorted(
            {sp.kpro_code for sp in resolved if sp and sp.acoustic_group == "yellow_bat"}
        )
        alerts: List[str] = []
        if len(red_bats) > 1:
            alerts.append(
                f"Red Bat Complex ({', '.join(red_bats)}): TPWD curation notes advise "
                "grouping overlapping red bats as 'Red Bat' unless calls are manually vetted."
            )
        if len(yellow_bats) > 1:
            alerts.append(
                f"Yellow Bat Complex ({', '.join(yellow_bats)}): TPWD curation notes advise "
                "grouping overlapping yellow bats as 'Yellow Bat' unless calls are manually vetted."
            )
        for sp in resolved:
            if sp and sp.kpro_code == "NYCMAC":
                alerts.append(
                    "Big Free-tailed Bat (NYCMAC): Sporadic TX detections; manual vetting recommended."
                )
                break
        return alerts
