"""Cross-platform disk & Kaleidoscope Pro CLI automation workflows.

Handles everything outside pure CSV/Excel post-processing:
1. Safe SD card staging (copying WAV/WAC files off SD cards into GRTS_QUAD folders,
   skipping macOS `._*` temp files).
2. NABat WAV filename standardization (`GRTSID_SITENAME_YYYYMMDD_HHMMSS.wav`).
3. Safe NOISE WAV file cleanup (cross-platform replacement for the Windows app's
   Delete Noise Files tool AND the SOP's manual R script — supports Dry-Run,
   safe quarantine, or permanent deletion).
4. Kaleidoscope Pro CLI (`kaleidoscope-cli`) auto-detection and unattended batch
   script + `settings.ini` generation pre-populated with TPWD's curated GRTS
   species list.
"""

from __future__ import annotations

import os
import platform
import shutil
import subprocess
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from .core import FILENAME_TS_RE, extract_grts_quad, load_recordings
from .reference import GRTSSiteRule, ReferenceCatalog


@dataclass
class NoiseCleanupPlan:
    """Preview of all NOISE audio files, NOISE/ folders, and macOS dot-files."""

    noise_wav_files: List[Path] = field(default_factory=list)
    noise_directories: List[Path] = field(default_factory=list)
    dot_underscore_files: List[Path] = field(default_factory=list)
    missing_from_disk: List[str] = field(default_factory=list)

    @property
    def total_files(self) -> int:
        return len(self.noise_wav_files) + len(self.dot_underscore_files)

    @property
    def total_bytes(self) -> int:
        total = 0
        for p in self.noise_wav_files + self.dot_underscore_files:
            try:
                if p.exists():
                    total += p.stat().st_size
            except OSError:
                pass
        for d in self.noise_directories:
            if d.exists():
                for sub in d.rglob("*"):
                    if sub.is_file():
                        try:
                            total += sub.stat().st_size
                        except OSError:
                            pass
        return total


def plan_noise_cleanup(
    wav_root: Path,
    kpro_id_csv: Optional[Path] = None,
) -> NoiseCleanupPlan:
    """Build a safe dry-run plan of NOISE WAVs, NOISE/ dirs, and `._*` files."""
    wav_dir = Path(wav_root)
    plan = NoiseCleanupPlan()
    if not wav_dir.exists():
        return plan

    # 1. Index all audio files under wav_root by lowercase filename
    disk_index: Dict[str, List[Path]] = {}
    for p in wav_dir.rglob("*"):
        if p.is_dir() and p.name.upper() == "NOISE":
            plan.noise_directories.append(p)
            continue
        if not p.is_file():
            continue
        if p.name.startswith("._"):
            plan.dot_underscore_files.append(p)
            continue
        if p.suffix.lower() in {".wav", ".wac", ".zc"}:
            disk_index.setdefault(p.name.lower(), []).append(p)

    # 2. Match NOISE rows from KPro id.csv if provided
    if kpro_id_csv and Path(kpro_id_csv).exists():
        _, recs = load_recordings(Path(kpro_id_csv))
        seen: set[Path] = set()
        for rec in recs:
            if not rec.is_noise:
                continue
            candidates = [rec.in_file, rec.out_file_fs, rec.out_file_zc]
            matched_any = False
            for name in candidates:
                base = Path(name).name.lower() if name else ""
                if not base:
                    continue
                for hit in disk_index.get(base, []):
                    matched_any = True
                    if hit not in seen:
                        seen.add(hit)
                        plan.noise_wav_files.append(hit)
            if not matched_any and rec.in_file:
                plan.missing_from_disk.append(rec.in_file)

    return plan


def execute_noise_cleanup(
    plan: NoiseCleanupPlan,
    quarantine_dir: Optional[Path] = None,
    dry_run: bool = True,
) -> Dict[str, int]:
    """Execute a NoiseCleanupPlan (dry-run, move to quarantine, or permanently delete)."""
    counts = {
        "wavs_processed": 0,
        "dot_files_processed": 0,
        "noise_dirs_processed": 0,
    }
    if dry_run:
        counts["wavs_processed"] = len(plan.noise_wav_files)
        counts["dot_files_processed"] = len(plan.dot_underscore_files)
        counts["noise_dirs_processed"] = len(plan.noise_directories)
        return counts

    q_dir = Path(quarantine_dir) if quarantine_dir else None
    if q_dir:
        q_dir.mkdir(parents=True, exist_ok=True)

    for p in plan.noise_wav_files:
        if not p.exists():
            continue
        if q_dir:
            dest = q_dir / p.name
            if dest.exists():
                dest = q_dir / f"{p.parent.name}_{p.name}"
            shutil.move(str(p), str(dest))
        else:
            p.unlink()
        counts["wavs_processed"] += 1

    for p in plan.dot_underscore_files:
        if not p.exists():
            continue
        p.unlink()
        counts["dot_files_processed"] += 1

    for d in sorted(plan.noise_directories, key=lambda x: len(x.parts), reverse=True):
        if not d.exists():
            continue
        if q_dir:
            dest = q_dir / f"NOISE_DIR_{d.parent.name}"
            if dest.exists():
                shutil.rmtree(dest)
            shutil.move(str(d), str(dest))
        else:
            shutil.rmtree(d)
        counts["noise_dirs_processed"] += 1

    return counts


def stage_sd_card(
    sd_source_dir: Path,
    dest_root: Path,
    grts_id: str,
    quadrant: str,
    dry_run: bool = False,
) -> Tuple[Path, List[Path]]:
    """Safely copy WAV/WAC audio files off an SD card into a GRTS_QUAD folder.

    Never modifies or deletes anything on the SD card and ignores macOS `._*` files.
    """
    src = Path(sd_source_dir)
    site_folder = f"{grts_id.strip()}_{quadrant.strip().upper()}" if quadrant else grts_id.strip()
    dest_dir = Path(dest_root) / site_folder

    audio_files = sorted(
        p
        for p in src.rglob("*")
        if p.is_file()
        and not p.name.startswith("._")
        and p.suffix.lower() in {".wav", ".wac", ".zc"}
    )
    if dry_run:
        return dest_dir, audio_files

    dest_dir.mkdir(parents=True, exist_ok=True)
    copied: List[Path] = []
    for src_file in audio_files:
        target = dest_dir / src_file.name
        if target.exists() and target.stat().st_size == src_file.stat().st_size:
            copied.append(target)
            continue
        shutil.copy2(src_file, target)
        copied.append(target)
    return dest_dir, copied


def plan_nabat_renames(
    wav_dir: Path,
    grts_id: str,
    site_name: str,
) -> List[Tuple[Path, Path]]:
    """Preview NABat-compliant renames: ``GRTSID_SITENAME_YYYYMMDD_HHMMSS.wav``."""
    directory = Path(wav_dir)
    clean_grts = grts_id.strip().replace(".00", "")
    clean_site = "".join(
        ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in site_name.strip()
    ).strip("_")
    if not clean_grts or not clean_site:
        raise ValueError("Both grts_id and site_name are required for NABat renaming.")

    renames: List[Tuple[Path, Path]] = []
    for p in sorted(directory.rglob("*")):
        if not p.is_file() or p.name.startswith("._"):
            continue
        if p.suffix.lower() not in {".wav", ".zc"}:
            continue
        m = FILENAME_TS_RE.search(p.name)
        if not m:
            continue
        stamp = f"{m.group(1)}{m.group(2)}{m.group(3)}_{m.group(4)}{m.group(5)}{m.group(6)}"
        new_name = f"{clean_grts}_{clean_site}_{stamp}{p.suffix.lower()}"
        target = p.with_name(new_name)
        if target != p:
            renames.append((p, target))
    return renames


def execute_nabat_renames(
    renames: Sequence[Tuple[Path, Path]],
    dry_run: bool = True,
) -> int:
    """Execute planned NABat WAV renames safely (never overwriting existing files)."""
    if dry_run:
        return len(renames)
    done = 0
    for src, dst in renames:
        if not src.exists() or dst.exists():
            continue
        src.rename(dst)
        done += 1
    return done


def find_kaleidoscope_cli() -> Optional[Path]:
    """Auto-detect Wildlife Acoustics `kaleidoscope-cli` on Windows, macOS, or Linux."""
    on_path = shutil.which("kaleidoscope-cli") or shutil.which("kaleidoscope-cli.exe")
    if on_path:
        return Path(on_path)

    system = platform.system().lower()
    candidates: List[Path] = []
    if system == "windows":
        candidates.extend(
            [
                Path(r"C:\Program Files (x86)\Wildlife Acoustics\kaleidoscope\kaleidoscope-cli.exe"),
                Path(r"C:\Program Files\Wildlife Acoustics\kaleidoscope\kaleidoscope-cli.exe"),
            ]
        )
    elif system == "darwin":
        candidates.extend(
            [
                Path("/Applications/Kaleidoscope.app/Contents/MacOS/kaleidoscope-cli"),
                Path.home() / "Applications/Kaleidoscope.app/Contents/MacOS/kaleidoscope-cli",
            ]
        )
    else:
        candidates.extend(
            [
                Path("/usr/local/bin/kaleidoscope-cli"),
                Path("/usr/bin/kaleidoscope-cli"),
                Path("/opt/kaleidoscope/kaleidoscope-cli"),
            ]
        )
    for c in candidates:
        if c.exists():
            return c
    return None


def generate_kpro_batch_bundle(
    input_wav_dir: Path,
    output_kpro_dir: Path,
    species_kpro_codes: Sequence[str],
    output_script_dir: Path,
    site_label: str = "",
    delete_noise_in_kpro: bool = False,
) -> Dict[str, Path]:
    """Generate a KPro species checklist + Windows (.bat) and macOS/Linux (.sh) CLI launchers.

    Note: Running Bat Auto-ID via ``kaleidoscope-cli`` requires an active Kaleidoscope Pro
    license (e.g., checked out from the TNT KPro Library). Kaleidoscope Lite (free) cannot
    execute Auto-ID for Bats, though it can open the resulting ``id.csv`` for manual vetting.
    """
    in_dir = Path(input_wav_dir)
    out_dir = Path(output_kpro_dir)
    script_dir = Path(output_script_dir)
    script_dir.mkdir(parents=True, exist_ok=True)

    label = site_label or in_dir.name
    codes = sorted({c.strip().upper() for c in species_kpro_codes if c.strip()})
    codes_csv = ",".join(codes)

    # Settings template compatible with Kaleidoscope Pro CLI / GUI Load Settings
    ini_path = script_dir / f"{label}_kpro_settings.ini"
    ini_content = "\n".join(
        [
            "# Wildlife Acoustics Kaleidoscope Pro Settings Reference",
            f"# Generated for Site: {label}",
            "# Load in Kaleidoscope Pro (File -> Load Settings) or pass to kaleidoscope-cli.",
            "[Batch]",
            f"InputDirectory={in_dir}",
            f"OutputDirectory={out_dir}",
            "IncludeSubdirectories=1",
            "OutputWav=1",
            "CreateSubdirectories=Nightly",
            f"DeleteNoise={1 if delete_noise_in_kpro else 0}",
            "",
            "[AutoID]",
            "Classifier=Bats of North America",
            "Sensitivity=0",
            f"Species={codes_csv}",
            "",
        ]
    )
    ini_path.write_text(ini_content, encoding="utf-8")

    # Windows .bat script
    bat_path = script_dir / f"run_kpro_{label}.bat"
    bat_content = "\r\n".join(
        [
            "@echo off",
            "setlocal",
            f"echo === Running Kaleidoscope Pro CLI for {label} ===",
            'set "KCLI=C:\\Program Files (x86)\\Wildlife Acoustics\\kaleidoscope\\kaleidoscope-cli.exe"',
            'if not exist "%KCLI%" set "KCLI=C:\\Program Files\\Wildlife Acoustics\\kaleidoscope\\kaleidoscope-cli.exe"',
            'if not exist "%KCLI%" (',
            "  echo ERROR: kaleidoscope-cli.exe not found. Please install Kaleidoscope Pro and activate a license.",
            "  pause",
            "  exit /b 1",
            ")",
            f'mkdir "{out_dir}" 2>nul',
            f'"%KCLI%" "{ini_path}"',
            "echo.",
            "echo Done! Now run the TX Bat Acoustic Analyzer on the output id.csv.",
            "pause",
            "",
        ]
    )
    bat_path.write_text(bat_content, encoding="utf-8")

    # macOS / Linux .sh script
    sh_path = script_dir / f"run_kpro_{label}.sh"
    sh_content = "\n".join(
        [
            "#!/usr/bin/env bash",
            "set -euo pipefail",
            f'echo "=== Running Kaleidoscope Pro CLI for {label} ==="',
            'KCLI="$(command -v kaleidoscope-cli || true)"',
            'if [ -z "$KCLI" ] && [ -x "/Applications/Kaleidoscope.app/Contents/MacOS/kaleidoscope-cli" ]; then',
            '  KCLI="/Applications/Kaleidoscope.app/Contents/MacOS/kaleidoscope-cli"',
            "fi",
            'if [ -z "$KCLI" ]; then',
            '  echo "ERROR: kaleidoscope-cli not found. Install Kaleidoscope Pro and activate a license."',
            "  exit 1",
            "fi",
            f'mkdir -p "{out_dir}"',
            f'"$KCLI" "{ini_path}"',
            'echo "Done! Now run the TX Bat Acoustic Analyzer on the output id.csv."',
            "",
        ]
    )
    sh_path.write_text(sh_content, encoding="utf-8")
    try:
        os.chmod(sh_path, 0o755)
    except OSError:
        pass

    return {
        "settings_ini": ini_path,
        "windows_bat": bat_path,
        "unix_sh": sh_path,
    }


def run_kaleidoscope_cli(settings_ini: Path) -> subprocess.CompletedProcess[str]:
    """Invoke local `kaleidoscope-cli` directly if Kaleidoscope Pro is installed."""
    cli = find_kaleidoscope_cli()
    if cli is None:
        raise FileNotFoundError(
            "kaleidoscope-cli was not found on this machine. "
            "Install Kaleidoscope Pro and activate a license (or check out a TNT library license)."
        )
    return subprocess.run(
        [str(cli), str(Path(settings_ini).resolve())],
        capture_output=True,
        text=True,
        check=False,
    )


def lookup_site_species_checklist(
    catalog: ReferenceCatalog,
    grts_id: str,
    quadrant: str = "",
    chapter: str = "",
) -> Optional[GRTSSiteRule]:
    """Convenience lookup returning the best matching TPWD curated GRTS site rule."""
    hits = catalog.lookup_grts(grts_id=grts_id, quadrant=quadrant or None, chapter=chapter or None)
    if not hits and quadrant:
        hits = catalog.lookup_grts(grts_id=grts_id, chapter=chapter or None)
    return hits[0] if hits else None
