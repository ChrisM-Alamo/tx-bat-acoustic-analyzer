# Texas Bat Acoustic Analyzer

Cross-platform (**Windows, macOS, Linux, and Chromebook**) automation toolkit for the statewide **Texas Nature Trackers (TPWD) & Texas Master Naturalist BAT Project Standard Operating Procedure (SOP 7.30.2026; Likelihood Thresholds updated 28 May 2026)**.

Designed so non-technical volunteers across all **37 Texas Master Naturalist chapters** can automate Kaleidoscope Pro post-processing, TPWD reporting, Landowner reporting, curated GRTS species lookups, and WAV housekeeping—without needing Windows-only executables or manual Excel filtering and sorting.

---

## Option 1: Zero-Install Browser Web App (Recommended for Volunteers)

Launch directly in any modern browser on Windows, macOS, Linux, or Chromebook:

**https://chrism-alamo.github.io/tx-bat-acoustic-analyzer/**

- **100% local & private:** All CSV/Excel parsing and `.xlsx`/`.docx` report generation happens locally in your browser—zero files are ever uploaded to a server.
- **Drag & drop** one or more Kaleidoscope Pro `id.csv` files, Excel exports (`.xlsx`), and optional `idsummary.csv` files.
- **One-click downloads:**
  - **Cleaned & sorted `id.csv`** (`NOISE` stripped, `NO ID` preserved for NABat upload—opens directly in free **Kaleidoscope Lite** for visual spectrogram vetting)
  - **TPWD Summary Report (`.xlsx`)** matching the official TPWD template (zero merged data cells, hierarchical species rollup, chapter totals, and Species QA sheet)
  - **Landowner Report (`.docx`)** matching the official TPWD Word template (4-tier presence likelihood table, `$` address line breaks, and Dr. Samantha Leivers' Red/Yellow Bat curation notes)
  - **Complete Package (`.zip`)** bundling everything together
- **Curated GRTS Species Lookup (All 37 Chapters / 529 Sites):** Search by Chapter, County, or GRTS ID to see exact SAWG base, `+Add`, `−Subtract`, and final 6-letter KPro species lists.
- **Script Generator:** Download customized Windows (`.bat`) and macOS/Linux (`.sh`) scripts for unattended `kaleidoscope-cli` batching and safe `NOISE` folder + macOS `._*` cleanup (no R installation required).

---

## Option 2: Cross-Platform Desktop GUI & CLI (For Local Disk / SD Card / KPro CLI Tasks)

Use the companion Python app when you want direct local-disk operations (SD card staging, NABat WAV batch renaming, deleting/quarantining `NOISE` WAV files, or invoking `kaleidoscope-cli` directly):

### Double-Click Launchers (Auto-creates local `.venv`)
- **Windows:** `bat_analyzer\launch_windows.bat`
- **macOS:** `bat_analyzer/launch_mac.command`
- **Linux:** `bat_analyzer/launch_linux.sh`

### Command-Line Usage
```bash
python3 -m venv .venv
# macOS / Linux: source .venv/bin/activate
# Windows:       .venv\Scripts\activate
pip install -r requirements.txt

# Launch Desktop GUI
python -m bat_analyzer gui

# Analyze a single KPro id.csv / .xlsx or an entire chapter season folder
python -m bat_analyzer analyze path/to/id.csv -o bat_output --chapter "Hill Country" --grts 22413 --quadrant NE

# Auto-split a multi-week Excel workbook by deployment gaps
python -m bat_analyzer analyze "Acoustic Bat Monitoring Data.xlsx" -o bat_output --split gap

# Look up curated TPWD species list for any chapter / GRTS cell
python -m bat_analyzer grts-lookup --chapter "Alamo" --grts 75090 --quadrant SE

# Safely stage WAV files off an SD card into GRTS_QUAD (never alters SD card, skips ._* files)
python -m bat_analyzer stage-sd /media/SD/DATA ./WAV_Files --grts 75090 --quadrant SE

# Dry-run and apply NABat WAV naming (GRTSID_SITENAME_YYYYMMDD_HHMMSS.wav)
python -m bat_analyzer rename-nabat ./WAV_Files/75090_SE --grts 75090 --site-name SE --execute

# Dry-run and quarantine NOISE WAVs, NOISE/ folders, and macOS ._* temp files (replaces SOP R script)
python -m bat_analyzer clean-noise ./WAV_Files/75090_SE --id-csv ./KPro/75090_SE/id.csv --quarantine ./_NOISE_TRASH --execute

# Generate Kaleidoscope Pro CLI settings.ini & Win/Mac/Linux batch scripts
python -m bat_analyzer kpro-batch ./WAV_Files/75090_SE ./KPro/75090_SE --grts 75090 --quadrant SE
```

---

## Kaleidoscope Pro vs. Free Kaleidoscope Lite

| Task | Free Kaleidoscope Lite | Kaleidoscope Pro (or TNT Library License) | This Toolkit |
| --- | :---: | :---: | :---: |
| Stage SD cards & NABat WAV renaming | — | — | Yes |
| Look up curated TPWD GRTS species list | — | — | Yes |
| Pre-fill NABat Stationary Metadata XML | Yes | Yes | — |
| **Run Bat Auto-ID (`id.csv` / `idsummary.csv`)** | **No** (locked by Wildlife Acoustics) | **Yes** (automated via `kaleidoscope-cli` scripts) | Generates `settings.ini` + batch scripts |
| Filter `NOISE`, preserve `NO ID`, sort & rank tiers | Manual | Manual | **Automated** |
| Generate TPWD Summary `.xlsx` & Landowner `.docx` | — | — | **Automated** |
| Visually inspect spectrograms & `MANUAL ID` | **Yes** (opens cleaned `id.csv`!) | Yes | — |

---

## TPWD SOP Likelihood Thresholds (Updated 28 May 2026)

Species are rolled up **hierarchically** per site/week (each species appears only once at its highest achieved confidence tier):

| Category | Pulse Count | Match Ratio |
| --- | --- | --- |
| **Highly Likely** | ≥ 15 | 0.860 – 1.000 |
| **Likely** | ≥ 15 | 0.750 – 0.859 |
| **Possible** | 5 – 14 (or ≥ 15 with 0.600 – 0.749) | 0.600 – 1.000 |
| **Need More Data** | < 5 pulses or any with < 0.600 | < 0.600 |

---

## Updating TPWD Curated Species Lists (Future Seasons)

Species mappings and chapter GRTS tables live in external CSV files under `bat_analyzer/data/`:
- `bat_analyzer/data/texas_bat_species.csv`
- `bat_analyzer/data/tpwd_grts_species_2026.csv`

When TPWD publishes an updated curated spreadsheet, refresh both the Python CSV and browser reference bundle in one command:
```bash
python -m bat_analyzer.sync_reference_data path/to/Species_Lists_xChapterxGRTS_2027.xlsx
```

## Running Tests

```bash
python -m pytest -v
```
