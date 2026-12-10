"""Cross-platform Tkinter Desktop GUI for the TX Bat Acoustic Monitoring Toolkit.

Uses Python's built-in ``tkinter`` / ``ttk`` so it works identically on Windows,
macOS, and Linux with zero external UI framework dependencies.
"""

from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import List, Optional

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
    run_kaleidoscope_cli,
    stage_sd_card,
)


class BatAnalyzerApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("TX Bat Acoustic Analyzer — TPWD / TMN Cross-Platform Toolkit")
        self.geometry("980x700")
        self.minsize(860, 620)

        self.catalog = ReferenceCatalog()
        self.current_analyses: List[SiteAnalysis] = []

        self._build_ui()

    def _build_ui(self) -> None:
        header = ttk.Frame(self, padding=(12, 10))
        header.pack(fill="x")
        ttk.Label(
            header,
            text="TX Bat Acoustic Monitoring Toolkit (TPWD / TMN SOP 2026)",
            font=("Segoe UI", 14, "bold"),
        ).pack(anchor="w")
        ttk.Label(
            header,
            text="Cross-platform automation for Windows, macOS, and Linux — Kaleidoscope post-processing, TPWD & Landowner reports, NOISE cleanup, and KPro CLI batching.",
            foreground="#475569",
        ).pack(anchor="w")

        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        self._build_analyze_tab(notebook)
        self._build_noise_tab(notebook)
        self._build_grts_kpro_tab(notebook)
        self._build_sd_nabat_tab(notebook)

    # ------------------------------------------------------------------ Tab 1
    def _build_analyze_tab(self, notebook: ttk.Notebook) -> None:
        tab = ttk.Frame(notebook, padding=12)
        notebook.add(tab, text="1. Analyze & Reports")

        # Input/Output paths
        io_frame = ttk.LabelFrame(tab, text="Input & Output", padding=8)
        io_frame.pack(fill="x", pady=(0, 8))

        self.in_path_var = tk.StringVar()
        self.out_dir_var = tk.StringVar(value=str(Path.home() / "TX_Bat_Output"))
        self.split_mode_var = tk.StringVar(value="single")

        row0 = ttk.Frame(io_frame)
        row0.pack(fill="x", pady=2)
        ttk.Label(row0, text="KPro id.csv / .xlsx or Folder:", width=26).pack(side="left")
        ttk.Entry(row0, textvariable=self.in_path_var).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(row0, text="Pick File...", command=self._pick_input_file).pack(side="left", padx=2)
        ttk.Button(row0, text="Pick Folder...", command=self._pick_input_folder).pack(side="left")

        row1 = ttk.Frame(io_frame)
        row1.pack(fill="x", pady=2)
        ttk.Label(row1, text="Output Folder:", width=26).pack(side="left")
        ttk.Entry(row1, textvariable=self.out_dir_var).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(row1, text="Browse...", command=self._pick_output_dir).pack(side="left")

        row2 = ttk.Frame(io_frame)
        row2.pack(fill="x", pady=2)
        ttk.Label(row2, text="Multi-week Grouping:", width=26).pack(side="left")
        ttk.Combobox(
            row2,
            textvariable=self.split_mode_var,
            values=["single", "week", "gap"],
            state="readonly",
            width=14,
        ).pack(side="left", padx=4)
        self.sci_names_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(row2, text="Include scientific names in Landowner .docx", variable=self.sci_names_var).pack(
            side="left", padx=12
        )

        # Metadata fields
        meta_frame = ttk.LabelFrame(tab, text="Chapter & Landowner Details", padding=8)
        meta_frame.pack(fill="x", pady=(0, 8))

        self.chapter_var = tk.StringVar(value="")
        self.analyst_var = tk.StringVar()
        self.landowner_var = tk.StringVar()
        self.grts_var = tk.StringVar()
        self.quad_var = tk.StringVar()
        self.place_var = tk.StringVar()
        self.address_var = tk.StringVar()

        grid_items = [
            ("TMN Chapter:", self.chapter_var, 0, 0),
            ("Analyst Name(s):", self.analyst_var, 0, 2),
            ("Landowner Name:", self.landowner_var, 1, 0),
            ("Place Name (opt):", self.place_var, 1, 2),
            ("GRTS ID:", self.grts_var, 2, 0),
            ("Quadrant (NW/NE/SW/SE):", self.quad_var, 2, 2),
            ("Address ($ = line break):", self.address_var, 3, 0),
        ]
        for label_text, var, r, c in grid_items:
            ttk.Label(meta_frame, text=label_text).grid(row=r, column=c, sticky="w", padx=4, pady=2)
            colspan = 3 if (r == 3 and c == 0) else 1
            ttk.Entry(meta_frame, textvariable=var, width=28).grid(
                row=r, column=c + 1, columnspan=colspan, sticky="ew", padx=4, pady=2
            )
        meta_frame.columnconfigure(1, weight=1)
        meta_frame.columnconfigure(3, weight=1)

        # Action buttons
        btn_row = ttk.Frame(tab)
        btn_row.pack(fill="x", pady=6)
        ttk.Button(btn_row, text="Preview Analysis", command=self._run_preview).pack(side="left", padx=(0, 6))
        ttk.Button(
            btn_row,
            text="Export Cleaned CSV + TPWD Summary (.xlsx) + Landowner Report (.docx)",
            command=self._run_export_all,
        ).pack(side="left")

        self.analyze_log = scrolledtext.ScrolledText(tab, height=16, font=("Consolas", 10))
        self.analyze_log.pack(fill="both", expand=True)

    def _pick_input_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Kaleidoscope Pro id.csv or Excel output",
            filetypes=[("KPro Data", "*.csv *.xlsx *.xlsm"), ("All Files", "*.*")],
        )
        if path:
            self.in_path_var.set(path)
            g, q = extract_grts_quad(path)
            if g and not self.grts_var.get():
                self.grts_var.set(g)
            if q and not self.quad_var.get():
                self.quad_var.set(q)

    def _pick_input_folder(self) -> None:
        path = filedialog.askdirectory(title="Select KPro Output Folder (Single Site or Season)")
        if path:
            self.in_path_var.set(path)
            g, q = extract_grts_quad(path)
            if g and not self.grts_var.get():
                self.grts_var.set(g)
            if q and not self.quad_var.get():
                self.quad_var.set(q)

    def _pick_output_dir(self) -> None:
        path = filedialog.askdirectory(title="Select Output Folder")
        if path:
            self.out_dir_var.set(path)

    def _compute_analyses(self) -> List[SiteAnalysis]:
        raw_in = self.in_path_var.get().strip()
        if not raw_in:
            messagebox.showwarning("Missing Input", "Please select a KPro id.csv, .xlsx file, or folder.")
            return []
        files = discover_kpro_inputs(Path(raw_in))
        if not files:
            messagebox.showerror("No Files Found", f"No KPro CSV/Excel files found under:\n{raw_in}")
            return []

        analyses: List[SiteAnalysis] = []
        for fpath in files:
            g, q = extract_grts_quad(str(fpath))
            lo = LandownerInfo(
                landowner_name=self.landowner_var.get().strip(),
                grts_id=self.grts_var.get().strip() or g,
                quadrant=(self.quad_var.get().strip() or q).upper(),
                place_name=self.place_var.get().strip(),
                address=self.address_var.get().strip(),
                chapter_name=self.chapter_var.get().strip(),
                analyst_names=self.analyst_var.get().strip(),
            )
            analyses.extend(
                analyze_file(
                    fpath,
                    thresholds=SOPThresholds(),
                    catalog=self.catalog,
                    landowner=lo,
                    split_mode=self.split_mode_var.get(),
                )
            )
        return analyses

    def _run_preview(self) -> None:
        self.analyze_log.delete("1.0", tk.END)
        self.current_analyses = self._compute_analyses()
        if not self.current_analyses:
            return
        for a in self.current_analyses:
            tiers = a.hierarchical_tiers(self.catalog)
            self.analyze_log.insert(tk.END, f"=== {a.label} ({a.date_range_str}) ===\n")
            self.analyze_log.insert(
                tk.END,
                f"Total Rows: {a.total_rows} | NOISE: {a.noise_count} | NO ID: {a.no_id_count} | "
                f"Met Criteria (>=15p & >=0.86): {a.met_criteria_count} | Below: {a.did_not_meet_criteria_count}\n",
            )
            for t in (TIER_HIGHLY_LIKELY, TIER_LIKELY, TIER_POSSIBLE, TIER_NEED_MORE_DATA):
                names = [f"{s.common_name} [{s.kpro_code}]" for s in tiers[t]]
                self.analyze_log.insert(tk.END, f"  {t:15s}: {', '.join(names) if names else 'None'}\n")
            for alert in a.curation_alerts:
                self.analyze_log.insert(tk.END, f"  [!] {alert}\n")
            self.analyze_log.insert(tk.END, "\n")

    def _run_export_all(self) -> None:
        self._run_preview()
        if not self.current_analyses:
            return
        out_dir = Path(self.out_dir_var.get().strip() or (Path.home() / "TX_Bat_Output"))
        cleaned_dir = out_dir / "cleaned_csv"
        docx_dir = out_dir / "landowner_reports"

        for idx, a in enumerate(self.current_analyses, start=1):
            slug = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in (a.site_id or f"site_{idx}")).strip("_")
            export_cleaned_csv(a, cleaned_dir / f"{slug}_cleaned_id.csv")
            lo_slug = "".join(
                ch if ch.isalnum() or ch in ("-", "_") else "_"
                for ch in (a.landowner.landowner_name or slug)
            ).strip("_")
            generate_landowner_report_docx(
                a,
                docx_dir / f"{slug}_{lo_slug}_Landowner_Report.docx",
                catalog=self.catalog,
                include_scientific_names=self.sci_names_var.get(),
            )

        summary_path = out_dir / "TPWD_Summary_Report.xlsx"
        generate_tpwd_summary_xlsx(
            self.current_analyses,
            summary_path,
            chapter_name=self.chapter_var.get().strip(),
            catalog=self.catalog,
        )
        self.analyze_log.insert(tk.END, f"SUCCESS! Saved outputs to:\n  {out_dir}\n")
        messagebox.showinfo("Export Complete", f"Reports and cleaned CSVs saved to:\n{out_dir}")

    # ------------------------------------------------------------------ Tab 2
    def _build_noise_tab(self, notebook: ttk.Notebook) -> None:
        tab = ttk.Frame(notebook, padding=12)
        notebook.add(tab, text="2. Clean NOISE Files")

        self.noise_wav_var = tk.StringVar()
        self.noise_csv_var = tk.StringVar()
        self.noise_quarantine_var = tk.BooleanVar(value=True)

        box = ttk.LabelFrame(tab, text="Cross-Platform NOISE WAV & macOS ._* Cleaner (Replaces R Script)", padding=8)
        box.pack(fill="x", pady=(0, 8))

        r0 = ttk.Frame(box)
        r0.pack(fill="x", pady=2)
        ttk.Label(r0, text="WAV Files Folder:", width=22).pack(side="left")
        ttk.Entry(r0, textvariable=self.noise_wav_var).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(
            r0,
            text="Browse...",
            command=lambda: self.noise_wav_var.set(filedialog.askdirectory() or self.noise_wav_var.get()),
        ).pack(side="left")

        r1 = ttk.Frame(box)
        r1.pack(fill="x", pady=2)
        ttk.Label(r1, text="KPro id.csv (optional):", width=22).pack(side="left")
        ttk.Entry(r1, textvariable=self.noise_csv_var).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(
            r1,
            text="Browse...",
            command=lambda: self.noise_csv_var.set(
                filedialog.askopenfilename(filetypes=[("CSV/Excel", "*.csv *.xlsx")]) or self.noise_csv_var.get()
            ),
        ).pack(side="left")

        ttk.Checkbutton(
            box,
            text="Safe mode: move NOISE files to _NOISE_QUARANTINE folder instead of permanent delete",
            variable=self.noise_quarantine_var,
        ).pack(anchor="w", pady=4)

        b_row = ttk.Frame(tab)
        b_row.pack(fill="x", pady=4)
        ttk.Button(b_row, text="Dry-Run Preview", command=lambda: self._run_noise(execute=False)).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(b_row, text="Execute Cleanup", command=lambda: self._run_noise(execute=True)).pack(side="left")

        self.noise_log = scrolledtext.ScrolledText(tab, height=18, font=("Consolas", 10))
        self.noise_log.pack(fill="both", expand=True)

    def _run_noise(self, execute: bool) -> None:
        wav_str = self.noise_wav_var.get().strip()
        if not wav_str:
            messagebox.showwarning("Missing Folder", "Select the WAV folder to scan.")
            return
        wav_dir = Path(wav_str)
        csv_path = Path(self.noise_csv_var.get().strip()) if self.noise_csv_var.get().strip() else None
        plan = plan_noise_cleanup(wav_dir, csv_path)
        mb = plan.total_bytes / (1024 * 1024)

        self.noise_log.delete("1.0", tk.END)
        self.noise_log.insert(
            tk.END,
            f"Folder: {wav_dir}\n"
            f"  NOISE WAV files matched : {len(plan.noise_wav_files)}\n"
            f"  macOS ._* files found   : {len(plan.dot_underscore_files)}\n"
            f"  NOISE/ folders found    : {len(plan.noise_directories)}\n"
            f"  Estimated space freed   : {mb:.2f} MB\n\n",
        )
        if not execute:
            self.noise_log.insert(tk.END, "Dry-run complete. Click 'Execute Cleanup' when ready.\n")
            return

        if not messagebox.askyesno(
            "Confirm Cleanup",
            f"Proceed with cleaning {len(plan.noise_wav_files)} NOISE WAVs, "
            f"{len(plan.dot_underscore_files)} ._* files, and {len(plan.noise_directories)} NOISE folders?",
        ):
            return
        q_dir = (wav_dir / "_NOISE_QUARANTINE") if self.noise_quarantine_var.get() else None
        res = execute_noise_cleanup(plan, quarantine_dir=q_dir, dry_run=False)
        self.noise_log.insert(tk.END, f"Cleanup completed: {res}\n")

    # ------------------------------------------------------------------ Tab 3
    def _build_grts_kpro_tab(self, notebook: ttk.Notebook) -> None:
        tab = ttk.Frame(notebook, padding=12)
        notebook.add(tab, text="3. GRTS Lookup & KPro Batch")

        top = ttk.LabelFrame(tab, text="TPWD Curated GRTS Species Lookup (All 37 TMN Chapters)", padding=8)
        top.pack(fill="x", pady=(0, 8))

        self.lookup_chap_var = tk.StringVar(value="")
        self.lookup_grts_var = tk.StringVar()
        self.lookup_quad_var = tk.StringVar()

        r = ttk.Frame(top)
        r.pack(fill="x")
        ttk.Label(r, text="Chapter:").pack(side="left")
        ttk.Combobox(r, textvariable=self.lookup_chap_var, values=[""] + self.catalog.chapters(), width=22).pack(
            side="left", padx=4
        )
        ttk.Label(r, text="GRTS ID:").pack(side="left", padx=(8, 0))
        ttk.Entry(r, textvariable=self.lookup_grts_var, width=12).pack(side="left", padx=4)
        ttk.Label(r, text="Quad:").pack(side="left")
        ttk.Combobox(r, textvariable=self.lookup_quad_var, values=["", "NW", "NE", "SW", "SE"], width=6).pack(
            side="left", padx=4
        )
        ttk.Button(r, text="Lookup Species", command=self._run_grts_lookup).pack(side="left", padx=6)

        kpro_box = ttk.LabelFrame(tab, text="Kaleidoscope Pro CLI Batch Helper (Requires KPro License)", padding=8)
        kpro_box.pack(fill="x", pady=(0, 8))

        cli = find_kaleidoscope_cli()
        status_txt = f"Detected kaleidoscope-cli: {cli}" if cli else "kaleidoscope-cli not detected (still generates ready-to-run Win/Mac/Linux scripts for licensed machines)"
        ttk.Label(kpro_box, text=status_txt, foreground="#0F766E" if cli else "#64748B").pack(anchor="w")

        self.kpro_in_var = tk.StringVar()
        self.kpro_out_var = tk.StringVar()

        kr0 = ttk.Frame(kpro_box)
        kr0.pack(fill="x", pady=2)
        ttk.Label(kr0, text="Input WAV Folder:", width=20).pack(side="left")
        ttk.Entry(kr0, textvariable=self.kpro_in_var).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(
            kr0,
            text="Browse...",
            command=lambda: self.kpro_in_var.set(filedialog.askdirectory() or self.kpro_in_var.get()),
        ).pack(side="left")

        kr1 = ttk.Frame(kpro_box)
        kr1.pack(fill="x", pady=2)
        ttk.Label(kr1, text="Output KPro Folder:", width=20).pack(side="left")
        ttk.Entry(kr1, textvariable=self.kpro_out_var).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(
            kr1,
            text="Browse...",
            command=lambda: self.kpro_out_var.set(filedialog.askdirectory() or self.kpro_out_var.get()),
        ).pack(side="left")

        kb_row = ttk.Frame(kpro_box)
        kb_row.pack(fill="x", pady=4)
        ttk.Button(kb_row, text="Generate KPro Batch Scripts & settings.ini", command=self._gen_kpro_scripts).pack(
            side="left", padx=(0, 6)
        )
        if cli:
            ttk.Button(kb_row, text="Run kaleidoscope-cli Now", command=self._run_kpro_now).pack(side="left")

        self.grts_log = scrolledtext.ScrolledText(tab, height=15, font=("Consolas", 10))
        self.grts_log.pack(fill="both", expand=True)

    def _run_grts_lookup(self) -> None:
        self.grts_log.delete("1.0", tk.END)
        hits = self.catalog.lookup_grts(
            grts_id=self.lookup_grts_var.get(),
            quadrant=self.lookup_quad_var.get(),
            chapter=self.lookup_chap_var.get(),
        )
        if not hits:
            self.grts_log.insert(tk.END, "No matching GRTS cells found.\n")
            return
        for rule in hits[:30]:
            self.grts_log.insert(
                tk.END,
                f"{rule.chapter} | {rule.county} Co. | GRTS {rule.site_code}\n"
                f"  SAWG Base : {', '.join(rule.sawg_species) or 'None'}\n"
                f"  Add (+)   : {', '.join(rule.bats_to_add) or 'None'}\n"
                f"  Remove (-): {', '.join(rule.bats_to_subtract) or 'None'}\n"
                f"  KPro List : {', '.join(rule.final_kpro_codes)}\n",
            )
            for alert in self.catalog.acoustic_complex_alerts(rule.final_kpro_codes):
                self.grts_log.insert(tk.END, f"  [!] {alert}\n")
            self.grts_log.insert(tk.END, "\n")

    def _gen_kpro_scripts(self) -> Optional[Path]:
        in_d = self.kpro_in_var.get().strip()
        out_d = self.kpro_out_var.get().strip()
        if not in_d or not out_d:
            messagebox.showwarning("Missing Folders", "Select both Input WAV and Output KPro folders.")
            return None
        rule = lookup_site_species_checklist(
            self.catalog,
            self.lookup_grts_var.get().strip(),
            quadrant=self.lookup_quad_var.get().strip(),
            chapter=self.lookup_chap_var.get().strip(),
        )
        species = list(rule.final_kpro_codes) if rule else [s.kpro_code for s in self.catalog.species_list]
        bundle = generate_kpro_batch_bundle(
            Path(in_d),
            Path(out_d),
            species,
            Path(out_d) / "_kpro_batch",
            site_label=rule.site_code if rule else Path(in_d).name,
        )
        self.grts_log.insert(tk.END, "\nGenerated KPro Batch Bundle:\n")
        for k, v in bundle.items():
            self.grts_log.insert(tk.END, f"  {k}: {v}\n")
        return bundle["settings_ini"]

    def _run_kpro_now(self) -> None:
        ini = self._gen_kpro_scripts()
        if not ini:
            return
        try:
            proc = run_kaleidoscope_cli(ini)
            self.grts_log.insert(tk.END, f"\nkaleidoscope-cli exited with code {proc.returncode}\n{proc.stdout}\n{proc.stderr}\n")
        except Exception as exc:
            messagebox.showerror("KPro CLI Error", str(exc))

    # ------------------------------------------------------------------ Tab 4
    def _build_sd_nabat_tab(self, notebook: ttk.Notebook) -> None:
        tab = ttk.Frame(notebook, padding=12)
        notebook.add(tab, text="4. SD Staging & NABat Rename")

        self.sd_src_var = tk.StringVar()
        self.sd_dst_var = tk.StringVar()
        self.sd_grts_var = tk.StringVar()
        self.sd_quad_var = tk.StringVar()

        sd_box = ttk.LabelFrame(tab, text="Copy SD Card Audio Safely into GRTS_QUAD Folder", padding=8)
        sd_box.pack(fill="x", pady=(0, 8))

        for label, var, is_dir in [
            ("SD Card / DATA Folder:", self.sd_src_var, True),
            ("Local Destination Root:", self.sd_dst_var, True),
        ]:
            row = ttk.Frame(sd_box)
            row.pack(fill="x", pady=2)
            ttk.Label(row, text=label, width=24).pack(side="left")
            ttk.Entry(row, textvariable=var).pack(side="left", fill="x", expand=True, padx=4)
            ttk.Button(
                row,
                text="Browse...",
                command=lambda v=var: v.set(filedialog.askdirectory() or v.get()),
            ).pack(side="left")

        r2 = ttk.Frame(sd_box)
        r2.pack(fill="x", pady=4)
        ttk.Label(r2, text="GRTS ID:").pack(side="left")
        ttk.Entry(r2, textvariable=self.sd_grts_var, width=14).pack(side="left", padx=4)
        ttk.Label(r2, text="Quadrant:").pack(side="left", padx=(8, 0))
        ttk.Combobox(r2, textvariable=self.sd_quad_var, values=["NW", "NE", "SW", "SE"], width=6).pack(
            side="left", padx=4
        )
        ttk.Button(r2, text="Copy Safely (Never Alters SD)", command=self._run_sd_copy).pack(side="left", padx=8)
        ttk.Button(r2, text="Preview NABat Rename", command=lambda: self._run_nabat(False)).pack(side="left", padx=4)
        ttk.Button(r2, text="Apply NABat Rename", command=lambda: self._run_nabat(True)).pack(side="left")

        self.sd_log = scrolledtext.ScrolledText(tab, height=18, font=("Consolas", 10))
        self.sd_log.pack(fill="both", expand=True)

    def _run_sd_copy(self) -> None:
        if not self.sd_src_var.get() or not self.sd_dst_var.get() or not self.sd_grts_var.get():
            messagebox.showwarning("Missing Fields", "Enter SD folder, Destination root, GRTS ID, and Quadrant.")
            return
        dest, files = stage_sd_card(
            Path(self.sd_src_var.get()),
            Path(self.sd_dst_var.get()),
            self.sd_grts_var.get(),
            self.sd_quad_var.get(),
        )
        self.sd_log.insert(tk.END, f"Copied {len(files)} audio files safely to: {dest}\n")

    def _run_nabat(self, execute: bool) -> None:
        target_dir = self.sd_dst_var.get().strip() or self.sd_src_var.get().strip()
        if not target_dir or not self.sd_grts_var.get().strip() or not self.sd_quad_var.get().strip():
            messagebox.showwarning("Missing Fields", "Enter target WAV folder, GRTS ID, and Quadrant.")
            return
        renames = plan_nabat_renames(
            Path(target_dir),
            self.sd_grts_var.get().strip(),
            self.sd_quad_var.get().strip(),
        )
        self.sd_log.delete("1.0", tk.END)
        self.sd_log.insert(tk.END, f"NABat Rename Plan ({len(renames)} files):\n")
        for src, dst in renames[:20]:
            self.sd_log.insert(tk.END, f"  {src.name} -> {dst.name}\n")
        if execute and renames:
            done = execute_nabat_renames(renames, dry_run=False)
            self.sd_log.insert(tk.END, f"\nRenamed {done} files.\n")


def run_gui() -> None:
    app = BatAnalyzerApp()
    app.mainloop()
