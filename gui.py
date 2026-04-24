"""
Lab Report Generator — Desktop GUI (customtkinter).

Layout:
  ① Report type selector
  ② Metadata inputs  (Sample ID, Tester, Dates, etc. — dynamic per report type)
  ③ Raw ICP data file chooser
  ④ Manual measurement inputs: pH, EC, Temperature, Alkalinity
     + Total N (soil only) — hidden for water
     → Real-time pHc and LSI display
  ⑤ Output folder chooser
  ⑥ Data preview (raw fields from the ICP file)
  ⑦ Generate button + progress bar
  ⑧ Open Excel / PDF / Folder buttons
"""

from __future__ import annotations

import json
import shutil
import subprocess
import threading
from pathlib import Path

import customtkinter as ctk
from tkinter import filedialog, messagebox
from PIL import Image as PILImage

import calculator
import data_parser
import lookup_tables
import pdf_exporter
import report_filler

# ---------------------------------------------------------------------------
ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

_BASE = Path(__file__).parent
_CONFIG_DIR   = _BASE / "config"
_TEMPLATE_DIR = _BASE / "templates"
_OUTPUT_DIR   = _BASE / "output"
_APP_CONFIG   = _CONFIG_DIR / "app_config.json"

_REPORT_TYPES = {
    "Water Quality  水质报告": {
        "mapping":  _CONFIG_DIR / "water_mapping.json",
        "template": _TEMPLATE_DIR / "water_template.xlsx",
    },
    "Soil  土壤报告": {
        "mapping":  _CONFIG_DIR / "soil_mapping.json",
        "template": _TEMPLATE_DIR / "soil_template.xlsx",
    },
}

# Metadata field definitions per report type:
# (label, data_key, grid_row, grid_col)
_WATER_META_FIELDS: list[tuple[str, str, int, int]] = [
    ("Sample ID",     "Sample_ID",      0, 0),
    ("Tester",        "Tester",         0, 2),
    ("Description",   "Description",    1, 0),
    ("Grower",        "Grower",         1, 2),
    ("Lab Name",      "Lab_Name",       2, 0),
    ("Date Sampled",  "Date_Sampled",   3, 0),
    ("Date Received", "Date_Received",  3, 2),
    ("Date Analyzed", "Date_Analyzed",  4, 0),
]

_SOIL_META_FIELDS: list[tuple[str, str, int, int]] = [
    ("Sample ID",      "Sample_ID",      0, 0),
    ("Client Name",    "Client_Name",    0, 2),
    ("Tester",         "Tester",         1, 0),
    ("Analysis Date",  "Analysis_Date",  1, 2),
]

_ALL_META_KEYS = {key for _, key, _, _ in _WATER_META_FIELDS + _SOIL_META_FIELDS}

# ===========================================================================
# Main window
# ===========================================================================

class App(ctk.CTk):

    def __init__(self):
        super().__init__()
        self.title("Capacity Chemical — Lab Report Generator")
        self.geometry("780x900")
        self.resizable(False, False)

        # Fonts (must be after Tk root exists)
        self._LABEL_FONT  = ctk.CTkFont(weight="bold", size=13)
        self._SMALL_FONT  = ctk.CTkFont(size=12)
        self._RESULT_FONT = ctk.CTkFont(family="Courier", size=13, weight="bold")

        self._raw_path:   Path | None = None
        self._output_dir: Path        = _OUTPUT_DIR
        self._last_xlsx:  Path | None = None
        self._last_pdf:   Path | None = None
        self._logo_path:  Path | None = None

        # Persistent StringVars for metadata (survive widget rebuilds)
        self._meta_vars: dict[str, ctk.StringVar] = {
            key: ctk.StringVar() for key in _ALL_META_KEYS
        }

        # Manual measurement StringVars
        self._manual_vars: dict[str, ctk.StringVar] = {}

        # References set during _build_ui for Total-N toggle
        self._total_n_lbl: ctk.CTkLabel | None = None
        self._total_n_ent: ctk.CTkEntry | None = None

        self._build_ui()
        self._load_config()
        self._update_logo_ui()
        self._on_report_type_changed()   # initial state

    # -----------------------------------------------------------------------
    # UI construction
    # -----------------------------------------------------------------------

    def _build_ui(self):
        # ── Header ──────────────────────────────────────────────────────────
        hdr = ctk.CTkFrame(self, corner_radius=0, fg_color="#1F6AA5")
        hdr.pack(fill="x")
        ctk.CTkLabel(hdr, text="Lab Report Generator",
                     font=ctk.CTkFont(size=20, weight="bold"),
                     text_color="white").pack(pady=12)

        # ── Scrollable body ──────────────────────────────────────────────────
        body = ctk.CTkScrollableFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=20, pady=10)

        # ── ① Report type ───────────────────────────────────────────────────
        self._add_section_label(body, "① Report Type  报告类型")
        self._report_type = ctk.StringVar(value=list(_REPORT_TYPES.keys())[0])
        self._report_type.trace_add("write", lambda *_: self._on_report_type_changed())
        ctk.CTkOptionMenu(body, variable=self._report_type,
                          values=list(_REPORT_TYPES.keys()),
                          width=380).pack(anchor="w", pady=(0, 4))

        # Small label showing which template will be used
        self._tmpl_label = ctk.CTkLabel(body, text="", text_color="gray",
                                         font=ctk.CTkFont(size=11))
        self._tmpl_label.pack(anchor="w", pady=(0, 6))

        # ── ② Metadata ──────────────────────────────────────────────────────
        self._add_section_label(body, "② Metadata  报告头部信息")
        self._meta_outer = ctk.CTkFrame(body, corner_radius=8,
                                         fg_color="#F0F4F8", border_width=1,
                                         border_color="#C8D8E8")
        self._meta_outer.pack(fill="x", pady=(0, 6))
        self._build_meta_fields()   # populate based on current type

        # ── ③ Raw data file ─────────────────────────────────────────────────
        self._add_section_label(body, "③ Raw ICP Data File  原始 ICP 数据文件")
        row3 = ctk.CTkFrame(body, fg_color="transparent")
        row3.pack(fill="x", pady=(0, 4))
        self._raw_label = ctk.CTkLabel(row3, text="No file selected",
                                       text_color="gray", wraplength=520,
                                       font=self._SMALL_FONT)
        self._raw_label.pack(side="left")
        ctk.CTkButton(row3, text="Browse…", width=90,
                      command=self._browse_raw).pack(side="right")

        # ── ④ Manual measurement inputs ─────────────────────────────────────
        self._add_section_label(body, "④ Manual Inputs  手动补录字段")
        manual_frame = ctk.CTkFrame(body, corner_radius=8,
                                    fg_color="#F0F4F8", border_width=1,
                                    border_color="#C8D8E8")
        manual_frame.pack(fill="x", pady=(0, 6))

        # Always-visible fields: row 0 = pH + EC, row 1 = Temp, row 2 = Alkalinity
        always_fields = [
            ("pH",                          "PH",            "7.29", 0, 0),
            ("EC (dS/m)",                   "EC",            "0.44", 0, 2),
            ("Temperature (°F)",            "Temperature_F", "76",   1, 0),
            ("Alkalinity (as HCO3 and CO3) (ppm)", "Alkalinity_ppm", "96", 2, 0),
        ]
        for label, key, placeholder, row, col in always_fields:
            var = ctk.StringVar(value="")
            self._manual_vars[key] = var
            var.trace_add("write", lambda *_: self._refresh_calc())
            ctk.CTkLabel(manual_frame, text=label, font=self._SMALL_FONT,
                         anchor="w").grid(row=row, column=col,
                                          sticky="w", padx=(12, 4), pady=4)
            ctk.CTkEntry(manual_frame, textvariable=var, width=130,
                         placeholder_text=placeholder).grid(
                row=row, column=col + 1, sticky="w", padx=(0, 16), pady=4)

        # Soil-only field: Total N at row 3
        var_tn = ctk.StringVar(value="")
        self._manual_vars["Total_N_ppm"] = var_tn
        var_tn.trace_add("write", lambda *_: self._refresh_calc())

        self._total_n_lbl = ctk.CTkLabel(manual_frame, text="Total N (ppm)",
                                          font=self._SMALL_FONT, anchor="w")
        self._total_n_ent = ctk.CTkEntry(manual_frame, textvariable=var_tn,
                                          width=130, placeholder_text="nd")
        self._total_n_lbl.grid(row=3, column=0, sticky="w", padx=(12, 4), pady=4)
        self._total_n_ent.grid(row=3, column=1, sticky="w", padx=(0, 16), pady=4)

        # Separator + real-time result display
        sep = ctk.CTkFrame(manual_frame, height=1, fg_color="#C8D8E8")
        sep.grid(row=4, column=0, columnspan=4, sticky="ew", padx=12, pady=(4, 0))

        result_row = ctk.CTkFrame(manual_frame, fg_color="transparent")
        result_row.grid(row=5, column=0, columnspan=4, sticky="ew", padx=12, pady=6)

        ctk.CTkLabel(result_row, text="pHc =",
                     font=self._SMALL_FONT).pack(side="left")
        self._phc_label = ctk.CTkLabel(result_row, text="—",
                                        font=self._RESULT_FONT,
                                        text_color="#1F6AA5", width=60)
        self._phc_label.pack(side="left", padx=(4, 20))

        ctk.CTkLabel(result_row, text="LSI =",
                     font=self._SMALL_FONT).pack(side="left")
        self._lsi_label = ctk.CTkLabel(result_row, text="—",
                                        font=self._RESULT_FONT,
                                        text_color="#1F6AA5", width=60)
        self._lsi_label.pack(side="left", padx=(4, 12))
        self._lsi_interp = ctk.CTkLabel(result_row, text="",
                                         font=self._SMALL_FONT, text_color="gray")
        self._lsi_interp.pack(side="left")

        # ── ⑤ Output folder ─────────────────────────────────────────────────
        self._add_section_label(body, "⑤ Output Folder  输出目录")
        row5 = ctk.CTkFrame(body, fg_color="transparent")
        row5.pack(fill="x", pady=(0, 4))
        self._out_label = ctk.CTkLabel(row5, text=str(self._output_dir),
                                       text_color="gray", wraplength=520,
                                       font=self._SMALL_FONT)
        self._out_label.pack(side="left")
        ctk.CTkButton(row5, text="Browse…", width=90,
                      command=self._browse_output).pack(side="right")

        # ── Logo ────────────────────────────────────────────────────────────
        self._add_section_label(body, "Logo  报告 Logo")
        logo_frame = ctk.CTkFrame(body, corner_radius=8,
                                  fg_color="#F0F4F8", border_width=1,
                                  border_color="#C8D8E8")
        logo_frame.pack(fill="x", pady=(0, 6))
        logo_frame.columnconfigure(1, weight=1)

        self._logo_preview = ctk.CTkLabel(logo_frame, text="", width=120, height=50,
                                          fg_color="#E0E8F0", corner_radius=4)
        self._logo_preview.grid(row=0, column=0, padx=(12, 8), pady=8)

        self._logo_status = ctk.CTkLabel(
            logo_frame,
            text="No Logo detected — report will use default header",
            font=self._SMALL_FONT, text_color="gray",
            wraplength=380, anchor="w")
        self._logo_status.grid(row=0, column=1, sticky="w", pady=8)

        ctk.CTkButton(logo_frame, text="Upload Logo", width=110,
                      command=self._browse_logo).grid(
            row=0, column=2, padx=(8, 4), pady=8)

        self._reset_logo_btn = ctk.CTkButton(
            logo_frame, text="Reset", width=70,
            fg_color="#E05555", hover_color="#C03333",
            command=self._reset_logo, state="disabled")
        self._reset_logo_btn.grid(row=0, column=3, padx=(0, 12), pady=8)

        # ── ⑥ Data preview ──────────────────────────────────────────────────
        self._add_section_label(body, "⑥ Data Preview  原始数据预览")
        self._preview = ctk.CTkTextbox(body, width=700, height=130,
                                       font=ctk.CTkFont(family="Courier", size=11),
                                       state="disabled")
        self._preview.pack(fill="x", pady=(0, 10))

        # ── ⑦ Generate ──────────────────────────────────────────────────────
        self._gen_btn = ctk.CTkButton(
            body, text="Generate Report  生成报告",
            font=ctk.CTkFont(size=15, weight="bold"), height=46,
            command=self._on_generate)
        self._gen_btn.pack(fill="x", pady=(4, 4))

        self._progress = ctk.CTkProgressBar(body)
        self._progress.set(0)
        self._progress.pack(fill="x", pady=(0, 4))

        self._status = ctk.CTkLabel(body, text="Ready.",
                                    text_color="gray", font=self._SMALL_FONT)
        self._status.pack(pady=(0, 4))

        # ── ICP Correction Log ───────────────────────────────────────────────
        self._add_section_label(body, "ICP Correction Log  校正日志")
        self._icp_log_box = ctk.CTkTextbox(
            body, width=700, height=110,
            font=ctk.CTkFont(family="Courier", size=11),
            state="disabled", text_color="gray")
        self._icp_log_box.pack(fill="x", pady=(0, 6))
        self._set_icp_log("Load an ICP CSV file and generate a report to see correction status.")

        # ── ⑧ Open buttons ──────────────────────────────────────────────────
        open_row = ctk.CTkFrame(body, fg_color="transparent")
        open_row.pack()
        self._open_xlsx_btn = ctk.CTkButton(
            open_row, text="Open Excel", width=130,
            command=self._open_xlsx, state="disabled")
        self._open_xlsx_btn.pack(side="left", padx=6)
        self._open_pdf_btn = ctk.CTkButton(
            open_row, text="Open PDF", width=130,
            command=self._open_pdf, state="disabled")
        self._open_pdf_btn.pack(side="left", padx=6)
        ctk.CTkButton(open_row, text="Open Folder  打开文件夹", width=170,
                      command=self._open_folder).pack(side="left", padx=6)

    def _add_section_label(self, parent, text: str):
        ctk.CTkLabel(parent, text=text, font=self._LABEL_FONT,
                     anchor="w").pack(anchor="w", pady=(10, 2))

    # -----------------------------------------------------------------------
    # Metadata section (rebuilt when report type changes)
    # -----------------------------------------------------------------------

    def _build_meta_fields(self):
        """Destroy and recreate metadata widgets based on the current report type."""
        for w in self._meta_outer.winfo_children():
            w.destroy()

        is_water = "Water" in self._report_type.get()
        fields = _WATER_META_FIELDS if is_water else _SOIL_META_FIELDS

        for label, key, row, col in fields:
            var = self._meta_vars[key]
            ctk.CTkLabel(self._meta_outer, text=label, font=self._SMALL_FONT,
                         anchor="w").grid(row=row, column=col, sticky="w",
                                          padx=(12, 4), pady=4)
            ctk.CTkEntry(self._meta_outer, textvariable=var, width=200).grid(
                row=row, column=col + 1, sticky="w", padx=(0, 16), pady=4)

    # -----------------------------------------------------------------------
    # Report type change handler
    # -----------------------------------------------------------------------

    def _on_report_type_changed(self):
        is_water = "Water" in self._report_type.get()

        # Update template indicator label
        cfg = _REPORT_TYPES[self._report_type.get()]
        self._tmpl_label.configure(
            text=f"Template: {cfg['template'].name}")

        # Rebuild metadata grid
        self._build_meta_fields()

        # Toggle Total N visibility (soil only)
        if self._total_n_lbl is not None:
            if is_water:
                self._total_n_lbl.grid_remove()
                self._total_n_ent.grid_remove()
            else:
                self._total_n_lbl.grid(row=3, column=0, sticky="w",
                                        padx=(12, 4), pady=4)
                self._total_n_ent.grid(row=3, column=1, sticky="w",
                                        padx=(0, 16), pady=4)

        # Refresh pHc/LSI display
        self._refresh_calc()

    # -----------------------------------------------------------------------
    # File dialogs
    # -----------------------------------------------------------------------

    def _browse_raw(self):
        path = filedialog.askopenfilename(
            title="Select raw ICP data file (CSV or Excel)",
            filetypes=[
                ("Lab data files", "*.csv *.xlsx *.xls"),
                ("CSV files", "*.csv"),
                ("Excel files", "*.xlsx *.xls"),
                ("All files", "*.*"),
            ],
        )
        if path:
            self._raw_path = Path(path)
            self._raw_label.configure(text=self._raw_path.name,
                                      text_color="black")
            self._load_preview()

    def _browse_output(self):
        path = filedialog.askdirectory(title="Select output folder")
        if path:
            self._output_dir = Path(path)
            self._out_label.configure(text=str(self._output_dir),
                                      text_color="black")

    def _browse_logo(self):
        path = filedialog.askopenfilename(
            title="Select logo image",
            filetypes=[
                ("Image files", "*.png *.jpg *.jpeg"),
                ("PNG", "*.png"),
                ("JPEG", "*.jpg *.jpeg"),
            ],
        )
        if not path:
            return
        src = Path(path)
        dest = _CONFIG_DIR / f"logo{src.suffix.lower()}"
        _CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dest)
        self._logo_path = dest
        self._save_config()
        self._update_logo_ui()

    def _reset_logo(self):
        self._logo_path = None
        self._save_config()
        self._update_logo_ui()

    def _load_config(self):
        if _APP_CONFIG.exists():
            try:
                with open(_APP_CONFIG, encoding="utf-8") as f:
                    cfg = json.load(f)
                logo = cfg.get("logo_path")
                if logo:
                    p = Path(logo)
                    if p.exists():
                        self._logo_path = p
            except Exception:
                pass

    def _save_config(self):
        cfg: dict = {}
        if self._logo_path and self._logo_path.exists():
            cfg["logo_path"] = str(self._logo_path)
        _CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        with open(_APP_CONFIG, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2)

    def _update_logo_ui(self):
        if self._logo_path and self._logo_path.exists():
            try:
                pil_img = PILImage.open(self._logo_path)
                pil_img.thumbnail((120, 50))
                w, h = pil_img.size
                ctk_img = ctk.CTkImage(light_image=pil_img, dark_image=pil_img,
                                       size=(w, h))
                self._logo_preview.configure(image=ctk_img, text="")
                self._logo_preview._ctk_image = ctk_img   # prevent GC
                self._logo_status.configure(
                    text=self._logo_path.name, text_color="black")
                self._reset_logo_btn.configure(state="normal")
                return
            except Exception:
                pass
        # No valid logo
        self._logo_preview.configure(image=None, text="")
        self._logo_status.configure(
            text="No Logo detected — report will use default header",
            text_color="gray")
        self._reset_logo_btn.configure(state="disabled")

    # -----------------------------------------------------------------------
    # Preview
    # -----------------------------------------------------------------------

    def _load_preview(self):
        if not self._raw_path:
            return
        try:
            raw = data_parser.parse(self._raw_path)
            lines = [f"{k:<35} {v}" for k, v in list(raw.items())[:30]
                     if not k.startswith("_")]
            if len(raw) > 30:
                lines.append(f"... ({len(raw) - 30} more fields)")
            text = "\n".join(lines)
        except Exception as exc:
            text = f"Error reading file:\n{exc}"

        self._preview.configure(state="normal")
        self._preview.delete("1.0", "end")
        self._preview.insert("1.0", text)
        self._preview.configure(state="disabled")

    # -----------------------------------------------------------------------
    # Real-time pHc / LSI calculation
    # -----------------------------------------------------------------------

    def _get_manual(self) -> dict:
        """Return only the manual measurement fields (for pHc/LSI preview)."""
        result = {}
        for key, var in self._manual_vars.items():
            val = var.get().strip()
            if val:
                result[key] = val
        return result

    def _get_all_inputs(self) -> dict:
        """Return metadata + manual measurements merged (for report generation)."""
        result = {}
        for key, var in self._meta_vars.items():
            val = var.get().strip()
            if val:
                result[key] = val
        for key, var in self._manual_vars.items():
            val = var.get().strip()
            if val:
                result[key] = val
        return result

    def _refresh_calc(self):
        manual = self._get_manual()
        is_water = "Water" in self._report_type.get()

        if not is_water:
            self._phc_label.configure(text="N/A")
            self._lsi_label.configure(text="N/A")
            self._lsi_interp.configure(text="")
            return

        ph  = _safe_float(manual.get("PH"))
        tf  = _safe_float(manual.get("Temperature_F"))
        alk_raw = _safe_float(manual.get("Alkalinity_ppm"))
        alk = round(alk_raw * (50 / 61.02), 1) if alk_raw is not None else None

        lsi_text   = "—"
        interp_text = ""

        if ph is not None and tf is not None and alk is not None:
            ca_h = 17.5   # placeholder — ICP Ca not loaded yet
            ec   = _safe_float(manual.get("EC"))
            tds  = ec * 640 if ec is not None else 282.0
            try:
                res = lookup_tables.calc_lsi(ph, tf, ca_h, alk, tds)
                lsi_text    = str(res["lsi"])
                interp_text = res["interpretation"]
                color = ("#D04040" if res["lsi"] < -0.5 else
                         "#2E8B57" if res["lsi"] > 0.5 else "#1F6AA5")
                self._lsi_label.configure(text_color=color)
                self._lsi_interp.configure(text=f"  {interp_text}")
            except Exception:
                pass

        self._phc_label.configure(text="—")
        self._lsi_label.configure(text=lsi_text)
        self._lsi_interp.configure(text=f"  {interp_text}" if interp_text else "")

    # -----------------------------------------------------------------------
    # Generate
    # -----------------------------------------------------------------------

    def _on_generate(self):
        if not self._raw_path:
            messagebox.showwarning("No file",
                                   "Please select a raw ICP data file first.")
            return

        report_key = self._report_type.get()
        cfg = _REPORT_TYPES[report_key]

        if not cfg["template"].exists():
            messagebox.showerror(
                "Template missing",
                f"Template not found:\n{cfg['template']}\n\n"
                "Please place your Excel template in the templates/ folder.")
            return

        self._gen_btn.configure(state="disabled")
        self._open_xlsx_btn.configure(state="disabled")
        self._open_pdf_btn.configure(state="disabled")
        self._progress.set(0)
        self._status.configure(text="Starting…", text_color="#1F6AA5")

        all_inputs = self._get_all_inputs()
        threading.Thread(target=self._generate_worker,
                         args=(cfg, all_inputs), daemon=True).start()

    def _generate_worker(self, cfg: dict, all_inputs: dict):
        try:
            self._set_progress(0.10, "Parsing raw data…")
            raw = data_parser.parse(self._raw_path)

            self._set_progress(0.30, "Applying ICP correction & calculating…")
            mapping = calculator.load_mapping(cfg["mapping"])
            data = calculator.process(raw, mapping, manual_inputs=all_inputs)

            icp_log        = data.pop("_icp_log", {})
            icp_log_struct = data.pop("_icp_log_structured", {})
            corrected_count = sum(1 for v in icp_log.values()
                                  if "corrected" in str(v))
            direct_count    = sum(1 for v in icp_log.values()
                                  if "direct" in str(v))

            log_text = _format_icp_log(icp_log_struct)
            self.after(0, self._set_icp_log, log_text)

            self._set_progress(0.55, "Filling Excel template…")
            stem = self._raw_path.stem
            self._output_dir.mkdir(parents=True, exist_ok=True)
            xlsx_out = self._output_dir / f"{stem}_report.xlsx"
            report_filler.fill(data, mapping, cfg["template"], xlsx_out,
                               logo_path=self._logo_path)

            self._set_progress(0.80, "Exporting PDF…")
            report_name = data.get("Sample_ID", stem)
            pdf_out = pdf_exporter.export(xlsx_out, self._output_dir,
                                          data=data, title=str(report_name))

            self._last_xlsx = xlsx_out
            self._last_pdf  = pdf_out

            summary = (
                f"Done!  ICP corrected: {corrected_count}, direct: {direct_count}."
            )
            self._set_progress(1.0, summary)
            self.after(0, self._on_success, corrected_count)

        except Exception as exc:
            self.after(0, self._on_error, exc)

    def _on_success(self, corrected_count: int):
        self._gen_btn.configure(state="normal")
        self._open_xlsx_btn.configure(state="normal")
        self._open_pdf_btn.configure(state="normal")
        self._status.configure(text_color="green")
        msg = (
            f"Report generated successfully!\n\n"
            f"Excel: {self._last_xlsx.name}\n"
            f"PDF:   {self._last_pdf.name}\n"
        )
        if corrected_count:
            msg += f"\n⚠ {corrected_count} element(s) had background interference corrected."
        messagebox.showinfo("Success 成功", msg)

    def _on_error(self, exc: Exception):
        self._gen_btn.configure(state="normal")
        self._status.configure(text=f"Error: {exc}", text_color="red")
        messagebox.showerror("Error", str(exc))

    def _set_progress(self, value: float, msg: str):
        self.after(0, lambda v=value, m=msg: (
            self._progress.set(v),
            self._status.configure(text=m),
        ))

    # -----------------------------------------------------------------------
    # Open output
    # -----------------------------------------------------------------------

    def _open_xlsx(self):
        if self._last_xlsx and self._last_xlsx.exists():
            subprocess.run(["open", str(self._last_xlsx)])

    def _open_pdf(self):
        if self._last_pdf and self._last_pdf.exists():
            subprocess.run(["open", str(self._last_pdf)])

    def _open_folder(self):
        subprocess.run(["open", str(self._output_dir)])

    def _set_icp_log(self, text: str):
        self._icp_log_box.configure(state="normal")
        self._icp_log_box.delete("1.0", "end")
        self._icp_log_box.insert("1.0", text)
        self._icp_log_box.configure(state="disabled")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _format_icp_log(log_struct: dict) -> str:
    """Convert icp_log_structured into user-friendly correction messages."""
    if not log_struct:
        return "No ICP CSV data processed — correction log not available."

    corrections = []
    for elem in sorted(log_struct):
        info   = log_struct[elem]
        method = info.get("method", "")
        orig   = info.get("orig")
        value  = info.get("value")

        if "bg_correction" in method:
            corrections.append(
                f"[ICP Correction] {elem}: background interference detected, "
                f"corrected via linear equation: "
                f"raw reading {orig} ppm → true concentration {value} ppm"
            )

    if corrections:
        return "\n".join(corrections)
    return "[ICP Audit] All elements show good linearity, direct readings used."


def _safe_float(val) -> float | None:
    try:
        return float(val)
    except (TypeError, ValueError):
        return None
