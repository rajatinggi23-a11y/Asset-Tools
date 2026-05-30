"""
═══════════════════════════════════════════════════════════════════════════════
  TAB ④ REKAP REPORT
═══════════════════════════════════════════════════════════════════════════════
"""

import os
import threading
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))

from config.settings import COLORS, FONTS, MASTER_DIR, OUTPUT_REPORT
from ui.main_window import ProgressBarWithETA, LogBox, FileSelector
from core.engine_rekap import RekapEngine


class RekapTab(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=COLORS["bg"])
        self.app = app
        self._running = False
        self._build()
    
    def _build(self):
        # Scrollable container
        canvas = tk.Canvas(self, bg=COLORS["bg"], highlightthickness=0)
        scrollbar = tk.Scrollbar(self, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=COLORS["bg"])
        
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        def on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        canvas.bind_all("<MouseWheel>", on_mousewheel)
        
        # Title
        tk.Label(scrollable_frame, text="📊 REKAP REPORT", 
                 font=FONTS["title"], fg=COLORS["text"], bg=COLORS["bg"]).pack(anchor="w", pady=(0, 10))
        
        # Input panel
        input_panel = tk.Frame(scrollable_frame, bg=COLORS["panel"], relief="solid", bd=1)
        input_panel.pack(fill="x", pady=(0, 10))
        
        # Report Template
        self._v_report_template = tk.StringVar(value=str(MASTER_DIR / "Modul_Report.xlsx"))
        FileSelector(input_panel, "Report Template (Modul_Report.xlsx)", self._v_report_template,
                    mode="file", hint="Template output laporan").pack(fill="x", padx=10, pady=5)
        
        # Set Report (Config)
        self._v_set_report = tk.StringVar(value=str(MASTER_DIR / "Modul_Set_Report.xlsx"))
        FileSelector(input_panel, "Set Report (Modul_Set_Report.xlsx)", self._v_set_report,
                    mode="file", hint="Konfigurasi perhitungan KMS/KVA").pack(fill="x", padx=10, pady=5)
        
        # Unit Master
        self._v_unit_master = tk.StringVar(value=str(MASTER_DIR / "Modul_Unit_Master.xlsx"))
        FileSelector(input_panel, "Unit Master (Modul_Unit_Master.xlsx)", self._v_unit_master,
                    mode="file", hint="Mapping untuk UID").pack(fill="x", padx=10, pady=5)
        
        # Data file (hasil split)
        self._v_data = tk.StringVar()
        FileSelector(input_panel, "Data File (Hasil Split)", self._v_data,
                    mode="file", hint="File Excel hasil split (per UP3)").pack(fill="x", padx=10, pady=5)
        
        # Filter mode
        filter_frame = tk.Frame(input_panel, bg=COLORS["panel"])
        filter_frame.pack(fill="x", padx=10, pady=5)
        tk.Label(filter_frame, text="Filter Mode:", font=FONTS["lbl"], fg=COLORS["text"], bg=COLORS["panel"]).pack(anchor="w")
        self._v_filter = tk.IntVar(value=2)
        tk.Radiobutton(filter_frame, text="Mode 1 - Hapus row kosong (ringkas)", variable=self._v_filter, value=1,
                      bg=COLORS["panel"], fg=COLORS["text"]).pack(anchor="w", padx=20)
        tk.Radiobutton(filter_frame, text="Mode 2 - Ikuti template sepenuhnya", variable=self._v_filter, value=2,
                      bg=COLORS["panel"], fg=COLORS["text"]).pack(anchor="w", padx=20)
        
        # Output directory
        self._v_output = tk.StringVar(value=str(OUTPUT_REPORT))
        FileSelector(input_panel, "Output Folder", self._v_output, mode="dir",
                    hint="Folder untuk menyimpan laporan").pack(fill="x", padx=10, pady=5)
        
        # Progress
        self._progress = ProgressBarWithETA(scrollable_frame, color=COLORS["accent4"])
        self._progress.pack(fill="x", pady=(10, 5))
        
        # Log
        self._log_box = LogBox(scrollable_frame)
        self._log_box.pack(fill="both", expand=True, pady=(10, 0))
        
        # Run button
        self._run_btn = tk.Button(scrollable_frame, text="▶  JALANKAN REKAP", command=self._run,
                                 font=FONTS["run"], bg=COLORS["accent4"], fg=COLORS["run_fg"],
                                 relief="flat", cursor="hand2", padx=20, pady=10)
        self._run_btn.pack(pady=(10, 0))
    
    def log(self, message: str, tag: str = "info"):
        self._log_box.write(message, tag)
        if self.app:
            self.app.set_status(message[:80])
    
    def _set_progress(self, pct: float, eta: str = None, current: int = None, total: int = None):
        self._progress.set(pct, eta, current, total)
    
    def _run(self):
        if self._running:
            return
        
        data = self._v_data.get().strip()
        unit_master = self._v_unit_master.get().strip()
        report_template = self._v_report_template.get().strip()
        set_report = self._v_set_report.get().strip()
        output_dir = self._v_output.get().strip()
        filter_mode = self._v_filter.get()
        
        if not data or not os.path.exists(data):
            messagebox.showerror("Error", "Data file tidak ditemukan")
            return
        if not unit_master or not os.path.exists(unit_master):
            messagebox.showerror("Error", "Unit Master file tidak ditemukan")
            return
        if not report_template or not os.path.exists(report_template):
            messagebox.showerror("Error", "Report Template file tidak ditemukan")
            return
        if not set_report or not os.path.exists(set_report):
            messagebox.showerror("Error", "Set Report file tidak ditemukan")
            return
        if not output_dir:
            messagebox.showerror("Error", "Tentukan output folder")
            return
        
        self._running = True
        self._run_btn.config(state="disabled", text="⏳  MEMPROSES...")
        self._progress.reset()
        self.log("─" * 50, "sep")
        self.log("Memulai proses rekap report...", "info")
        
        def run_thread():
            try:
                engine = RekapEngine(
                    log_cb=self.log, 
                    prog_cb=self._set_progress, 
                    cancel_check=lambda: False
                )
                stats = engine.run(data, unit_master, report_template, set_report, output_dir, filter_mode)
                
                def done():
                    self._running = False
                    self._run_btn.config(state="normal", text="▶  JALANKAN REKAP")
                    self.log(f"✅ SELESAI: {stats['reports']} reports, {stats['elapsed']}s", "success")
                    msg = f"Rekap selesai!\n\nReports: {stats['reports']}\nTime: {stats['elapsed']}s"
                    if stats.get('not_found', 0):
                        msg += f"\n\n⚠️ {stats['not_found']} SUBCLASS tidak ditemukan di config"
                    if stats.get('output_file'):
                        msg += f"\n\n📁 Output: {Path(stats['output_file']).name}"
                    messagebox.showinfo("Selesai", msg)
                self.after(0, done)
                
            except Exception as err:
                tb = traceback.format_exc()
                error_msg = str(err)
                def error():
                    self.log(f"❌ ERROR: {error_msg}", "error")
                    self.log(tb, "dim")
                    self._running = False
                    self._run_btn.config(state="normal", text="▶  JALANKAN REKAP")
                    messagebox.showerror("Error", error_msg)
                self.after(0, error)
        
        threading.Thread(target=run_thread, daemon=True).start()