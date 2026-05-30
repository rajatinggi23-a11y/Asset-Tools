"""
═══════════════════════════════════════════════════════════════════════════════
  TAB ① KONSOLIDASI
═══════════════════════════════════════════════════════════════════════════════
"""

import os
import threading
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))

from config.settings import (
    COLORS, FONTS, MASTER_DIR, DATASET_DIR, OUTPUT_KONSOLIDASI,
    get_timestamp
)
from ui.main_window import ProgressBarWithETA, LogBox, FileSelector
from core.engine_konsolidasi import KonsolidasiEngine
from utils.excel_utils import get_all_files_in_directory


class KonsolidasiTab(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=COLORS["bg"])
        self.app = app
        self._running = False
        self._source_files = []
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
        tk.Label(scrollable_frame, text="📦 KONSOLIDASI MULTI-FILE", 
                 font=FONTS["title"], fg=COLORS["text"], bg=COLORS["bg"]).pack(anchor="w", pady=(0, 10))
        
        # Input panel
        input_panel = tk.Frame(scrollable_frame, bg=COLORS["panel"], relief="solid", bd=1)
        input_panel.pack(fill="x", pady=(0, 10))
        
        # Template path (auto from master folder)
        self._v_template = tk.StringVar(value=str(MASTER_DIR / "Modul_Template.xlsx"))
        FileSelector(input_panel, "Template Master (Modul_Template.xlsx)", self._v_template, 
                    mode="file", hint="Struktur kolom acuan (76 sheets)").pack(fill="x", padx=10, pady=5)
        
        # Unit Master path
        self._v_unit_master = tk.StringVar(value=str(MASTER_DIR / "Modul_Unit_Master.xlsx"))
        FileSelector(input_panel, "Unit Master (Modul_Unit_Master.xlsx)", self._v_unit_master,
                    mode="file", hint="Mapping OWNER_ASET → UP3").pack(fill="x", padx=10, pady=5)
        
        # Source files (auto from dataset folder)
        tk.Label(input_panel, text="File Sumber (dari folder dataset)", 
                font=FONTS["lbl"], fg=COLORS["text"], bg=COLORS["panel"]).pack(anchor="w", padx=10, pady=(10, 0))
        
        source_frame = tk.Frame(input_panel, bg=COLORS["panel"])
        source_frame.pack(fill="x", padx=10, pady=(5, 10))
        
        self._source_listbox = tk.Listbox(source_frame, font=FONTS["mono"], height=6,
                                          bg=COLORS["bg"], fg=COLORS["text"], relief="solid", bd=1)
        self._source_listbox.pack(side="left", fill="both", expand=True)
        
        btn_frame = tk.Frame(source_frame, bg=COLORS["panel"])
        btn_frame.pack(side="right", padx=(5, 0))
        
        tk.Button(btn_frame, text="🔄 Refresh", command=self._refresh_sources,
                 font=FONTS["small"], bg=COLORS["accent"], fg=COLORS["panel"],
                 relief="flat", cursor="hand2", padx=10, pady=3).pack(pady=2)
        
        tk.Button(btn_frame, text="+ Tambah", command=self._add_sources,
                 font=FONTS["small"], bg=COLORS["accent2"], fg=COLORS["panel"],
                 relief="flat", cursor="hand2", padx=10, pady=3).pack(pady=2)
        
        # Output
        default_output = str(OUTPUT_KONSOLIDASI / f"KONSOLIDASI_{get_timestamp()}.xlsx")
        self._v_output = tk.StringVar(value=default_output)
        FileSelector(input_panel, "Output File", self._v_output, mode="save",
                    hint="Hasil konsolidasi").pack(fill="x", padx=10, pady=5)
        
        # Format
        format_frame = tk.Frame(input_panel, bg=COLORS["panel"])
        format_frame.pack(fill="x", padx=10, pady=(0, 10))
        tk.Label(format_frame, text="Format:", font=FONTS["body"], fg=COLORS["muted"], bg=COLORS["panel"]).pack(side="left")
        self._v_fmt = tk.StringVar(value="xlsx")
        for fmt in ["xlsx", "csv"]:
            tk.Radiobutton(format_frame, text=fmt.upper(), variable=self._v_fmt, value=fmt,
                          bg=COLORS["panel"], fg=COLORS["text"]).pack(side="left", padx=5)
        
        # Progress
        self._progress = ProgressBarWithETA(scrollable_frame, color=COLORS["accent"])
        self._progress.pack(fill="x", pady=(10, 5))
        
        # Log
        self._log_box = LogBox(scrollable_frame)
        self._log_box.pack(fill="both", expand=True, pady=(10, 0))
        
        # Run button
        self._run_btn = tk.Button(scrollable_frame, text="▶  JALANKAN KONSOLIDASI", command=self._run,
                                 font=FONTS["run"], bg=COLORS["run_bg"], fg=COLORS["run_fg"],
                                 relief="flat", cursor="hand2", padx=20, pady=10)
        self._run_btn.pack(pady=(10, 0))
        
        # Initial refresh
        self._refresh_sources()
    
    def _refresh_sources(self):
        self._source_listbox.delete(0, "end")
        self._source_files = get_all_files_in_directory(str(DATASET_DIR))
        for f in self._source_files:
            self._source_listbox.insert("end", f"  {Path(f).name}")
        self.log(f"📁 {len(self._source_files)} file ditemukan di folder dataset", "info")
    
    def _add_sources(self):
        paths = filedialog.askopenfilenames(filetypes=[("Excel", "*.xlsx *.xlsm"), ("All", "*.*")])
        added = 0
        for p in paths:
            if p not in self._source_files:
                self._source_files.append(p)
                self._source_listbox.insert("end", f"  {Path(p).name}")
                added += 1
        if added:
            self.log(f"{added} file ditambahkan", "info")
    
    def log(self, message: str, tag: str = "info"):
        self._log_box.write(message, tag)
        if self.app:
            self.app.set_status(message[:80])
    
    def _set_progress(self, pct: float, eta: str = None, current: int = None, total: int = None):
        self._progress.set(pct, eta, current, total)
    
    def _run(self):
        if self._running:
            return
        
        template = self._v_template.get().strip()
        unit_master = self._v_unit_master.get().strip()
        output = self._v_output.get().strip()
        fmt = self._v_fmt.get()
        
        if not template or not os.path.exists(template):
            messagebox.showerror("Error", f"Template file tidak ditemukan:\n{template}")
            return
        if not unit_master or not os.path.exists(unit_master):
            messagebox.showerror("Error", f"Unit Master file tidak ditemukan:\n{unit_master}")
            return
        if not self._source_files:
            messagebox.showerror("Error", "Tidak ada file sumber. Masukkan file ke folder dataset atau tambah manual.")
            return
        if not output:
            messagebox.showerror("Error", "Tentukan output file")
            return
        
        self._running = True
        self._run_btn.config(state="disabled", text="⏳  MEMPROSES...")
        self._progress.reset()
        self.log("─" * 50, "sep")
        self.log("Memulai proses konsolidasi...", "info")
        
        def run_thread():
            try:
                engine = KonsolidasiEngine(
                    log_cb=self.log, 
                    prog_cb=self._set_progress, 
                    cancel_check=lambda: False
                )
                stats = engine.run(template, unit_master, self._source_files, output, fmt)
                
                def done():
                    self._running = False
                    self._run_btn.config(state="normal", text="▶  JALANKAN KONSOLIDASI")
                    self.log(f"✅ SELESAI: {stats['written']} sheets, {stats['rows']:,} rows, {stats['elapsed']}s", "success")
                    messagebox.showinfo("Selesai", f"Konsolidasi selesai!\n\nSheets: {stats['written']}\nRows: {stats['rows']:,}\nTime: {stats['elapsed']}s")
                self.after(0, done)
                
            except Exception as err:
                tb = traceback.format_exc()
                error_msg = str(err)
                def error():
                    self.log(f"❌ ERROR: {error_msg}", "error")
                    self.log(tb, "dim")
                    self._running = False
                    self._run_btn.config(state="normal", text="▶  JALANKAN KONSOLIDASI")
                    messagebox.showerror("Error", error_msg)
                self.after(0, error)
        
        threading.Thread(target=run_thread, daemon=True).start()