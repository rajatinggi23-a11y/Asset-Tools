"""
═══════════════════════════════════════════════════════════════════════════════
  TAB ② SPLIT BY UP3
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

from config.settings import (
    COLORS, FONTS, MASTER_DIR, OUTPUT_KONSOLIDASI, OUTPUT_SPLIT_UP3,
    get_timestamp, clean_filename
)
from ui.main_window import ProgressBarWithETA, LogBox, FileSelector
from core.engine_split import SplitEngine
from utils.excel_utils import get_all_files_in_directory


class SplitTab(tk.Frame):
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
        tk.Label(scrollable_frame, text="✂️ SPLIT PER UP3", 
                 font=FONTS["title"], fg=COLORS["text"], bg=COLORS["bg"]).pack(anchor="w", pady=(0, 10))
        
        # Input panel
        input_panel = tk.Frame(scrollable_frame, bg=COLORS["panel"], relief="solid", bd=1)
        input_panel.pack(fill="x", pady=(0, 10))
        
        # Unit Master path
        self._v_unit_master = tk.StringVar(value=str(MASTER_DIR / "Modul_Unit_Master.xlsx"))
        FileSelector(input_panel, "Unit Master (Modul_Unit_Master.xlsx)", self._v_unit_master,
                    mode="file", hint="Mapping OWNER_ASET → UP3").pack(fill="x", padx=10, pady=5)
        
        # Data file (hasil konsolidasi)
        self._v_data = tk.StringVar()
        FileSelector(input_panel, "Data File (Hasil Konsolidasi)", self._v_data,
                    mode="file", hint="File Excel hasil dari Modul Konsolidasi").pack(fill="x", padx=10, pady=5)
        
        # Output directory
        self._v_output = tk.StringVar(value=str(OUTPUT_SPLIT_UP3))
        FileSelector(input_panel, "Output Folder", self._v_output, mode="dir",
                    hint="Folder untuk menyimpan hasil split").pack(fill="x", padx=10, pady=5)
        
        # Split by option
        split_frame = tk.Frame(input_panel, bg=COLORS["panel"])
        split_frame.pack(fill="x", padx=10, pady=5)
        tk.Label(split_frame, text="Split By:", font=FONTS["lbl"], fg=COLORS["text"], bg=COLORS["panel"]).pack(side="left")
        self._v_split_by = tk.StringVar(value="UP3")
        tk.Radiobutton(split_frame, text="UP3", variable=self._v_split_by, value="UP3",
                      bg=COLORS["panel"], fg=COLORS["text"]).pack(side="left", padx=10)
        tk.Radiobutton(split_frame, text="ULP", variable=self._v_split_by, value="ULP",
                      bg=COLORS["panel"], fg=COLORS["text"]).pack(side="left", padx=10)
        
        # Format
        format_frame = tk.Frame(input_panel, bg=COLORS["panel"])
        format_frame.pack(fill="x", padx=10, pady=(0, 10))
        tk.Label(format_frame, text="Format:", font=FONTS["body"], fg=COLORS["muted"], bg=COLORS["panel"]).pack(side="left")
        self._v_fmt = tk.StringVar(value="xlsx")
        for fmt in ["xlsx", "csv"]:
            tk.Radiobutton(format_frame, text=fmt.upper(), variable=self._v_fmt, value=fmt,
                          bg=COLORS["panel"], fg=COLORS["text"]).pack(side="left", padx=5)
        
        # Progress
        self._progress = ProgressBarWithETA(scrollable_frame, color=COLORS["accent2"])
        self._progress.pack(fill="x", pady=(10, 5))
        
        # Log
        self._log_box = LogBox(scrollable_frame)
        self._log_box.pack(fill="both", expand=True, pady=(10, 0))
        
        # Run button
        self._run_btn = tk.Button(scrollable_frame, text="▶  JALANKAN SPLIT", command=self._run,
                                 font=FONTS["run"], bg=COLORS["accent2"], fg=COLORS["run_fg"],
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
        
        unit_master = self._v_unit_master.get().strip()
        data = self._v_data.get().strip()
        output = self._v_output.get().strip()
        fmt = self._v_fmt.get()
        split_by = self._v_split_by.get()
        
        if not unit_master or not os.path.exists(unit_master):
            messagebox.showerror("Error", "Unit Master file tidak ditemukan")
            return
        if not data or not os.path.exists(data):
            messagebox.showerror("Error", "Data file tidak ditemukan")
            return
        if not output:
            messagebox.showerror("Error", "Tentukan output folder")
            return
        
        self._running = True
        self._run_btn.config(state="disabled", text="⏳  MEMPROSES...")
        self._progress.reset()
        self.log("─" * 50, "sep")
        self.log(f"Memulai split by {split_by}...", "info")
        
        def run_thread():
            try:
                engine = SplitEngine(log_cb=self.log, prog_cb=self._set_progress, cancel_check=lambda: False)
                stats = engine.run(data, unit_master, output, split_by, fmt)
                
                def done():
                    self._running = False
                    self._run_btn.config(state="normal", text="▶  JALANKAN SPLIT")
                    self.log(f"✅ SELESAI: {stats['total_files']} files, {stats['total_rows']:,} rows, {stats['elapsed']}s", "success")
                    msg = f"Split selesai!\n\nFiles: {stats['total_files']}\nRows: {stats['total_rows']:,}\nTime: {stats['elapsed']}s"
                    if stats.get('unmapped_count', 0):
                        msg += f"\n\n⚠️ {stats['unmapped_count']} unmapped rows"
                    messagebox.showinfo("Selesai", msg)
                self.after(0, done)
            except Exception as e:
                tb = traceback.format_exc()
                def error():
                    self.log(f"❌ ERROR: {e}", "error")
                    self.log(tb, "dim")
                    self._running = False
                    self._run_btn.config(state="normal", text="▶  JALANKAN SPLIT")
                    messagebox.showerror("Error", str(e))
                self.after(0, error)
        
        threading.Thread(target=run_thread, daemon=True).start()