"""
═══════════════════════════════════════════════════════════════════════════════
  TAB ③ ADVANCED SPLIT (Custom Column)
═══════════════════════════════════════════════════════════════════════════════
"""

import os
import threading
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd

import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))

from config.settings import COLORS, FONTS, OUTPUT_SPLIT_CUSTOM
from ui.main_window import ProgressBarWithETA, LogBox, FileSelector
from core.engine_adv_split import AdvancedSplitEngine


class AdvSplitTab(tk.Frame):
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
        tk.Label(scrollable_frame, text="🔀 SPLIT CUSTOM COLUMN", 
                 font=FONTS["title"], fg=COLORS["text"], bg=COLORS["bg"]).pack(anchor="w", pady=(0, 10))
        
        # Input panel
        input_panel = tk.Frame(scrollable_frame, bg=COLORS["panel"], relief="solid", bd=1)
        input_panel.pack(fill="x", pady=(0, 10))
        
        # Data file
        self._v_data = tk.StringVar()
        FileSelector(input_panel, "Data File", self._v_data, mode="file",
                    hint="File Excel yang akan di-split").pack(fill="x", padx=10, pady=5)
        
        # Split column
        col_frame = tk.Frame(input_panel, bg=COLORS["panel"])
        col_frame.pack(fill="x", padx=10, pady=5)
        tk.Label(col_frame, text="Split Column:", font=FONTS["lbl"], fg=COLORS["text"], bg=COLORS["panel"]).pack(side="left")
        self._v_split_col = tk.StringVar(value="UP3")
        self._col_combo = ttk.Combobox(col_frame, textvariable=self._v_split_col, width=25, state="normal")
        self._col_combo.pack(side="left", padx=(10, 0))
        tk.Button(col_frame, text="↺ Refresh", command=self._refresh_columns,
                 font=FONTS["small"], bg=COLORS["border"], fg=COLORS["text"],
                 relief="flat", cursor="hand2", padx=10).pack(side="left", padx=(10, 0))
        
        # Output directory
        self._v_output = tk.StringVar(value=str(OUTPUT_SPLIT_CUSTOM))
        FileSelector(input_panel, "Output Folder", self._v_output, mode="dir",
                    hint="Folder untuk menyimpan hasil split").pack(fill="x", padx=10, pady=5)
        
        # Format
        format_frame = tk.Frame(input_panel, bg=COLORS["panel"])
        format_frame.pack(fill="x", padx=10, pady=(0, 10))
        tk.Label(format_frame, text="Format:", font=FONTS["body"], fg=COLORS["muted"], bg=COLORS["panel"]).pack(side="left")
        self._v_fmt = tk.StringVar(value="xlsx")
        for fmt in ["xlsx", "csv"]:
            tk.Radiobutton(format_frame, text=fmt.upper(), variable=self._v_fmt, value=fmt,
                          bg=COLORS["panel"], fg=COLORS["text"]).pack(side="left", padx=5)
        
        # Progress
        self._progress = ProgressBarWithETA(scrollable_frame, color=COLORS["accent3"])
        self._progress.pack(fill="x", pady=(10, 5))
        
        # Log
        self._log_box = LogBox(scrollable_frame)
        self._log_box.pack(fill="both", expand=True, pady=(10, 0))
        
        # Run button
        self._run_btn = tk.Button(scrollable_frame, text="▶  JALANKAN SPLIT", command=self._run,
                                 font=FONTS["run"], bg=COLORS["accent3"], fg=COLORS["run_fg"],
                                 relief="flat", cursor="hand2", padx=20, pady=10)
        self._run_btn.pack(pady=(10, 0))
    
    def _refresh_columns(self):
        data_path = self._v_data.get().strip()
        if not data_path or not os.path.exists(data_path):
            self.log("Pilih data file terlebih dahulu", "warning")
            return
        try:
            df = pd.read_excel(data_path, nrows=0)
            columns = list(df.columns)
            self._col_combo["values"] = columns
            if self._v_split_col.get() in columns:
                self._col_combo.set(self._v_split_col.get())
            elif columns:
                self._col_combo.set(columns[0])
            self.log(f"✓ {len(columns)} columns loaded", "info")
        except Exception as e:
            self.log(f"✗ Failed to load columns: {e}", "error")
    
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
        output = self._v_output.get().strip()
        col = self._v_split_col.get().strip()
        fmt = self._v_fmt.get()
        
        if not data or not os.path.exists(data):
            messagebox.showerror("Error", "Data file tidak ditemukan")
            return
        if not output:
            messagebox.showerror("Error", "Tentukan output folder")
            return
        if not col:
            messagebox.showerror("Error", "Tentukan split column")
            return
        
        self._running = True
        self._run_btn.config(state="disabled", text="⏳  MEMPROSES...")
        self._progress.reset()
        self.log("─" * 50, "sep")
        self.log(f"Memulai advanced split by column '{col}'...", "info")
        
        def run_thread():
            try:
                engine = AdvancedSplitEngine(log_cb=self.log, prog_cb=self._set_progress, cancel_check=lambda: False)
                stats = engine.run(data, output, col, fmt)
                
                def done():
                    self._running = False
                    self._run_btn.config(state="normal", text="▶  JALANKAN SPLIT")
                    self.log(f"✅ SELESAI: {stats['total_files']} files, {stats['total_rows']:,} rows, {stats['elapsed']}s", "success")
                    messagebox.showinfo("Selesai", f"Split selesai!\n\nFiles: {stats['total_files']}\nRows: {stats['total_rows']:,}\nTime: {stats['elapsed']}s")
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