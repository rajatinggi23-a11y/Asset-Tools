"""
═══════════════════════════════════════════════════════════════════════════════
  MAIN WINDOW
  Asset Distribution Tools - Main Application Window
═══════════════════════════════════════════════════════════════════════════════
"""

import sys
import os
import threading
import traceback
import psutil
from pathlib import Path
from tkinter import filedialog, messagebox
import tkinter as tk
from tkinter import ttk

# Add parent directory to path
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from config.settings import (
    VERSION, AUTHOR, COLORS, FONTS, 
    MASTER_DIR, DATASET_DIR, OUTPUT_DIR,
    OUTPUT_KONSOLIDASI, OUTPUT_SPLIT_UP3, OUTPUT_SPLIT_CUSTOM, OUTPUT_REPORT,
    MEMORY_WARNING_THRESHOLD, MEMORY_CRITICAL_THRESHOLD,
    get_timestamp, ensure_directories
)
from utils.logging_utils import FileLogger, ProgressTracker, format_eta, format_size
from utils.excel_utils import get_all_files_in_directory

# Import engines
from core.engine_konsolidasi import KonsolidasiEngine
from core.engine_split import SplitEngine
from core.engine_adv_split import AdvancedSplitEngine
from core.engine_rekap import RekapEngine


class MemoryIndicator(tk.Frame):
    """Memory usage indicator widget"""
    
    def __init__(self, parent, **kwargs):
        super().__init__(parent, bg=COLORS["panel"], **kwargs)
        self._label = tk.Label(
            self,
            text="💾 RAM: --",
            font=FONTS["small"],
            fg=COLORS["dim"],
            bg=COLORS["panel"]
        )
        self._label.pack(padx=10, pady=5)
        self._update()
    
    def _update(self):
        mem_mb = psutil.Process().memory_info().rss / (1024 * 1024)
        
        if mem_mb > MEMORY_CRITICAL_THRESHOLD:
            color = COLORS["danger"]
        elif mem_mb > MEMORY_WARNING_THRESHOLD:
            color = COLORS["warning"]
        else:
            color = COLORS["accent3"]
        
        mem_text = f"{mem_mb/1024:.1f} GB" if mem_mb > 1024 else f"{mem_mb:.0f} MB"
        self._label.config(text=f"💾 RAM: {mem_text}", fg=color)
        self.after(2000, self._update)


class ProgressBarWithETA(tk.Frame):
    """Progress bar with ETA display"""
    
    def __init__(self, parent, color=None, **kwargs):
        super().__init__(parent, bg=COLORS["border"], height=8, **kwargs)
        self.pack_propagate(False)
        self._color = color or COLORS["accent"]
        self._fill = tk.Frame(self, bg=self._color, height=8)
        self._fill.place(relwidth=0, relheight=1)
        self._eta_label = None
    
    def attach_eta_label(self, label: tk.Label):
        self._eta_label = label
    
    def set(self, pct: float, eta: str = None, current: int = None, total: int = None):
        def _update():
            self._fill.place(relwidth=min(pct, 100) / 100, relheight=1)
            if self._eta_label and eta:
                eta_text = f"  |  ETA: {eta}"
                if current is not None and total is not None:
                    eta_text = f"  {current:,}/{total:,}  |  ETA: {eta}"
                self._eta_label.config(text=eta_text)
        self.after(0, _update)
    
    def reset(self):
        self.set(0)


class LogBox(tk.Frame):
    """Log box with colored messages"""
    
    def __init__(self, parent, **kwargs):
        super().__init__(parent, bg=COLORS["panel"], relief="solid", bd=1, **kwargs)
        
        scrollbar = tk.Scrollbar(self, bg=COLORS["bg"], troughcolor=COLORS["bg"], relief="flat", bd=0)
        scrollbar.pack(side="right", fill="y")
        
        self._text = tk.Text(
            self,
            font=FONTS["mono"],
            fg=COLORS["muted"],
            bg=COLORS["panel"],
            relief="flat",
            wrap="word",
            state="disabled",
            bd=0,
            padx=10,
            pady=8,
            yscrollcommand=scrollbar.set
        )
        self._text.pack(fill="both", expand=True)
        scrollbar.config(command=self._text.yview)
        
        # Tag colors
        self._text.tag_config("info", foreground=COLORS["muted"])
        self._text.tag_config("success", foreground=COLORS["success"])
        self._text.tag_config("warning", foreground=COLORS["warning"])
        self._text.tag_config("error", foreground=COLORS["danger"])
        self._text.tag_config("dim", foreground=COLORS["dim"])
        self._text.tag_config("sep", foreground=COLORS["border"])
    
    def write(self, message: str, tag: str = "info"):
        def _write():
            from datetime import datetime
            self._text.config(state="normal")
            ts = datetime.now().strftime("%H:%M:%S")
            self._text.insert("end", f"[{ts}]  {message}\n", tag)
            self._text.see("end")
            self._text.config(state="disabled")
        self.after(0, _write)
    
    def clear(self):
        def _clear():
            self._text.config(state="normal")
            self._text.delete("1.0", "end")
            self._text.config(state="disabled")
        self.after(0, _clear)


class StatusBar(tk.Frame):
    """Status bar with progress information"""
    
    def __init__(self, parent, **kwargs):
        super().__init__(parent, bg=COLORS["panel"], **kwargs)
        
        tk.Frame(self, bg=COLORS["border"], height=1).pack(fill="x")
        
        self._status_label = tk.Label(
            self,
            text="Ready",
            font=FONTS["small"],
            fg=COLORS["dim"],
            bg=COLORS["panel"]
        )
        self._status_label.pack(side="left", padx=10, pady=4)
        
        self._progress_label = tk.Label(
            self,
            text="",
            font=FONTS["small"],
            fg=COLORS["dim"],
            bg=COLORS["panel"]
        )
        self._progress_label.pack(side="right", padx=10, pady=4)
    
    def set_status(self, text: str):
        self._status_label.config(text=text)
    
    def set_progress(self, text: str):
        self._progress_label.config(text=text)


class FileSelector(tk.Frame):
    """File/directory selection widget"""
    
    def __init__(self, parent, label: str, var: tk.StringVar, mode: str = "file", 
                 hint: str = "", browse_text: str = "Browse...", **kwargs):
        super().__init__(parent, bg=COLORS["panel"], **kwargs)
        
        self._var = var
        self._mode = mode
        
        # Label
        tk.Label(
            self,
            text=label,
            font=FONTS["lbl"],
            fg=COLORS["text"],
            bg=COLORS["panel"]
        ).pack(anchor="w")
        
        # Entry row
        row = tk.Frame(self, bg=COLORS["panel"])
        row.pack(fill="x", pady=(4, 0))
        
        # Entry
        entry = tk.Entry(
            row,
            textvariable=var,
            font=FONTS["mono"],
            fg=COLORS["text"],
            bg=COLORS["bg"],
            relief="solid",
            bd=1
        )
        entry.pack(side="left", fill="x", expand=True, ipady=5, padx=(0, 8))
        
        # Browse button
        btn = tk.Button(
            row,
            text=browse_text,
            command=self._browse,
            font=FONTS["small"],
            bg=COLORS["border"],
            fg=COLORS["text"],
            relief="flat",
            cursor="hand2",
            padx=10, pady=3
        )
        btn.pack(side="right")
        
        # Hint
        if hint:
            tk.Label(
                self,
                text=hint,
                font=FONTS["small"],
                fg=COLORS["dim"],
                bg=COLORS["panel"]
            ).pack(anchor="w", pady=(2, 0))
    
    def _browse(self):
        if self._mode == "dir":
            path = filedialog.askdirectory()
            if path:
                self._var.set(path)
        elif self._mode == "save":
            path = filedialog.asksaveasfilename(defaultextension=".xlsx", 
                                                filetypes=[("Excel", "*.xlsx"), ("All", "*.*")])
            if path:
                self._var.set(path)
        else:
            path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm"), ("All", "*.*")])
            if path:
                self._var.set(path)


class AssetToolsApp(tk.Tk):
    """Main application window"""
    
    def __init__(self):
        super().__init__()
        
        self.title(f"Asset Distribution Tools — by {AUTHOR} v{VERSION}")
        self.configure(bg=COLORS["bg"])
        self.minsize(1100, 800)
        
        # Center window
        w, h = 1200, 850
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")
        
        # Ensure directories exist
        ensure_directories()
        
        # State
        self._current_tab = 0
        self._running = False
        
        # Build UI
        self._build()
    
    def _build(self):
        """Build main UI structure"""
        
        # Top bar with memory indicator
        top_bar = tk.Frame(self, bg=COLORS["panel"])
        top_bar.pack(fill="x", side="top")
        MemoryIndicator(top_bar).pack(side="right", padx=10, pady=5)
        
        # Tab bar
        self._tab_bar = tk.Frame(self, bg=COLORS["panel"])
        self._tab_bar.pack(fill="x", side="top")
        tk.Frame(self._tab_bar, bg=COLORS["border"], height=1).pack(fill="x", side="bottom")
        
        # Content area
        self._content = tk.Frame(self, bg=COLORS["bg"])
        self._content.pack(fill="both", expand=True)
        
        # Status bar
        self._status_bar = StatusBar(self)
        self._status_bar.pack(fill="x", side="bottom")
        
        # Create tabs
        self._create_tabs()
        
        # Show first tab
        self._show_tab(0)
    
    def _create_tabs(self):
        """Create all tabs - import inside to avoid circular imports"""
        
        # Import tabs here to avoid circular imports
        from ui.tabs.tab_konsolidasi import KonsolidasiTab
        from ui.tabs.tab_split import SplitTab
        from ui.tabs.tab_adv_split import AdvSplitTab
        from ui.tabs.tab_rekap import RekapTab
        
        self._tabs = [
            {"name": "① KONSOLIDASI", "class": KonsolidasiTab, "color": COLORS["accent"]},
            {"name": "② SPLIT BY UP3", "class": SplitTab, "color": COLORS["accent2"]},
            {"name": "③ SPLIT CUSTOM", "class": AdvSplitTab, "color": COLORS["accent3"]},
            {"name": "④ REKAP REPORT", "class": RekapTab, "color": COLORS["accent4"]},
        ]
        
        self._tab_buttons = []
        
        for i, tab_info in enumerate(self._tabs):
            btn = tk.Button(
                self._tab_bar,
                text=f"  {tab_info['name']}  ",
                font=("Segoe UI", 10, "bold"),
                fg=COLORS["panel"] if i == 0 else COLORS["muted"],
                bg=tab_info["color"] if i == 0 else COLORS["panel"],
                activebackground=tab_info["color"],
                activeforeground=COLORS["panel"],
                relief="flat",
                cursor="hand2",
                padx=10, pady=10, bd=0,
                command=lambda idx=i: self._show_tab(idx)
            )
            btn.pack(side="left")
            self._tab_buttons.append((btn, tab_info["color"], tab_info["class"]))
    
    def _show_tab(self, idx: int):
        """Switch to specified tab"""
        
        self._current_tab = idx
        
        # Update button colors
        for i, (btn, color, _) in enumerate(self._tab_buttons):
            btn.config(
                bg=color if i == idx else COLORS["panel"],
                fg=COLORS["panel"] if i == idx else COLORS["muted"]
            )
        
        # Destroy current content
        for w in self._content.winfo_children():
            w.destroy()
        
        # Create new tab
        _, _, tab_class = self._tab_buttons[idx]
        tab = tab_class(self._content, self)
        tab.pack(fill="both", expand=True)
    
    def get_status_bar(self) -> StatusBar:
        return self._status_bar
    
    def log(self, message: str, tag: str = "info"):
        pass
    
    def set_status(self, message: str):
        self._status_bar.set_status(message)
    
    def set_progress(self, message: str):
        self._status_bar.set_progress(message)