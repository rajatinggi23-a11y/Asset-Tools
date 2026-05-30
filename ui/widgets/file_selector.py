"""
═══════════════════════════════════════════════════════════════════════════════
  FILE SELECTOR
  File/directory selection widget with browse button
═══════════════════════════════════════════════════════════════════════════════
"""

import tkinter as tk
from tkinter import filedialog
from pathlib import Path
from typing import Optional, Callable

from config.settings import COLORS, FONTS


class FileSelector(tk.Frame):
    """File/directory selection widget"""
    
    def __init__(
        self,
        parent,
        label: str,
        var: tk.StringVar,
        mode: str = "file",  # 'file', 'dir', 'save'
        filetypes: list = None,
        hint: str = "",
        browse_text: str = "Browse...",
        **kwargs
    ):
        super().__init__(parent, bg=COLORS["panel"], **kwargs)
        
        self._var = var
        self._mode = mode
        self._filetypes = filetypes or [("Excel", "*.xlsx *.xlsm"), ("All", "*.*")]
        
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
            bd=1,
            highlightthickness=0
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
        """Open file/directory browser"""
        
        if self._mode == "dir":
            path = filedialog.askdirectory()
            if path:
                self._var.set(path)
        
        elif self._mode == "save":
            path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=self._filetypes
            )
            if path:
                self._var.set(path)
        
        else:  # file
            path = filedialog.askopenfilename(filetypes=self._filetypes)
            if path:
                self._var.set(path)