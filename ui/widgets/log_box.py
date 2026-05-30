"""
═══════════════════════════════════════════════════════════════════════════════
  LOG BOX
  Colored log display widget
═══════════════════════════════════════════════════════════════════════════════
"""

import tkinter as tk
from datetime import datetime

from config.settings import COLORS, FONTS


class LogBox(tk.Frame):
    """Log box with colored messages"""
    
    TAGS = {
        "info": COLORS["muted"],
        "success": COLORS["success"],
        "warning": COLORS["warning"],
        "error": COLORS["danger"],
        "dim": COLORS["dim"],
        "sep": COLORS["border"],
    }
    
    def __init__(self, parent, **kwargs):
        super().__init__(parent, bg=COLORS["panel"], relief="solid", bd=1, **kwargs)
        
        # Scrollbar
        scrollbar = tk.Scrollbar(
            self,
            bg=COLORS["bg"],
            troughcolor=COLORS["bg"],
            relief="flat",
            bd=0,
            activebackground=COLORS["border2"]
        )
        scrollbar.pack(side="right", fill="y")
        
        # Text widget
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
        
        # Configure tags
        for tag, color in self.TAGS.items():
            self._text.tag_config(tag, foreground=color)
    
    def write(self, message: str, tag: str = "info"):
        """Write message to log"""
        
        def _write():
            self._text.config(state="normal")
            timestamp = datetime.now().strftime("%H:%M:%S")
            self._text.insert("end", f"[{timestamp}]  {message}\n", tag)
            self._text.see("end")
            self._text.config(state="disabled")
        
        self.after(0, _write)
    
    def clear(self):
        """Clear all log messages"""
        
        def _clear():
            self._text.config(state="normal")
            self._text.delete("1.0", "end")
            self._text.config(state="disabled")
        
        self.after(0, _clear)