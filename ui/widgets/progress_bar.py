"""
═══════════════════════════════════════════════════════════════════════════════
  PROGRESS BAR WITH ETA
  Custom progress bar with estimated time remaining display
═══════════════════════════════════════════════════════════════════════════════
"""

import tkinter as tk
from typing import Optional

from config.settings import COLORS, FONTS


class ProgressBarWithETA(tk.Frame):
    """Progress bar with ETA display"""
    
    def __init__(
        self,
        parent,
        color: str = None,
        height: int = 8,
        show_eta: bool = True,
        **kwargs
    ):
        super().__init__(parent, bg=COLORS["border"], height=height, **kwargs)
        self.pack_propagate(False)
        
        self._color = color or COLORS["accent"]
        self._height = height
        self._show_eta = show_eta
        self._eta_label = None
        
        # Progress fill
        self._fill = tk.Frame(self, bg=self._color, height=height)
        self._fill.place(relwidth=0, relheight=1)
        
        # ETA label
        if show_eta:
            self._eta_label = tk.Label(
                self,
                text="",
                font=FONTS["small"],
                fg=COLORS["dim"],
                bg=COLORS["border"]
            )
            self._eta_label.place(relx=0.5, rely=0.5, anchor="center")
    
    def set(self, percentage: float, eta: str = None, current: int = None, total: int = None):
        """Set progress percentage and update display"""
        
        def _update():
            pct = min(max(percentage, 0), 100)
            self._fill.place(relwidth=pct / 100, relheight=1)
            
            if self._eta_label and eta:
                eta_text = f"ETA: {eta}"
                if current is not None and total is not None:
                    eta_text = f"{current:,}/{total:,}  |  ETA: {eta}"
                self._eta_label.config(text=eta_text)
        
        self.after(0, _update)
    
    def reset(self):
        """Reset progress bar to 0"""
        self.set(0)
        if self._eta_label:
            self._eta_label.config(text="")