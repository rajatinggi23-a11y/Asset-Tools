"""
═══════════════════════════════════════════════════════════════════════════════
  ASSET DISTRIBUTION TOOLS  -  by Ophar  -  Version 1.0 FINAL
  ═══════════════════════════════════════════════════════════════════════════════
  Entry point for Asset Distribution Tools
═══════════════════════════════════════════════════════════════════════════════
"""

import sys
import os

# Add project root to path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ui.main_window import AssetToolsApp

if __name__ == "__main__":
    app = AssetToolsApp()
    app.mainloop()