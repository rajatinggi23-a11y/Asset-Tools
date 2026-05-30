"""
═══════════════════════════════════════════════════════════════════════════════
  CONFIGURATION SETTINGS
═══════════════════════════════════════════════════════════════════════════════
"""

import os
from pathlib import Path
from datetime import datetime

# =============================================================================
# VERSION
# =============================================================================

VERSION = "1.0 FINAL"
AUTHOR = "Ophar"
APP_NAME = "Asset Distribution Tools"

# =============================================================================
# PATHS (relative to project root)
# =============================================================================

PROJECT_ROOT = Path(__file__).parent.parent

MASTER_DIR = PROJECT_ROOT / "master"
DATASET_DIR = PROJECT_ROOT / "dataset"
OUTPUT_DIR = PROJECT_ROOT / "output"

# Master files
MASTER_TEMPLATE = MASTER_DIR / "Modul_Template.xlsx"
MASTER_UNIT = MASTER_DIR / "Modul_Unit_Master.xlsx"
MASTER_REPORT = MASTER_DIR / "Modul_Report.xlsx"
MASTER_SET_REPORT = MASTER_DIR / "Modul_Set_Report.xlsx"

# Output subdirectories
OUTPUT_KONSOLIDASI = OUTPUT_DIR / "konsolidasi"
OUTPUT_SPLIT_UP3 = OUTPUT_DIR / "split_up3"
OUTPUT_SPLIT_CUSTOM = OUTPUT_DIR / "split_custom"
OUTPUT_REPORT = OUTPUT_DIR / "report"

# =============================================================================
# MEMORY THRESHOLDS (MB)
# =============================================================================

MEMORY_WARNING_THRESHOLD = 1024 * 1.5  # 1.5 GB
MEMORY_CRITICAL_THRESHOLD = 1024 * 2.5  # 2.5 GB

# =============================================================================
# PROCESSING
# =============================================================================

CHUNK_SIZE = 50000
MAX_WORKERS = 6
MAX_WORKERS_IO = 8

# =============================================================================
# EXCEL CONSTANTS
# =============================================================================

# Sheet yang TIDAK boleh diexport
EXCLUDED_SHEETS = {"UNIT_MASTER", "CONFIG", "TEMPLATE", "MASTER"}

# Kolom untuk mapping owner asset
OWNER_CODE_COLS = ["OWNER_ASET", "OWNER_ASSET", "OWNER_CODE", "KODE_UP3", "UP3_CODE", "ULP_CODE"]
NAME_UP3_COLS = ["UP3_NAMA", "NAME_UP3", "UP3_NAME"]
NAME_UID_COLS = ["UID_NAMA", "UID_NAME", "UID"]
NAME_ULP_COLS = ["ULP_NAMA", "ULP_NAME"]

# Status asset keywords
STATUS_OPERATING_KEYWORDS = ["OPERATING", "OPERATE", "OPERASI", "BEROPERASI"]
STATUS_INACTIVE_KEYWORDS = ["INACTIVE", "NONAKTIF", "TIDAK AKTIF", "DISUSPENSE"]
STATUS_ITW_KEYWORDS = ["WAREHOUSE", "ITW", "GUDANG", "INACTIVE TO WAREHOUSE"]

# =============================================================================
# UI COLORS
# =============================================================================

COLORS = {
    "bg": "#F5F5F5",
    "panel": "#FFFFFF",
    "card": "#FAFAFA",
    "border": "#E0E0E0",
    "border2": "#BDBDBD",
    "text": "#212121",
    "muted": "#757575",
    "dim": "#9E9E9E",
    "accent": "#1976D2",
    "accent2": "#F57C00",
    "accent3": "#388E3C",
    "accent4": "#7B1FA2",
    "run_bg": "#1976D2",
    "run_fg": "#FFFFFF",
    "danger": "#D32F2F",
    "success": "#388E3C",
    "warning": "#F57C00",
}

FONTS = {
    "title": ("Segoe UI", 22, "bold"),
    "sub": ("Segoe UI", 9),
    "lbl": ("Segoe UI", 10, "bold"),
    "body": ("Segoe UI", 10),
    "mono": ("Consolas", 9),
    "small": ("Segoe UI", 8),
    "small_b": ("Segoe UI", 8, "bold"),
    "run": ("Segoe UI", 11, "bold"),
    "stat": ("Segoe UI", 20, "bold"),
    "stat_s": ("Segoe UI", 14, "bold"),
}

# =============================================================================
# HELPER FUNCTIONS
# =============================================================================

def get_timestamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")

def ensure_directories():
    """Create necessary directories if they don't exist"""
    for dir_path in [MASTER_DIR, DATASET_DIR, OUTPUT_DIR, 
                     OUTPUT_KONSOLIDASI, OUTPUT_SPLIT_UP3, 
                     OUTPUT_SPLIT_CUSTOM, OUTPUT_REPORT]:
        dir_path.mkdir(parents=True, exist_ok=True)

def clean_filename(name: str, max_len: int = 60) -> str:
    """Clean string for use as filename"""
    if not name:
        return "DATA"
    invalid_chars = r'<>:"/\|?*'
    for c in invalid_chars:
        name = name.replace(c, "_")
    name = name.strip()
    return (name[:max_len] if len(name) > max_len else name) or "DATA"