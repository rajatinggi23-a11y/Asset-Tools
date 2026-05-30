"""
═══════════════════════════════════════════════════════════════════════════════
  CLEAN UTILITIES
  Shared functions for cleaning owner codes across all modules
═══════════════════════════════════════════════════════════════════════════════
"""

import re
import pandas as pd
from typing import List, Dict, Any


def clean_owner_code(code: str) -> str:
    """
    Clean owner code by removing non-numeric prefixes.
    
    Examples:
    - "ULP.41111" → "41111"
    - "UP2D.6156" → "6156"
    - "UP3.AMBON" → "AMBON"
    - "41111" → "41111"
    - "ULP41111" → "41111"
    - "UP3 AMBON" → "UP3 AMBON" (keep as is)
    """
    if not code or pd.isna(code):
        return ""
    
    code = str(code).strip()
    if code == "" or code == "nan":
        return ""
    
    # Pattern 1: letters followed by dot then numbers (ULP.41111)
    match = re.match(r'^[A-Za-z]+\.(\d+)$', code)
    if match:
        return match.group(1)
    
    # Pattern 2: letters followed by numbers without dot (ULP41111)
    match = re.match(r'^[A-Za-z]+(\d+)$', code)
    if match:
        return match.group(1)
    
    # Pattern 3: letters followed by dot then letters (UP3.AMBON)
    match = re.match(r'^[A-Za-z]+\.([A-Za-z]+)$', code)
    if match:
        return match.group(1)
    
    return code


def clean_owner_code_series(series: pd.Series) -> pd.Series:
    """Apply clean_owner_code to entire series"""
    return series.astype(str).apply(lambda x: clean_owner_code(x) if x and x != "nan" else "")


def build_owner_mapping(unit_master_df: pd.DataFrame, owner_col: str, up3_col: str) -> Dict[str, str]:
    """
    Build owner to UP3 mapping dictionary with both raw and cleaned keys.
    
    Args:
        unit_master_df: DataFrame from Modul_Unit_Master.xlsx
        owner_col: Name of the owner column (e.g., 'ULP_CODE')
        up3_col: Name of the UP3 column (e.g., 'UP3_NAMA')
    
    Returns:
        Dictionary mapping owner codes (raw and cleaned) to UP3 names
    """
    mapping = {}
    
    valid = unit_master_df[[owner_col, up3_col]].dropna()
    valid[owner_col] = valid[owner_col].astype(str).str.strip()
    valid[up3_col] = valid[up3_col].astype(str).str.strip()
    
    for _, row in valid.iterrows():
        raw = row[owner_col]
        cleaned = clean_owner_code(raw)
        up3 = row[up3_col]
        
        if raw and raw != "nan":
            mapping[raw] = up3
        
        if cleaned and cleaned != raw and cleaned != "nan":
            mapping[cleaned] = up3
    
    return mapping


def map_owner_to_up3(owner_series: pd.Series, mapping: Dict[str, str]) -> pd.Series:
    """
    Map owner codes to UP3 using the provided mapping.
    Tries exact match first, then cleaned match.
    """
    # Clean the owner codes for matching
    cleaned_series = clean_owner_code_series(owner_series)
    
    # Try cleaned match first
    mapped = cleaned_series.map(mapping)
    
    # If still NaN, try original string
    if mapped.isna().any():
        original_series = owner_series.astype(str).str.strip()
        mapped = mapped.fillna(original_series.map(mapping))
    
    return mapped.fillna("UNKNOWN")