"""
═══════════════════════════════════════════════════════════════════════════════
  VECTORIZED UTILITIES
  High-performance vectorized operations for pandas DataFrames
═══════════════════════════════════════════════════════════════════════════════
"""

import pandas as pd
import numpy as np
from typing import Dict, List, Optional, Tuple, Any

from config.settings import (
    OWNER_CODE_COLS,
    STATUS_OPERATING_KEYWORDS,
    STATUS_INACTIVE_KEYWORDS,
    STATUS_ITW_KEYWORDS,
    KMS_COLUMNS,
    KVA_COLUMNS
)


def safe_float_vec(series: pd.Series) -> pd.Series:
    """
    Vectorized safe conversion to float.
    Returns 0 for NaN or invalid values.
    """
    return pd.to_numeric(series, errors='coerce').fillna(0)


def map_owner_to_up3(
    df: pd.DataFrame,
    owner_map: Dict[str, str],
    owner_col: str = None
) -> pd.Series:
    """
    Vectorized mapping of owner codes to UP3 names.
    
    Args:
        df: DataFrame containing owner column
        owner_map: Dictionary mapping owner_code -> UP3_name
        owner_col: Owner column name (auto-detected if None)
    
    Returns:
        Series with mapped UP3 names
    """
    # Auto-detect owner column if not specified
    if owner_col is None:
        for col in OWNER_CODE_COLS:
            if col in df.columns:
                owner_col = col
                break
        
        if owner_col is None:
            return pd.Series(["UNKNOWN"] * len(df), index=df.index)
    
    # Vectorized mapping
    owner_series = df[owner_col].astype(str).str.strip()
    mapped = owner_series.map(owner_map)
    
    # Fill NaN with "UNKNOWN"
    return mapped.fillna("UNKNOWN")


def categorize_status(df: pd.DataFrame, status_col: str = None) -> pd.Series:
    """
    Vectorized categorization of asset status.
    
    Args:
        df: DataFrame containing status column
        status_col: Status column name (auto-detected if None)
    
    Returns:
        Series with categories: 'operating', 'inactive', 'itw'
    """
    # Auto-detect status column
    if status_col is None:
        for col in ["STATUS", "ASSET_STATUS", "STATUS_ASSET"]:
            if col in df.columns:
                status_col = col
                break
        
        if status_col is None:
            return pd.Series(["operating"] * len(df), index=df.index)
    
    status_series = df[status_col].astype(str).str.upper().str.strip()
    
    # Vectorized categorization using numpy where
    result = pd.Series("operating", index=df.index)
    
    # Inactive mask
    inactive_mask = pd.Series(False, index=df.index)
    for kw in STATUS_INACTIVE_KEYWORDS:
        inactive_mask |= status_series.str.contains(kw, na=False)
    
    # ITW mask
    itw_mask = pd.Series(False, index=df.index)
    for kw in STATUS_ITW_KEYWORDS:
        itw_mask |= status_series.str.contains(kw, na=False)
    
    result[inactive_mask] = "inactive"
    result[itw_mask] = "itw"
    
    return result


def extract_numeric_value(
    df: pd.DataFrame,
    hitungan_type: str,  # 'panjang' or 'kapasitas'
    kolom_nilai: str = None,
    em_col: str = None,
    kap_col: str = None
) -> pd.Series:
    """
    Vectorized extraction of numeric values (KMS or KVA).
    
    Args:
        df: DataFrame
        hitungan_type: 'panjang' or 'kapasitas'
        kolom_nilai: Specific column name for values
        em_col: END_MEASURE column name (for panjang)
        kap_col: KAPASITAS column name (for kapasitas)
    
    Returns:
        Series with numeric values
    """
    nilai = pd.Series(0.0, index=df.index)
    
    if hitungan_type == "panjang":
        # Priority: kolom_nilai > em_col
        if kolom_nilai and kolom_nilai != "NONE" and kolom_nilai in df.columns:
            nilai = safe_float_vec(df[kolom_nilai])
        elif em_col and em_col in df.columns:
            nilai = safe_float_vec(df[em_col])
        
        # Convert meters to kilometers if value > 100 (assumed meters)
        nilai = nilai.where(nilai <= 100, nilai / 1000)
        
    elif hitungan_type == "kapasitas":
        # Priority: kolom_nilai > kap_col
        if kolom_nilai and kolom_nilai != "NONE" and kolom_nilai in df.columns:
            nilai = safe_float_vec(df[kolom_nilai])
        elif kap_col and kap_col in df.columns:
            nilai = safe_float_vec(df[kap_col])
    
    return nilai


def detect_numeric_columns(df: pd.DataFrame) -> Dict[str, str]:
    """
    Auto-detect which columns contain numeric data (KMS, KVA).
    
    Returns:
        Dictionary with 'kms_col' and 'kva_col' keys
    """
    result = {"kms_col": None, "kva_col": None}
    
    # Check for KMS columns
    for col in df.columns:
        col_upper = col.upper()
        for kms_candidate in KMS_COLUMNS:
            if kms_candidate.upper() in col_upper:
                result["kms_col"] = col
                break
        if result["kms_col"]:
            break
    
    # Check for KVA columns
    for col in df.columns:
        col_upper = col.upper()
        for kva_candidate in KVA_COLUMNS:
            if kva_candidate.upper() in col_upper:
                result["kva_col"] = col
                break
        if result["kva_col"]:
            break
    
    return result


def groupby_aggregate(
    df: pd.DataFrame,
    group_cols: List[str],
    agg_dict: Dict[str, Any]
) -> pd.DataFrame:
    """
    Perform groupby aggregation with optimized settings.
    
    Args:
        df: DataFrame
        group_cols: Columns to group by
        agg_dict: Dictionary of column -> aggregation function
    
    Returns:
        Aggregated DataFrame
    """
    if not group_cols or not agg_dict:
        return pd.DataFrame()
    
    # Use observed=True for categorical groups
    grouped = df.groupby(group_cols, observed=True)
    
    return grouped.agg(agg_dict).reset_index()


def fast_concat(dfs: List[pd.DataFrame], ignore_index: bool = True) -> pd.DataFrame:
    """
    Fast concatenation of multiple DataFrames with memory optimization.
    """
    if not dfs:
        return pd.DataFrame()
    
    # Filter empty DataFrames
    non_empty = [df for df in dfs if not df.empty]
    
    if not non_empty:
        return pd.DataFrame()
    
    return pd.concat(non_empty, ignore_index=ignore_index, copy=False)


def chunk_dataframe(
    df: pd.DataFrame,
    chunk_size: int
) -> List[pd.DataFrame]:
    """
    Split DataFrame into chunks for memory-efficient processing.
    
    Args:
        df: DataFrame to split
        chunk_size: Number of rows per chunk
    
    Returns:
        List of DataFrame chunks
    """
    if len(df) <= chunk_size:
        return [df]
    
    chunks = []
    for start in range(0, len(df), chunk_size):
        end = min(start + chunk_size, len(df))
        chunks.append(df.iloc[start:end].copy())
    
    return chunks