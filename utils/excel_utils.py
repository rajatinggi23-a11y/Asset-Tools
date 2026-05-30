"""
═══════════════════════════════════════════════════════════════════════════════
  EXCEL UTILITIES - CALAMINE OPTIMIZED
  Menggunakan Calamine untuk kecepatan maksimal (10-50x lebih cepat)
═══════════════════════════════════════════════════════════════════════════════
"""

import os
import gc
import pandas as pd
from pathlib import Path
from typing import Optional, List, Dict, Any, Union

from config.settings import EXCLUDED_SHEETS


def clean_sheet_name(name: str, max_len: int = 31) -> str:
    """Clean sheet name for Excel compatibility"""
    if not name:
        return "Sheet"
    for c in r'<>:"/\|?*':
        name = name.replace(c, "_")
    name = name.replace("[", "(").replace("]", ")")
    return (name[:max_len] if len(name) > max_len else name).strip() or "Sheet"


def get_sheet_names_calamine(filepath: str) -> List[str]:
    """Get sheet names using Calamine (super fast)"""
    try:
        from calamine import CalamineParser
        parser = CalamineParser(filepath)
        return parser.sheet_names
    except (ImportError, Exception):
        # Fallback to pandas
        xl = pd.ExcelFile(filepath)
        return xl.sheet_names


def read_excel_calamine(
    filepath: str,
    sheet_name: Union[str, int] = 0,
    nrows: int = None
) -> pd.DataFrame:
    """
    Read Excel dengan Calamine - SUPER FAST!
    Priority: Calamine → pandas + calamine engine → pandas fallback
    """
    # METHOD 1: Direct Calamine (fastest)
    try:
        from calamine import CalamineParser
        parser = CalamineParser(filepath)
        
        if isinstance(sheet_name, int):
            sheet_names = parser.sheet_names
            if sheet_name < len(sheet_names):
                sheet_name = sheet_names[sheet_name]
            else:
                sheet_name = sheet_names[0]
        
        df = parser.parse_sheet(sheet_name)
        if nrows:
            df = df.head(nrows)
        return df
        
    except (ImportError, Exception):
        pass
    
    # METHOD 2: pandas with calamine engine (fast)
    try:
        if nrows:
            df = pd.read_excel(filepath, sheet_name=sheet_name, engine='calamine', nrows=nrows)
        else:
            df = pd.read_excel(filepath, sheet_name=sheet_name, engine='calamine')
        return df
    except (ImportError, Exception):
        pass
    
    # METHOD 3: pandas with openpyxl (fallback)
    try:
        engine = 'openpyxl' if filepath.endswith('.xlsx') else 'xlrd'
        if nrows:
            df = pd.read_excel(filepath, sheet_name=sheet_name, dtype=str, engine=engine, nrows=nrows)
        else:
            df = pd.read_excel(filepath, sheet_name=sheet_name, dtype=str, engine=engine)
        return df
    except Exception as e:
        return pd.DataFrame()


def read_all_sheets_calamine(filepath: str, log_cb=None) -> Dict[str, pd.DataFrame]:
    """
    Read ALL sheets from Excel using Calamine - SUPER FAST!
    """
    sheets = {}
    
    try:
        from calamine import CalamineParser
        parser = CalamineParser(filepath)
        sheet_names = parser.sheet_names
        
        for sheet_name in sheet_names:
            if sheet_name in EXCLUDED_SHEETS:
                continue
            try:
                df = parser.parse_sheet(sheet_name)
                if not df.empty:
                    sheets[sheet_name] = df
                    if log_cb:
                        log_cb(f"    Sheet '{sheet_name}': {len(df):,} rows", "dim")
            except Exception as e:
                if log_cb:
                    log_cb(f"    Sheet '{sheet_name}': error - {e}", "warning")
        
        return sheets
        
    except (ImportError, Exception) as e:
        if log_cb:
            log_cb(f"  Calamine not available: {e}, using pandas fallback", "warning")
        
        # Fallback to pandas
        xl = pd.ExcelFile(filepath)
        for sheet_name in xl.sheet_names:
            if sheet_name in EXCLUDED_SHEETS:
                continue
            try:
                df = pd.read_excel(filepath, sheet_name=sheet_name, dtype=str)
                if not df.empty:
                    sheets[sheet_name] = df
                    if log_cb:
                        log_cb(f"    Sheet '{sheet_name}': {len(df):,} rows", "dim")
            except Exception:
                pass
        
        return sheets


def read_dataframe_calamine(filepath: str, log_cb=None) -> pd.DataFrame:
    """
    Read ALL data from Excel using Calamine.
    Returns a single DataFrame with __SOURCE_SHEET__ column.
    SUPER FAST!
    """
    all_dfs = []
    
    try:
        from calamine import CalamineParser
        parser = CalamineParser(filepath)
        sheet_names = parser.sheet_names
        
        for sheet_name in sheet_names:
            if sheet_name in EXCLUDED_SHEETS:
                continue
            try:
                df = parser.parse_sheet(sheet_name)
                if not df.empty:
                    df = df.reset_index(drop=True)
                    df["__SOURCE_SHEET__"] = sheet_name
                    all_dfs.append(df)
                    if log_cb:
                        log_cb(f"    Sheet '{sheet_name}': {len(df):,} rows", "dim")
            except Exception as e:
                if log_cb:
                    log_cb(f"    Sheet '{sheet_name}': error - {e}", "warning")
        
        if all_dfs:
            combined = pd.concat(all_dfs, ignore_index=True)
            if log_cb:
                log_cb(f"  ✓ Combined {len(all_dfs)} sheets into {len(combined):,} rows", "success")
            return combined
        else:
            return pd.DataFrame()
            
    except (ImportError, Exception) as e:
        if log_cb:
            log_cb(f"  Calamine not available: {e}", "error")
        return pd.DataFrame()


def write_dataframe_to_excel(df: pd.DataFrame, filepath: str, sheet_name: str = "Sheet1", index: bool = False) -> bool:
    """Write dataframe to Excel (writing still uses openpyxl)"""
    try:
        os.makedirs(Path(filepath).parent, exist_ok=True)
        sheet_clean = clean_sheet_name(sheet_name, 31)
        with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name=sheet_clean, index=index)
        return True
    except Exception as e:
        print(f"Error writing {filepath}: {e}")
        return False


def write_dataframe_to_csv(df: pd.DataFrame, filepath: str, index: bool = False) -> bool:
    """Write dataframe to CSV"""
    try:
        os.makedirs(Path(filepath).parent, exist_ok=True)
        df.to_csv(filepath, index=index, encoding='utf-8-sig')
        return True
    except Exception as e:
        print(f"Error writing {filepath}: {e}")
        return False


def get_all_files_in_directory(directory: str, extensions: List[str] = ['.xlsx', '.xlsm']) -> List[str]:
    """Get all Excel files in directory"""
    files = []
    dir_path = Path(directory)
    if dir_path.exists():
        for ext in extensions:
            files.extend([str(f) for f in dir_path.glob(f"*{ext}")])
    return files