"""
═══════════════════════════════════════════════════════════════════════════════
  MODUL ② SPLIT - CALAMINE OPTIMIZED
  Menggunakan Calamine + Groupby Once
═══════════════════════════════════════════════════════════════════════════════
"""

import os
import gc
import time
import re
from pathlib import Path
from typing import Optional, List, Dict, Any, Callable

import pandas as pd

from config.settings import OWNER_CODE_COLS, NAME_UP3_COLS
from utils.excel_utils import read_excel_calamine, read_all_sheets_calamine, clean_sheet_name
from utils.logging_utils import FileLogger


def _clean_owner_code(code: str) -> str:
    if not code or pd.isna(code):
        return ""
    code = str(code).strip()
    if code in ("", "nan", "None"):
        return ""
    match = re.match(r'^[A-Za-z0-9]+\.(\d+)$', code)
    if match:
        return match.group(1)
    match = re.match(r'^[A-Za-z]+(\d+)$', code)
    if match:
        return match.group(1)
    return code


class SplitEngine:
    """Optimized Split Engine dengan Calamine"""
    
    def __init__(self, log_cb=None, prog_cb=None, cancel_check=None, file_logger=None):
        self._log = log_cb or (lambda m, t: None)
        self._prog = prog_cb or (lambda x: None)
        self._cancel = cancel_check or (lambda: False)
        self._file_logger = file_logger
        self._owner_to_up3: Dict[str, str] = {}
    
    def _log_msg(self, msg: str, tag: str = "info"):
        self._log(msg, tag)
        if self._file_logger:
            getattr(self._file_logger, tag if tag in ('info','warning','error') else 'info')(msg)
    
    def load_master(self, master_path: str):
        """Load UNIT_MASTER and build mapping"""
        self._log_msg("▸ Loading UNIT_MASTER...", "info")
        
        df = read_excel_calamine(master_path, sheet_name=0)
        
        # Find columns
        owner_col = None
        for col in OWNER_CODE_COLS:
            if col in df.columns:
                owner_col = col
                break
        if not owner_col:
            for col in df.columns:
                if 'ULP' in col.upper() or 'OWNER' in col.upper():
                    owner_col = col
                    break
        
        up3_col = None
        for col in NAME_UP3_COLS:
            if col in df.columns:
                up3_col = col
                break
        if not up3_col:
            for col in df.columns:
                if 'UP3' in col.upper():
                    up3_col = col
                    break
        
        if not owner_col or not up3_col:
            raise KeyError("Owner or UP3 column not found")
        
        self._log_msg(f"  Using '{owner_col}' → '{up3_col}'", "info")
        
        # Build mapping
        valid = df[[owner_col, up3_col]].dropna()
        valid[owner_col] = valid[owner_col].astype(str).str.strip()
        valid[up3_col] = valid[up3_col].astype(str).str.strip()
        
        for _, row in valid.iterrows():
            raw = row[owner_col]
            up3 = row[up3_col]
            if raw and raw != "nan" and up3 and up3 != "nan":
                self._owner_to_up3[raw] = up3
                cleaned = _clean_owner_code(raw)
                if cleaned and cleaned != raw:
                    self._owner_to_up3[cleaned] = up3
        
        self._log_msg(f"  ✓ {len(self._owner_to_up3)} ULP → UP3 mappings", "success")
    
    def run(self, data_path: str, unit_master_path: str, output_dir: str, 
            split_by: str = "UP3", out_fmt: str = "xlsx") -> Dict[str, Any]:
        t0 = time.perf_counter()
        stats = {"total_files": 0, "total_rows": 0, "total_sheets": 0, "unmapped_count": 0, "elapsed": 0}
        
        self._log_msg("═" * 50, "sep")
        self._log_msg(f"✂️ SPLIT PER {split_by} (CALAMINE)", "info")
        self._log_msg("═" * 50, "sep")
        
        self.load_master(unit_master_path)
        
        self._log_msg(f"▸ Reading data from {Path(data_path).name} with Calamine...", "info")
        
        # Read all sheets with Calamine
        all_sheets = read_all_sheets_calamine(data_path, self._log_msg)
        self._log_msg(f"  {len(all_sheets)} sheets found", "dim")
        self._prog(10)
        
        # Find owner column
        owner_col = None
        for col in OWNER_CODE_COLS:
            for df in all_sheets.values():
                if col in df.columns:
                    owner_col = col
                    break
            if owner_col:
                break
        
        if not owner_col:
            for df in all_sheets.values():
                for col in df.columns:
                    if 'OWNER' in col.upper() or 'ULP' in col.upper():
                        owner_col = col
                        break
                if owner_col:
                    break
        
        if not owner_col:
            raise KeyError(f"Owner column not found")
        
        self._log_msg(f"  Using owner column: '{owner_col}'", "info")
        
        # Combine all data with source tracking
        all_data = []
        for sname, df in all_sheets.items():
            if df.empty:
                continue
            df = df.copy()
            df["__SOURCE_SHEET__"] = sname
            
            owners = df[owner_col].astype(str).str.strip()
            mapped = owners.map(self._owner_to_up3)
            if mapped.isna().any():
                cleaned = owners.apply(_clean_owner_code)
                mapped = mapped.fillna(cleaned.map(self._owner_to_up3))
            df["__GROUP_KEY__"] = mapped.fillna("UNKNOWN")
            all_data.append(df)
        
        if not all_data:
            raise ValueError("No valid data")
        
        big_df = pd.concat(all_data, ignore_index=True)
        del all_data
        gc.collect()
        
        unmapped_count = (big_df["__GROUP_KEY__"] == "UNKNOWN").sum()
        stats["unmapped_count"] = unmapped_count
        
        self._log_msg(f"  Total rows: {len(big_df):,}, Unmapped: {unmapped_count:,}", "info")
        self._prog(30)
        
        os.makedirs(output_dir, exist_ok=True)
        
        groups = big_df.groupby("__GROUP_KEY__")
        total_groups = len(groups)
        
        for i, (group_key, group) in enumerate(groups):
            if self._cancel():
                raise InterruptedError("Process cancelled")
            
            if group_key == "UNKNOWN":
                continue
            
            group_name = clean_sheet_name(str(group_key))
            rows_written = 0
            sheets_written = 0
            
            if out_fmt == "csv":
                group_folder = Path(output_dir) / group_name
                group_folder.mkdir(parents=True, exist_ok=True)
                for sname, sgroup in group.groupby("__SOURCE_SHEET__"):
                    sgroup = sgroup.drop(columns=["__SOURCE_SHEET__", "__GROUP_KEY__"])
                    out_file = group_folder / f"{clean_sheet_name(sname)}.csv"
                    sgroup.to_csv(out_file, index=False, encoding='utf-8-sig')
                    rows_written += len(sgroup)
                    sheets_written += 1
                stats["total_files"] += sheets_written
            else:
                file_path = Path(output_dir) / f"{group_name}.xlsx"
                with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
                    for sname, sgroup in group.groupby("__SOURCE_SHEET__"):
                        sgroup = sgroup.drop(columns=["__SOURCE_SHEET__", "__GROUP_KEY__"])
                        sgroup.to_excel(writer, sheet_name=clean_sheet_name(sname, 31), index=False)
                        rows_written += len(sgroup)
                        sheets_written += 1
                stats["total_files"] += 1
            
            stats["total_rows"] += rows_written
            stats["total_sheets"] += sheets_written
            self._log_msg(f"  ✓ {group_name}: {sheets_written} sheets, {rows_written:,} rows", "success")
            pct = 30 + (i + 1) / total_groups * 60
            self._prog(pct)
        
        stats["elapsed"] = round(time.perf_counter() - t0, 2)
        self._log_msg(f"✅ DONE: {stats['total_files']} files, {stats['total_rows']:,} rows, {stats['elapsed']}s", "success")
        
        return stats