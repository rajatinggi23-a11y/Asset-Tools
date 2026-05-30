"""
═══════════════════════════════════════════════════════════════════════════════
  MODUL ③ ADVANCED SPLIT - CALAMINE OPTIMIZED
═══════════════════════════════════════════════════════════════════════════════
"""

import os
import gc
import time
from pathlib import Path
from typing import Optional, List, Dict, Any, Callable

import pandas as pd

from utils.excel_utils import read_all_sheets_calamine, clean_sheet_name
from utils.logging_utils import FileLogger


class AdvancedSplitEngine:
    """Optimized Advanced Split Engine dengan Calamine"""
    
    def __init__(self, log_cb=None, prog_cb=None, cancel_check=None, file_logger=None):
        self._log = log_cb or (lambda m, t: None)
        self._prog = prog_cb or (lambda x: None)
        self._cancel = cancel_check or (lambda: False)
        self._file_logger = file_logger
    
    def _log_msg(self, msg: str, tag: str = "info"):
        self._log(msg, tag)
        if self._file_logger:
            getattr(self._file_logger, tag if tag in ('info','warning','error') else 'info')(msg)
    
    def run(self, data_path: str, output_dir: str, split_col: str, 
            selected_sheets: List[str] = None, out_fmt: str = "xlsx") -> Dict[str, Any]:
        t0 = time.perf_counter()
        stats = {"total_files": 0, "total_rows": 0, "total_sheets": 0, "elapsed": 0}
        
        self._log_msg("═" * 50, "sep")
        self._log_msg(f"🔀 ADVANCED SPLIT BY '{split_col}' (CALAMINE)", "info")
        self._log_msg("═" * 50, "sep")
        
        self._log_msg(f"▸ Reading data from {Path(data_path).name} with Calamine...", "info")
        
        # Read all sheets with Calamine
        all_sheets = read_all_sheets_calamine(data_path, self._log_msg)
        
        # Filter selected sheets if specified
        if selected_sheets:
            all_sheets = {k: v for k, v in all_sheets.items() if k in selected_sheets}
        
        self._log_msg(f"  {len(all_sheets)} sheets to process", "dim")
        self._prog(10)
        
        # Combine data with source tracking
        all_data = []
        skipped_sheets = []
        
        for sname, df in all_sheets.items():
            if df.empty:
                continue
            if split_col not in df.columns:
                skipped_sheets.append(sname)
                self._log_msg(f"  [SKIP] '{sname}': column '{split_col}' not found", "warning")
                continue
            
            df = df.copy()
            df["__SOURCE_SHEET__"] = sname
            split_vals = df[split_col].fillna("BLANK").astype(str).str.strip()
            df["__GROUP_KEY__"] = split_vals
            all_data.append(df)
        
        if not all_data:
            raise ValueError(f"No data with column '{split_col}'")
        
        big_df = pd.concat(all_data, ignore_index=True)
        del all_data
        gc.collect()
        
        self._log_msg(f"  Total rows: {len(big_df):,}", "info")
        self._prog(30)
        
        os.makedirs(output_dir, exist_ok=True)
        
        groups = big_df.groupby("__GROUP_KEY__")
        total_groups = len(groups)
        
        for i, (group_key, group) in enumerate(groups):
            if self._cancel():
                raise InterruptedError("Process cancelled")
            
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