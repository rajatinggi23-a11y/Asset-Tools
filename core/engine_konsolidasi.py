"""
═══════════════════════════════════════════════════════════════════════════════
  MODUL ① KONSOLIDASI - CALAMINE OPTIMIZED
  Menggunakan Calamine untuk kecepatan maksimal
═══════════════════════════════════════════════════════════════════════════════
"""

import os
import gc
import time
import re
from pathlib import Path
from collections import defaultdict
from typing import Optional, List, Dict, Any, Callable

import pandas as pd

from config.settings import EXCLUDED_SHEETS, OWNER_CODE_COLS, NAME_UP3_COLS
from utils.excel_utils import (
    read_excel_calamine,
    read_all_sheets_calamine,
    write_dataframe_to_csv,
    clean_sheet_name
)
from utils.logging_utils import FileLogger


def _clean_owner_code(code: str) -> str:
    """Clean owner code for mapping"""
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


class KonsolidasiEngine:
    """Optimized Konsolidasi Engine dengan Calamine"""
    
    def __init__(self, log_cb=None, prog_cb=None, cancel_check=None, file_logger=None):
        self._log = log_cb or (lambda m, t: None)
        self._prog = prog_cb or (lambda x: None)
        self._cancel = cancel_check or (lambda: False)
        self._file_logger = file_logger
        self._lookup: Dict[str, str] = {}
    
    def _log_msg(self, msg: str, tag: str = "info"):
        self._log(msg, tag)
        if self._file_logger:
            getattr(self._file_logger, tag if tag in ('info','warning','error') else 'info')(msg)
    
    def _load_template_structure(self, template_path: str) -> Dict[str, List[str]]:
        """Load column structure from template"""
        self._log_msg("▸ Loading template structure...", "info")
        
        structure = {}
        xl = pd.ExcelFile(template_path)
        
        for sheet in xl.sheet_names:
            if sheet in EXCLUDED_SHEETS:
                continue
            df = read_excel_calamine(template_path, sheet, nrows=0)
            structure[sheet] = list(df.columns)
            self._log_msg(f"  ✓ Sheet '{sheet}': {len(df.columns)} columns", "dim")
        
        return structure
    
    def _load_unit_master(self, unit_master_path: str) -> Dict[str, str]:
        """Load UNIT_MASTER and build lookup"""
        self._log_msg("▸ Loading UNIT_MASTER for mapping...", "info")
        
        df = read_excel_calamine(unit_master_path, sheet_name=0)
        
        # Find owner column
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
        
        # Find UP3 column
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
            raise KeyError(f"Owner or UP3 column not found")
        
        self._log_msg(f"  Using '{owner_col}' → '{up3_col}'", "info")
        
        # Build lookup
        valid = df[[owner_col, up3_col]].dropna()
        valid[owner_col] = valid[owner_col].astype(str).str.strip()
        valid[up3_col] = valid[up3_col].astype(str).str.strip()
        
        self._lookup = {}
        for _, row in valid.iterrows():
            raw = row[owner_col]
            up3 = row[up3_col]
            if raw and raw != "nan" and up3 and up3 != "nan":
                self._lookup[raw] = up3
                cleaned = _clean_owner_code(raw)
                if cleaned and cleaned != raw:
                    self._lookup[cleaned] = up3
        
        self._log_msg(f"  ✓ {len(self._lookup)} owner → UP3 mappings", "success")
        return self._lookup
    
    def _process_sheet(self, sheet_name: str, frames: List[pd.DataFrame], template_columns: List[str]) -> Optional[pd.DataFrame]:
        """Process a single sheet"""
        if not frames or self._cancel():
            return None
        
        combined = pd.concat(frames, ignore_index=True)
        if combined.empty:
            return None
        
        # Add missing columns
        missing = set(template_columns) - set(combined.columns)
        if missing:
            for col in missing:
                combined[col] = pd.NA
        
        # Reorder columns
        existing_cols = [c for c in template_columns if c in combined.columns]
        if existing_cols:
            combined = combined[existing_cols]
        
        # Map owner to UP3
        owner_col = None
        for col in ['OWNER_ASET', 'OWNER_ASSET', 'ULP_CODE']:
            if col in combined.columns:
                owner_col = col
                break
        
        if owner_col and self._lookup:
            owners = combined[owner_col].astype(str).str.strip()
            mapped = owners.map(self._lookup)
            
            # Try cleaned version
            if mapped.isna().any():
                cleaned = owners.apply(_clean_owner_code)
                mapped = mapped.fillna(cleaned.map(self._lookup))
            
            if "UP3" in combined.columns:
                combined["UP3"] = mapped.where(mapped.notna(), combined["UP3"])
            else:
                combined["UP3"] = mapped
        
        combined = combined.dropna(how="all")
        return combined if not combined.empty else None
    
    def run(self, template_path: str, unit_master_path: str, source_paths: List[str], 
            output_path: str, out_fmt: str = "xlsx") -> Dict[str, Any]:
        t0 = time.perf_counter()
        stats = {"written": 0, "skipped": 0, "rows": 0, "elapsed": 0}
        
        self._log_msg("═" * 50, "sep")
        self._log_msg("📦 KONSOLIDASI MULTI-FILE (CALAMINE)", "info")
        self._log_msg("═" * 50, "sep")
        
        # Load template
        template_structure = self._load_template_structure(template_path)
        
        # Load unit master
        self._load_unit_master(unit_master_path)
        
        # Read all source files with Calamine
        self._log_msg(f"▸ Reading {len(source_paths)} source files with Calamine...", "info")
        
        all_sheets: Dict[str, List[pd.DataFrame]] = defaultdict(list)
        
        for i, fpath in enumerate(source_paths):
            if self._cancel():
                raise InterruptedError("Process cancelled")
            
            sheets = read_all_sheets_calamine(fpath, self._log_msg)
            for sname, df in sheets.items():
                if sname in template_structure:
                    all_sheets[sname].append(df)
            
            self._log_msg(f"  + {Path(fpath).name}", "dim")
            pct = (i + 1) / len(source_paths) * 30
            self._prog(pct)
            gc.collect()
        
        # Process each sheet
        sheet_names = [s for s in template_structure.keys() if s in all_sheets]
        total_sheets = len(sheet_names)
        
        self._log_msg(f"▸ Processing {total_sheets} sheets...", "info")
        
        os.makedirs(Path(output_path).parent, exist_ok=True)
        
        if out_fmt == "csv":
            out_dir = Path(output_path).with_suffix("")
            out_dir.mkdir(parents=True, exist_ok=True)
            
            for i, sname in enumerate(sheet_names):
                if self._cancel():
                    raise InterruptedError("Process cancelled")
                
                result = self._process_sheet(sname, all_sheets.get(sname, []), template_structure[sname])
                
                if result is None or result.empty:
                    stats["skipped"] += 1
                    self._log_msg(f"  [SKIP] '{sname}'", "warning")
                else:
                    out_file = out_dir / f"{clean_sheet_name(sname)}.csv"
                    result.to_csv(out_file, index=False, encoding='utf-8-sig')
                    stats["written"] += 1
                    stats["rows"] += len(result)
                    self._log_msg(f"  [OK] '{sname}' — {len(result):,} rows", "success")
                
                pct = 30 + (i + 1) / total_sheets * 60
                self._prog(pct)
        else:
            with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
                for i, sname in enumerate(sheet_names):
                    if self._cancel():
                        raise InterruptedError("Process cancelled")
                    
                    result = self._process_sheet(sname, all_sheets.get(sname, []), template_structure[sname])
                    
                    if result is None or result.empty:
                        stats["skipped"] += 1
                        self._log_msg(f"  [SKIP] '{sname}'", "warning")
                    else:
                        sheet_clean = clean_sheet_name(sname, 31)
                        result.to_excel(writer, sheet_name=sheet_clean, index=False)
                        stats["written"] += 1
                        stats["rows"] += len(result)
                        self._log_msg(f"  [OK] '{sname}' — {len(result):,} rows", "success")
                    
                    pct = 30 + (i + 1) / total_sheets * 60
                    self._prog(pct)
        
        stats["elapsed"] = round(time.perf_counter() - t0, 2)
        self._log_msg(f"✅ DONE: {stats['written']} sheets, {stats['rows']:,} rows, {stats['elapsed']}s", "success")
        
        return stats