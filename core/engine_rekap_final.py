"""
═══════════════════════════════════════════════════════════════════════════════
  MODUL ④ REKAP REPORT - CALAMINE OPTIMIZED
  Menggunakan Calamine untuk kecepatan maksimal
═══════════════════════════════════════════════════════════════════════════════
"""

import os
import gc
import time
import re
from pathlib import Path
from collections import defaultdict
from typing import Optional, List, Dict, Any, Callable, Tuple, Set
from copy import copy as _copy

import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from config.settings import (
    STATUS_OPERATING_KEYWORDS, STATUS_INACTIVE_KEYWORDS, STATUS_ITW_KEYWORDS,
    EXCLUDED_SHEETS
)
from utils.excel_utils import read_dataframe_calamine
from utils.logging_utils import FileLogger


def clean_sheet_name(name: str, max_len: int = 31) -> str:
    if not name:
        return "Sheet"
    for c in r'<>:"/\|?*':
        name = name.replace(c, "_")
    name = name.replace("[", "(").replace("]", ")")
    return (name[:max_len] if len(name) > max_len else name).strip() or "Sheet"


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


class RekapEngineFinal:
    """SUPER FAST Rekap Engine dengan Calamine"""
    
    def __init__(self, log_cb=None, prog_cb=None, cancel_check=None, file_logger=None):
        self._log = log_cb or (lambda m, t: None)
        self._prog = prog_cb or (lambda x: None)
        self._cancel = cancel_check or (lambda: False)
        self._file_logger = file_logger
        
        self._kode_to_template: Dict[str, Dict] = {}
        self._ulp_to_up3: Dict[str, str] = {}
        self._ulp_to_uid: Dict[str, str] = {}
        self._subclass_to_kode: Dict[str, str] = {}
        self._kode_needs_kms: Set[str] = set()
        self._kode_needs_kva: Set[str] = set()
    
    def _log_msg(self, msg: str, tag: str = "info"):
        self._log(msg, tag)
        if self._file_logger:
            getattr(self._file_logger, tag if tag in ('info','warning','error') else 'info')(msg)
    
    def load_template(self, template_path: str) -> Tuple[List[Dict], Workbook, any, str]:
        self._log_msg("▸ Loading template...", "info")
        
        wb = load_workbook(template_path)
        template_sheet = None
        for s in wb.sheetnames:
            if "{{UP3" in s or s not in ["UNIT_MASTER", "CONFIG"]:
                template_sheet = s
                break
        if not template_sheet:
            template_sheet = wb.sheetnames[0]
        
        ws = wb[template_sheet]
        
        template_rows = []
        for r in range(9, ws.max_row + 1):
            jenis = ws.cell(r, 3).value
            if not jenis or str(jenis).strip() in ("", "None"):
                continue
            
            kode = str(ws.cell(r, 4).value or "").strip().upper()
            if kode:
                self._kode_to_template[kode] = {
                    "row": r,
                    "no": str(ws.cell(r, 1).value or "").strip(),
                    "kelompok_asset": str(ws.cell(r, 2).value or "").strip(),
                    "jenis_asset": str(jenis).strip(),
                    "kode_asset": kode,
                }
            
            template_rows.append({
                "row": r,
                "no": str(ws.cell(r, 1).value or "").strip(),
                "kelompok_asset": str(ws.cell(r, 2).value or "").strip(),
                "jenis_asset": str(jenis).strip(),
                "kode_asset": kode,
            })
        
        self._log_msg(f"  ✓ {len(self._kode_to_template)} asset types", "success")
        return template_rows, template_sheet, ws, wb
    
    def load_config(self, set_report_path: str):
        self._log_msg("▸ Loading config...", "info")
        
        try:
            df = pd.read_excel(set_report_path, sheet_name="JENIS_ASSET", dtype=str)
            df.columns = [str(c).strip() for c in df.columns]
            
            for _, row in df.iterrows():
                subclass = str(row.get("SUBCLASS", "")).strip().upper()
                kode = str(row.get("KODE_ASSET", row.get("KODE ASSET", ""))).strip().upper()
                set_type = str(row.get("SET", "")).strip().upper()
                
                if subclass and subclass != "NAN" and kode and kode != "NAN":
                    self._subclass_to_kode[subclass] = kode
                    if "ENDMEASURE" in set_type:
                        self._kode_needs_kms.add(kode)
                    if "KVA" in set_type:
                        self._kode_needs_kva.add(kode)
            
            self._log_msg(f"  ✓ {len(self._subclass_to_kode)} SUBCLASS mappings", "success")
            self._log_msg(f"  ✓ {len(self._kode_needs_kms)} assets need KMS", "info")
            self._log_msg(f"  ✓ {len(self._kode_needs_kva)} assets need KVA", "info")
        except Exception as e:
            self._log_msg(f"  ⚠ Error: {e}", "warning")
    
    def load_owner_mapping(self, unit_master_path: str):
        self._log_msg("▸ Loading ULP → UP3 mapping...", "info")
        
        try:
            df = pd.read_excel(unit_master_path, sheet_name=0, dtype=str)
            df.columns = [str(c).strip().upper() for c in df.columns]
            
            ulp_col = None
            for col in df.columns:
                if 'ULP_CODE' in col or col == 'ULP':
                    ulp_col = col
                    break
            if not ulp_col:
                for col in df.columns:
                    if 'ULP' in col:
                        ulp_col = col
                        break
            
            up3_col = None
            for col in df.columns:
                if 'UP3_NAMA' in col or col == 'UP3':
                    up3_col = col
                    break
            if not up3_col:
                for col in df.columns:
                    if 'UP3' in col:
                        up3_col = col
                        break
            
            uid_col = None
            for col in df.columns:
                if 'UID_NAMA' in col or col == 'UID':
                    uid_col = col
                    break
            
            if not ulp_col or not up3_col:
                self._log_msg(f"  ⚠ Columns not found", "warning")
                return
            
            self._log_msg(f"  Using '{ulp_col}' → '{up3_col}'", "info")
            
            valid = df[[ulp_col, up3_col]].dropna()
            valid[ulp_col] = valid[ulp_col].astype(str).str.strip()
            valid[up3_col] = valid[up3_col].astype(str).str.strip()
            
            for _, row in valid.iterrows():
                raw = row[ulp_col]
                up3 = row[up3_col]
                if raw and raw != "nan" and up3 and up3 != "nan":
                    self._ulp_to_up3[raw] = up3
                    cleaned = _clean_owner_code(raw)
                    if cleaned and cleaned != raw:
                        self._ulp_to_up3[cleaned] = up3
            
            if uid_col:
                valid_uid = df[[ulp_col, uid_col]].dropna()
                valid_uid[ulp_col] = valid_uid[ulp_col].astype(str).str.strip()
                valid_uid[uid_col] = valid_uid[uid_col].astype(str).str.strip()
                for _, row in valid_uid.iterrows():
                    raw = row[ulp_col]
                    uid = row[uid_col]
                    if raw and raw != "nan" and uid and uid != "nan":
                        self._ulp_to_uid[raw] = uid
                        cleaned = _clean_owner_code(raw)
                        if cleaned and cleaned != raw:
                            self._ulp_to_uid[cleaned] = uid
            
            self._log_msg(f"  ✓ {len(self._ulp_to_up3)} ULP → UP3 mappings", "success")
        except Exception as e:
            self._log_msg(f"  ✗ Error: {e}", "error")
    
    def process_data(self, df: pd.DataFrame) -> Dict[str, Dict]:
        if df.empty:
            return {}
        
        self._log_msg(f"  Processing {len(df):,} rows...", "info")
        
        # Show sample SUBCLASS from data
        unique_subclass = df["SUBCLASS"].dropna().unique()[:10]
        self._log_msg(f"  Sample SUBCLASS in data: {list(unique_subclass)}", "dim")
        
        # Clean SUBCLASS
        df["SUBCLASS"] = df["SUBCLASS"].astype(str).str.upper().str.strip()
        df["KODE_ASSET"] = df["SUBCLASS"].map(self._subclass_to_kode)
        
        # Count mapping
        mapped_count = df["KODE_ASSET"].notna().sum()
        unmapped_count = (~df["KODE_ASSET"].notna()).sum()
        self._log_msg(f"  Mapped: {mapped_count:,}, Unmapped: {unmapped_count:,}", "info")
        
        # Show unmapped SUBCLASS
        if unmapped_count > 0:
            unmapped_subs = df[df["KODE_ASSET"].isna()]["SUBCLASS"].value_counts().head(10)
            self._log_msg(f"  UNMAPPED SUBCLASS (add to Modul_Set_Report):", "warning")
            for sub, cnt in unmapped_subs.items():
                if sub and sub != "nan":
                    self._log_msg(f"    '{sub}': {cnt} rows", "warning")
        
        df_mapped = df[df["KODE_ASSET"].notna()].copy()
        if df_mapped.empty:
            self._log_msg("  ⚠ No SUBCLASS matched!", "error")
            return {}
        
        # Map owner to UP3
        owner_col = "ULP_CODE" if "ULP_CODE" in df_mapped.columns else ("OWNER_ASET" if "OWNER_ASET" in df_mapped.columns else None)
        
        if owner_col:
            owners = df_mapped[owner_col].astype(str).str.strip()
            df_mapped["UP3"] = owners.map(self._ulp_to_up3)
            if df_mapped["UP3"].isna().any():
                cleaned = owners.apply(_clean_owner_code)
                df_mapped["UP3"] = df_mapped["UP3"].fillna(cleaned.map(self._ulp_to_up3))
            df_mapped["UP3"] = df_mapped["UP3"].fillna("UNKNOWN")
            
            unknown_count = (df_mapped["UP3"] == "UNKNOWN").sum()
            if unknown_count > 0:
                self._log_msg(f"  ⚠ {unknown_count} rows with UNKNOWN UP3", "warning")
        else:
            df_mapped["UP3"] = "UNKNOWN"
        
        # KMS from END_MEASURE
        self._log_msg("  Extracting KMS from END_MEASURE...", "info")
        df_mapped["KMS"] = 0.0
        for col in ["END_MEASURE", "PANJANG", "LENGTH"]:
            if col in df_mapped.columns:
                self._log_msg(f"    Using column: '{col}'", "dim")
                for kode in self._kode_needs_kms:
                    mask = df_mapped["KODE_ASSET"] == kode
                    if mask.any():
                        vals = pd.to_numeric(df_mapped.loc[mask, col], errors='coerce').fillna(0)
                        vals = vals.where(vals <= 100, vals / 1000)
                        df_mapped.loc[mask, "KMS"] = vals
                        self._log_msg(f"      {kode}: {vals.sum():.3f} KM", "dim")
                break
        
        # KVA from KAPASITAS
        self._log_msg("  Extracting KVA from KAPASITAS...", "info")
        df_mapped["KVA"] = 0
        for col in ["KAPASITAS", "KAPASITAS_TRAFO", "KVA", "DAYA"]:
            if col in df_mapped.columns:
                self._log_msg(f"    Using column: '{col}'", "dim")
                for kode in self._kode_needs_kva:
                    mask = df_mapped["KODE_ASSET"] == kode
                    if mask.any():
                        vals = pd.to_numeric(df_mapped.loc[mask, col], errors='coerce').fillna(0)
                        df_mapped.loc[mask, "KVA"] = vals.astype(int)
                        self._log_msg(f"      {kode}: {vals.sum():.0f} KVA", "dim")
                break
        
        # Status
        if "STATUS" in df_mapped.columns:
            status = df_mapped["STATUS"].astype(str).str.upper().str.strip()
            df_mapped["STATUS_CAT"] = "operating"
            for kw in STATUS_INACTIVE_KEYWORDS:
                df_mapped.loc[status.str.contains(kw, na=False), "STATUS_CAT"] = "inactive"
            for kw in STATUS_ITW_KEYWORDS:
                df_mapped.loc[status.str.contains(kw, na=False), "STATUS_CAT"] = "itw"
            self._log_msg(f"  Status: operating={sum(df_mapped['STATUS_CAT']=='operating'):,}, inactive={sum(df_mapped['STATUS_CAT']=='inactive'):,}, itw={sum(df_mapped['STATUS_CAT']=='itw'):,}", "info")
        else:
            df_mapped["STATUS_CAT"] = "operating"
        
        # Aggregate
        summary = defaultdict(lambda: defaultdict(lambda: {
            "total": 0, "operating": 0, "inactive": 0, "itw": 0, "kms": 0.0, "kva": 0
        }))
        
        for (up3, kode), group in df_mapped.groupby(["UP3", "KODE_ASSET"]):
            if up3 == "UNKNOWN":
                continue
            rec = summary[up3][kode]
            rec["total"] = len(group)
            rec["operating"] = (group["STATUS_CAT"] == "operating").sum()
            rec["inactive"] = (group["STATUS_CAT"] == "inactive").sum()
            rec["itw"] = (group["STATUS_CAT"] == "itw").sum()
            rec["kms"] = group["KMS"].sum()
            rec["kva"] = int(group["KVA"].sum())
        
        self._log_msg(f"  ✓ {len(summary)} UP3 found", "success")
        return dict(summary)
    
    def write_report_sheet(self, wb_out, ws_tpl, up3_name, uid_name, data, template_rows, filter_mode):
        ws = wb_out.create_sheet(title=clean_sheet_name(up3_name, 31)[:31])
        
        for r in range(1, ws_tpl.max_row + 1):
            for c in range(1, ws_tpl.max_column + 1):
                src = ws_tpl.cell(r, c)
                dst = ws.cell(r, c)
                dst.value = src.value
                if src.has_style:
                    dst.font = _copy(src.font)
                    dst.fill = _copy(src.fill)
                    dst.border = _copy(src.border)
                    dst.alignment = _copy(src.alignment)
        
        for mr in ws_tpl.merged_cells.ranges:
            ws.merge_cells(str(mr))
        
        for r in range(1, 9):
            for c in range(1, ws_tpl.max_column + 1):
                cell = ws.cell(r, c)
                if isinstance(cell.value, str):
                    cell.value = (cell.value
                                  .replace("{{UP3_KODE}}", up3_name)
                                  .replace("{{UP3_NAMA}}", up3_name)
                                  .replace("{{UID_NAMA}}", uid_name or ""))
        
        fmt_int = "#,##0"
        fmt_kms = "#,##0.000"
        
        rows_to_remove = []
        for tmpl in template_rows:
            rn = tmpl["row"]
            kode = tmpl["kode_asset"]
            if not kode:
                continue
            
            rec = data.get(kode)
            
            if rec and rec["total"] > 0:
                ws.cell(rn, 5).value = rec["total"]
                ws.cell(rn, 5).number_format = fmt_int
                ws.cell(rn, 6).value = rec["operating"]
                ws.cell(rn, 6).number_format = fmt_int
                ws.cell(rn, 7).value = rec["inactive"]
                ws.cell(rn, 7).number_format = fmt_int
                ws.cell(rn, 8).value = rec["itw"]
                ws.cell(rn, 8).number_format = fmt_int
                ws.cell(rn, 9).value = rec["kms"] if rec["kms"] > 0 else None
                ws.cell(rn, 9).number_format = fmt_kms
                ws.cell(rn, 10).value = rec["kva"] if rec["kva"] > 0 else None
                ws.cell(rn, 10).number_format = fmt_int
            else:
                for c in range(5, 11):
                    ws.cell(rn, c).value = None
                if filter_mode == 1:
                    rows_to_remove.append(rn)
        
        if filter_mode == 1 and rows_to_remove:
            for r in sorted(rows_to_remove, reverse=True):
                ws.delete_rows(r)
            no = 1
            for r in range(9, ws.max_row + 1):
                if ws.cell(r, 3).value:
                    ws.cell(r, 1).value = no
                    no += 1
        
        lr = ws.max_row
        for ci in [5, 6, 7, 8, 10]:
            col = get_column_letter(ci)
            cell = ws.cell(lr, ci)
            cell.value = f"=SUM({col}9:{col}{lr-1})"
            cell.number_format = fmt_int
        
        col = get_column_letter(9)
        cell = ws.cell(lr, 9)
        cell.value = f"=SUM({col}9:{col}{lr-1})"
        cell.number_format = fmt_kms
    
    def run(self, data_path, unit_master_path, report_template_path, set_report_path, 
            output_dir, filter_mode=2, uid_value=""):
        t0 = time.perf_counter()
        output_path = Path(output_dir)
        
        self._log_msg("═" * 50, "sep")
        self._log_msg("📊 REKAP ASSET DISTRIBUSI (CALAMINE)", "info")
        self._log_msg("═" * 50, "sep")
        
        # Load all configurations
        template_rows, _, ws_tpl, wb_tpl = self.load_template(report_template_path)
        self.load_config(set_report_path)
        self.load_owner_mapping(unit_master_path)
        self._prog(10)
        
        # Read ALL data with Calamine (SUPER FAST!)
        self._log_msg(f"▸ Reading data from {Path(data_path).name} with Calamine...", "info")
        df = read_dataframe_calamine(data_path, self._log_msg)
        
        if df.empty:
            self._log_msg("  ✗ No data found!", "error")
            return {"reports": 0, "elapsed": 0, "output_file": ""}
        
        self._prog(40)
        
        # Process data
        self._log_msg("▸ Processing data...", "info")
        summary = self.process_data(df)
        
        if not summary:
            self._log_msg("  ✗ No data matched after processing!", "error")
            return {"reports": 0, "elapsed": 0, "output_file": ""}
        
        self._prog(60)
        
        # Create output
        output_path.mkdir(parents=True, exist_ok=True)
        wb_out = Workbook()
        wb_out.remove(wb_out.active)
        
        up3_list = sorted([u for u in summary.keys() if u != "UNKNOWN"]) or ["DATA"]
        
        self._log_msg(f"▸ Generating {len(up3_list)} report sheets...", "info")
        
        for i, up3 in enumerate(up3_list):
            if self._cancel():
                raise InterruptedError("Cancelled")
            uid = uid_value or self._ulp_to_uid.get(up3, "")
            self.write_report_sheet(wb_out, ws_tpl, up3, uid, summary.get(up3, {}), template_rows, filter_mode)
            self._log_msg(f"  ✓ {up3[:30]}", "success")
            self._prog(60 + (i+1)/len(up3_list)*35)
        
        out_file = output_path / f"REPORT_{Path(data_path).stem}.xlsx"
        wb_out.save(str(out_file))
        wb_tpl.close()
        
        elapsed = round(time.perf_counter() - t0, 2)
        self._log_msg(f"✅ SELESAI: {len(up3_list)} reports, {elapsed}s", "success")
        self._log_msg(f"📁 Output: {out_file}", "info")
        
        return {"reports": len(up3_list), "elapsed": elapsed, "output_file": str(out_file)}