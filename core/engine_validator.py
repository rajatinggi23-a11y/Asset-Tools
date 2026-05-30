"""
═══════════════════════════════════════════════════════════════════════════════
  MODUL ⑤ VALIDATOR (Optional)
  Pre-process validation
═══════════════════════════════════════════════════════════════════════════════
"""

from typing import Optional, List, Dict, Any, Callable
from pathlib import Path

import pandas as pd

from config.settings import EXCLUDED_SHEETS, OWNER_CODE_COLS, NAME_UP3_COLS
from utils.excel_utils import read_excel_optimized, get_sheet_names, clean_sheet_name


class ValidatorEngine:
    """Optional validator engine for pre-process validation"""
    
    def __init__(
        self,
        log_cb: Optional[Callable[[str, str], None]] = None,
        prog_cb: Optional[Callable] = None,
        cancel_check: Optional[Callable[[], bool]] = None,
        file_logger=None
    ):
        self._log = log_cb or (lambda m, t: None)
        self._prog = prog_cb or (lambda x: None)
        self._cancel = cancel_check or (lambda: False)
        self._file_logger = file_logger
    
    def _log_msg(self, msg: str, tag: str = "info"):
        self._log(msg, tag)
    
    def validate_template(self, template_path: str) -> Dict[str, Any]:
        """Validate template file structure"""
        self._log_msg(f"▸ Validating template: {Path(template_path).name}", "info")
        
        results = {
            "valid": True,
            "errors": [],
            "warnings": [],
            "sheets": get_sheet_names(template_path),
        }
        
        try:
            # Check if file exists
            if not Path(template_path).exists():
                results["valid"] = False
                results["errors"].append(f"File not found: {template_path}")
                return results
            
            sheets = results["sheets"]
            
            # Check CONFIG sheet
            if "CONFIG" not in sheets:
                results["warnings"].append("Sheet 'CONFIG' not found")
            else:
                results["has_config"] = True
            
            # Check UNIT_MASTER sheet
            if "UNIT_MASTER" not in sheets:
                results["warnings"].append("Sheet 'UNIT_MASTER' not found")
            else:
                results["has_unit_master"] = True
            
            self._log_msg(f"  ✓ {len(sheets)} sheets found", "success")
            
        except Exception as e:
            results["valid"] = False
            results["errors"].append(str(e))
        
        return results