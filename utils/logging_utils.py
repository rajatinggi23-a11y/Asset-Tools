"""
═══════════════════════════════════════════════════════════════════════════════
  LOGGING UTILITIES
═══════════════════════════════════════════════════════════════════════════════
"""

import os
import time
import logging
from pathlib import Path
from datetime import datetime
from typing import Optional, Callable, List, Dict, Any
from dataclasses import dataclass, field


def format_eta(seconds: Optional[float]) -> str:
    """Format ETA seconds into human readable string"""
    if seconds is None or seconds < 0:
        return "calculating..."
    elif seconds > 3600:
        hours = int(seconds // 3600)
        minutes = int((seconds % 3600) // 60)
        return f"{hours}h {minutes}m"
    elif seconds > 60:
        minutes = int(seconds // 60)
        secs = int(seconds % 60)
        return f"{minutes}m {secs}s"
    else:
        return f"{int(seconds)}s"


def format_size(size_bytes: int) -> str:
    """Format bytes to human readable"""
    if size_bytes < 1024:
        return f"{size_bytes} B"
    elif size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.1f} KB"
    elif size_bytes < 1024 * 1024 * 1024:
        return f"{size_bytes / (1024 * 1024):.1f} MB"
    else:
        return f"{size_bytes / (1024 * 1024 * 1024):.2f} GB"


@dataclass
class ProgressData:
    current: int = 0
    total: int = 0
    percentage: float = 0.0
    elapsed: float = 0.0
    eta: Optional[float] = None
    eta_str: str = ""


class ProgressTracker:
    """Progress tracker with ETA calculation"""
    
    def __init__(self, total: int, callback: Optional[Callable] = None):
        self.total = total
        self.current = 0
        self.callback = callback
        self.start_time = time.time()
        self._history: List[tuple] = []
    
    def update(self, increment: int = 1):
        self.current = min(self.current + increment, self.total)
        self._notify()
    
    def set(self, value: int):
        self.current = min(value, self.total)
        self._notify()
    
    def _calculate_eta(self) -> Optional[float]:
        if self.current == 0 or len(self._history) < 2:
            return None
        
        self._history.append((time.time(), self.current))
        if len(self._history) > 20:
            self._history.pop(0)
        
        times = [t for t, _ in self._history]
        progresses = [p for _, p in self._history]
        
        if times[-1] == times[0]:
            return None
        
        rate = (progresses[-1] - progresses[0]) / (times[-1] - times[0])
        if rate <= 0:
            return None
        
        remaining = self.total - self.current
        return remaining / rate
    
    def _notify(self):
        if self.callback:
            elapsed = time.time() - self.start_time
            eta = self._calculate_eta()
            percentage = (self.current / self.total * 100) if self.total > 0 else 0
            
            data = ProgressData(
                current=self.current,
                total=self.total,
                percentage=percentage,
                elapsed=elapsed,
                eta=eta,
                eta_str=format_eta(eta)
            )
            self.callback(data)


class FileLogger:
    """File-based logger"""
    
    def __init__(self, name: str, log_dir: str):
        self.name = name
        self.log_dir = log_dir
        self.logger = None
        self._setup()
    
    def _setup(self):
        os.makedirs(self.log_dir, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        log_file = os.path.join(self.log_dir, f"LOG_{self.name}_{timestamp}.txt")
        
        self.logger = logging.getLogger(f"{self.name}_{timestamp}")
        self.logger.setLevel(logging.DEBUG)
        
        handler = logging.FileHandler(log_file, encoding='utf-8')
        handler.setFormatter(logging.Formatter(
            "[%(asctime)s] %(levelname)s  %(message)s",
            datefmt="%H:%M:%S"
        ))
        self.logger.addHandler(handler)
    
    def info(self, msg: str):
        if self.logger:
            self.logger.info(msg)
    
    def warning(self, msg: str):
        if self.logger:
            self.logger.warning(msg)
    
    def error(self, msg: str):
        if self.logger:
            self.logger.error(msg)