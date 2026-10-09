"""
parsers/base_parser.py
======================
Abstract base class that establishes the contract all POS parsers must follow.

Every parser (CloverParser, KwickPOSParser, ToastParser, …) must:
  1. Extend BasePOSParser.
  2. Implement the `parse(file_path)` method.
  3. Return a dict that matches the intermediate dictionary contract
     documented in core/schema.py.

Includes dynamic column and sheet detection utilities powered by ColumnDetector,
and JSON config persistence helpers so mappings can be cached, inspected,
and customized.
"""

from __future__ import annotations

import json
import os
import math
from abc import ABC, abstractmethod
from datetime import datetime
from typing import Any

from parsers.column_detector import ColumnDetector


class BasePOSParser(ABC):
    """
    Contract for all POS-specific Excel parsers.

    Usage
    -----
    parser = CloverParser()
    pos_dict = parser.parse("imports/Clover_POS_Export.xlsx")
    """

    CONFIG_DIR = "configs"

    def __init__(self, config_dir: str | None = None):
        self.config_dir = config_dir or self.CONFIG_DIR
        self.detector = ColumnDetector()

    @abstractmethod
    def parse(self, file_path: str, force_detect: bool = False) -> dict:
        """
        Parse a POS Excel export and return the intermediate dictionary.

        Parameters
        ----------
        file_path : Absolute or relative path to the .xlsx export file.
        force_detect : If True, bypasses saved configs and forces re-detection.

        Returns
        -------
        dict matching the intermediate dictionary contract in core/schema.py.
        """
        raise NotImplementedError

    # ------------------------------------------------------------------
    # Config persistence helpers
    # ------------------------------------------------------------------

    def get_config_path(self, system_name: str) -> str:
        """Return the path to the config file for the given system."""
        return os.path.join(self.config_dir, f"{system_name.lower()}_column_map.json")

    def load_config(self, system_name: str) -> dict | None:
        """Load saved mapping config for a system if it exists."""
        path = self.get_config_path(system_name)
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                return None
        return None

    def save_config(self, system_name: str, config_data: dict) -> str:
        """Save detected mapping config for a system."""
        os.makedirs(self.config_dir, exist_ok=True)
        path = self.get_config_path(system_name)
        config_data["system"] = system_name
        config_data["updated_at"] = datetime.now().isoformat()
        with open(path, "w", encoding="utf-8") as f:
            json.dump(config_data, f, indent=2, ensure_ascii=False)
        return path

    # ------------------------------------------------------------------
    # Detection helpers
    # ------------------------------------------------------------------

    def detect_sheets(
        self,
        available_sheets: list[str],
        sheet_specs: dict[str, dict],
    ) -> tuple[dict[str, str | None], list[str], list[str]]:
        """Resolve sheet names using ColumnDetector."""
        return self.detector.resolve(available_sheets, sheet_specs)

    def detect_columns(
        self,
        available_columns: list[str],
        column_specs: dict[str, dict],
    ) -> tuple[dict[str, str | None], list[str], list[str]]:
        """Resolve column names using ColumnDetector."""
        return self.detector.resolve(available_columns, column_specs)

    # ------------------------------------------------------------------
    # Shared data conversion utilities available to all subclasses
    # ------------------------------------------------------------------

    @staticmethod
    def safe_float(value, default: float = 0.0) -> float:
        """Convert a value to float, returning `default` on failure."""
        try:
            if value is None:
                return default
            if isinstance(value, float) and math.isnan(value):
                return default
            return float(value)
        except (TypeError, ValueError):
            return default

    @staticmethod
    def safe_str(value, default: str = "") -> str:
        """Convert a value to stripped string, returning `default` for NaN/None."""
        if value is None:
            return default
        if isinstance(value, float) and math.isnan(value):
            return default
        return str(value).strip()

    @staticmethod
    def safe_bool(value, default: bool = False) -> bool:
        """Convert 'Yes'/'No'/True/False/1/0 to bool."""
        if isinstance(value, bool):
            return value
        if isinstance(value, (int, float)):
            if math.isnan(value):
                return default
            return bool(value)
        if isinstance(value, str):
            return value.strip().lower() in ("yes", "true", "1")
        return default
