"""
parsers/base_parser.py
======================
Abstract Base Class establishing the contract that all POS parsers must follow.

DESIGN PATTERN & PIPELINE ROLE:
-------------------------------
Stage 1 of the pipeline is responsible for parsing POS-specific Excel exports
(Clover, KwickPOS, Toast, etc.) into the standardized Intermediate Dictionary
defined in `core/schema.py`.

Every POS parser:
  1. Extends `BasePOSParser`.
  2. Implements `parse(file_path, force_detect) -> dict`.
  3. Uses `ColumnDetector` to dynamically match workbook sheet and column names.
  4. Persists the resolved mappings in `configs/<system>_column_map.json`.
  5. Uses safe type conversion utilities (`safe_float`, `safe_str`, `safe_bool`)
     to avoid runtime exceptions from empty cells, NaNs, or unexpected types.

CRITICAL RULE:
--------------
Parsers MUST NOT apply audit rules. Parsers only extract and normalize data.
Audit rules belong exclusively in `core/audit_engine.py` (Stage 2).
"""

from __future__ import annotations

import json
import os
import sys
import math
from abc import ABC, abstractmethod
from datetime import datetime
from typing import Any

import pandas as pd

from menu_visualizer.parsers.column_detector import ColumnDetector


class BasePOSParser(ABC):
    """
    Abstract Base Class for POS Excel extractors.

    Provides common functionality for dynamic column/sheet detection,
    configuration persistence, and robust data cleaning.

    Attributes
    ----------
    CONFIG_DIR : str
        Default directory where auto-detected column maps are cached (default 'configs').
    detector : ColumnDetector
        The keyword scoring engine used to match workbook headers.
    """

    CONFIG_DIR = "configs"

    def __init__(self, config_dir: str | None = None):
        """
        Initialize the POS parser with an optional custom configuration directory.

        Parameters
        ----------
        config_dir : str | None, optional
            Path to the directory storing JSON column maps. If None, uses `BasePOSParser.CONFIG_DIR`.
        """
        self.config_dir = config_dir or self.CONFIG_DIR
        self.detector = ColumnDetector()

    @abstractmethod
    def parse(self, file_path: str, force_detect: bool = False) -> dict[str, Any]:
        """
        Parse a POS Excel export and return the standardized intermediate dictionary.

        Subclasses must implement this method.

        Parameters
        ----------
        file_path : str
            Absolute or relative path to the `.xlsx` export file.
        force_detect : bool, optional
            If True, ignores any cached configuration and re-runs dynamic detection.

        Returns
        -------
        dict[str, Any]
            Intermediate dictionary matching the contract defined in `core/schema.py`:
            `{'system': str, 'categories': [...], 'modifier_groups': [...], 'items': [...]}`

        Raises
        ------
        ValueError
            If the Excel file is malformed, unreadable, or missing required sheets.
        FileNotFoundError
            If `file_path` does not exist on disk.
        """
        raise NotImplementedError

    # ------------------------------------------------------------------
    # Configuration Persistence Helpers
    # ------------------------------------------------------------------

    def get_config_path(self, system_name: str) -> str:
        """
        Determine the file path for a system's cached column map configuration.

        Parameters
        ----------
        system_name : str
            POS identifier (e.g., 'Clover', 'KwickPOS').

        Returns
        -------
        str
            Full path to the JSON configuration file (e.g., 'configs/clover_column_map.json').
        """
        local_path = os.path.join(self.config_dir, f"{system_name.lower()}_column_map.json")
        if os.path.exists(local_path):
            return local_path

        # When running in a frozen PyInstaller bundle, check bundled assets
        if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
            bundled_path = os.path.join(sys._MEIPASS, "configs", f"{system_name.lower()}_column_map.json")
            if os.path.exists(bundled_path):
                return bundled_path

        return local_path

    def load_config(self, system_name: str) -> dict[str, Any] | None:
        """
        Load previously saved column and sheet mapping configuration from disk.

        Parameters
        ----------
        system_name : str
            POS identifier (e.g., 'Clover', 'KwickPOS').

        Returns
        -------
        dict[str, Any] | None
            The parsed JSON dictionary if the config exists and is valid; otherwise None.
        """
        path = self.get_config_path(system_name)
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                return None
        return None

    def save_config(self, system_name: str, config_data: dict[str, Any]) -> str:
        """
        Persist auto-detected column and sheet mappings to disk.

        This file can be inspected by developers or adjusted manually if a POS vendor
        uses highly ambiguous column names. Subsequent runs will reload this mapping.

        Parameters
        ----------
        system_name : str
            POS identifier (e.g., 'Clover', 'KwickPOS').
        config_data : dict[str, Any]
            Mapping dictionary containing resolved sheets, columns, and unmatched extras.

        Returns
        -------
        str
            The file path where the configuration was saved.
        """
        save_dir = self.config_dir
        if getattr(sys, "frozen", False) and not os.path.isabs(save_dir):
            save_dir = os.path.join(os.path.dirname(sys.executable), save_dir)
        os.makedirs(save_dir, exist_ok=True)
        path = os.path.join(save_dir, f"{system_name.lower()}_column_map.json")
        config_data["system"] = system_name
        config_data["updated_at"] = datetime.now().isoformat()
        with open(path, "w", encoding="utf-8") as f:
            json.dump(config_data, f, indent=2, ensure_ascii=False)
        return path

    # ------------------------------------------------------------------
    # Dynamic Detection Helpers
    # ------------------------------------------------------------------

    def detect_sheets(
        self,
        available_sheets: list[str],
        sheet_specs: dict[str, dict],
    ) -> tuple[dict[str, str | None], list[str], list[str]]:
        """
        Resolve semantic sheet roles against the actual sheets in an Excel workbook.

        Parameters
        ----------
        available_sheets : list[str]
            List of sheet names read from `pd.ExcelFile(file_path).sheet_names`.
        sheet_specs : dict[str, dict]
            Target semantic roles and their keyword matching rules.

        Returns
        -------
        tuple[dict[str, str | None], list[str], list[str]]
            - resolved: `{semantic_role: matched_sheet_name}`
            - extras: list of unmapped sheet names
            - warnings: list of diagnostic messages
        """
        return self.detector.resolve(available_sheets, sheet_specs)

    def detect_columns(
        self,
        available_columns: list[str],
        column_specs: dict[str, dict],
    ) -> tuple[dict[str, str | None], list[str], list[str]]:
        """
        Resolve semantic field roles against actual column headers in a sheet.

        Parameters
        ----------
        available_columns : list[str]
            List of column names read from `df.columns.tolist()`.
        column_specs : dict[str, dict]
            Target semantic fields and their keyword matching rules.

        Returns
        -------
        tuple[dict[str, str | None], list[str], list[str]]
            - resolved: `{field_name: matched_column_name}`
            - extras: list of unmapped column names (preserved for `extra_fields`)
            - warnings: list of diagnostic messages
        """
        return self.detector.resolve(available_columns, column_specs)

    # ------------------------------------------------------------------
    # Sheet Reading
    # ------------------------------------------------------------------

    @staticmethod
    def read_sheet(file_path: str, sheet_name: str) -> pd.DataFrame:
        """
        Read one worksheet with every cell kept as Excel stored it.

        - Text stays text, so codes like '000123' keep their leading zeros
          (pandas would otherwise turn a text column of digits into floats).
        - Only truly empty cells become NaN. Words such as 'None', 'NA' or 'null'
          are real menu text (e.g. a modifier named 'None'), not missing values.
        """
        return pd.read_excel(
            file_path,
            sheet_name=sheet_name,
            dtype=object,
            keep_default_na=False,
            na_values=[""],
        )

    # ------------------------------------------------------------------
    # Safe Data Conversion Utilities
    # ------------------------------------------------------------------

    @staticmethod
    def safe_float(value: Any, default: float = 0.0) -> float:
        """
        Safely convert arbitrary values (strings, ints, floats, NaNs, None) to float.

        Parameters
        ----------
        value : Any
            Raw input value from spreadsheet cell.
        default : float, optional
            Fallback value if conversion fails or input is NaN/None (default 0.0).

        Returns
        -------
        float
            Cleaned numeric float.
        """
        try:
            if value is None:
                return default
            if isinstance(value, float) and math.isnan(value):
                return default
            return float(value)
        except (TypeError, ValueError):
            return default

    @staticmethod
    def safe_str(value: Any, default: str = "") -> str:
        """
        Safely convert arbitrary values to stripped strings.
        Treats NaN and None as the default empty string.

        Parameters
        ----------
        value : Any
            Raw input value.
        default : str, optional
            Fallback value for None or NaN (default "").

        Returns
        -------
        str
            Whitespace-trimmed string.
        """
        if value is None:
            return default
        if isinstance(value, float) and math.isnan(value):
            return default
        return str(value).strip()

    @staticmethod
    def safe_bool(value: Any, default: bool = False) -> bool:
        """
        Convert POS export flags ('Yes', 'No', 'True', 'False', 1, 0) to boolean.

        Parameters
        ----------
        value : Any
            Raw input value.
        default : bool, optional
            Fallback boolean if value is unparseable (default False).

        Returns
        -------
        bool
            Interpreted boolean value.
        """
        if isinstance(value, bool):
            return value
        if isinstance(value, (int, float)):
            if math.isnan(value):
                return default
            return bool(value)
        if isinstance(value, str):
            return value.strip().lower() in ("yes", "true", "1")
        return default
