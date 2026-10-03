"""
parsers/base_parser.py
======================
Abstract base class that establishes the contract all POS parsers must follow.

Every parser (CloverParser, KwickPOSParser, ToastParser, …) must:
  1. Extend BasePOSParser.
  2. Implement the `parse(file_path)` method.
  3. Return a dict that matches the intermediate dictionary contract
     documented in core/schema.py.

Parsers MUST NOT apply audit rules — that is the responsibility of
core/audit_engine.py which runs after the tree is built.
"""

from abc import ABC, abstractmethod


class BasePOSParser(ABC):
    """
    Contract for all POS-specific Excel parsers.

    Usage
    -----
    parser = CloverParser()
    pos_dict = parser.parse("imports/Clover_POS_Export.xlsx")
    # pos_dict is the intermediate dictionary ready for core/tree_converter.py
    """

    @abstractmethod
    def parse(self, file_path: str) -> dict:
        """
        Parse a POS Excel export and return the intermediate dictionary.

        Parameters
        ----------
        file_path : Absolute or relative path to the .xlsx export file.

        Returns
        -------
        dict matching the intermediate dictionary contract in core/schema.py.

        Raises
        ------
        ValueError  : If the file cannot be parsed or required sheets/columns are missing.
        FileNotFoundError : If the file does not exist.
        """
        raise NotImplementedError

    # ------------------------------------------------------------------
    # Shared utilities available to all subclasses
    # ------------------------------------------------------------------

    @staticmethod
    def safe_float(value, default: float = 0.0) -> float:
        """Convert a value to float, returning `default` on failure."""
        try:
            return float(value)
        except (TypeError, ValueError):
            return default

    @staticmethod
    def safe_str(value, default: str = "") -> str:
        """Convert a value to stripped string, returning `default` for NaN/None."""
        import math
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
            return bool(value)
        if isinstance(value, str):
            return value.strip().lower() in ("yes", "true", "1")
        return default
