"""
parsers/vendor_detector.py
==========================
Automatic POS vendor format detection engine.

PURPOSE:
--------
Inspects arbitrary uploaded Excel workbooks (.xlsx) to automatically detect
whether the file originated from Clover POS, KwickPOS, or an unrecognized POS system.

KEY FEATURES:
-------------
1. High-Performance Introspection:
   Uses pandas.ExcelFile and sheet inspection to read sheet names and header
   rows in milliseconds without loading full table data into memory.
2. Two-Tier Signature Scoring:
   - Sheet Names (e.g., 'Tax Rates' & 'Modifier Groups' for Clover vs.
     'Global Modifiers' & 'Special Requests' for KwickPOS).
   - Unique Header Columns (e.g., 'Clover ID', 'Pop up Automatically?' vs.
     'KwickPOS-ID', 'Item Alt Name').
3. Resilient Fallbacks:
   Handles diverse sheet names, case variations, whitespace, and Unicode text safely.
4. Rich Diagnostic Payload:
   Returns vendor ID, user-friendly display name, confidence score (0.0 to 1.0),
   matched signature tokens, and clear explanations for technicians.
"""

from __future__ import annotations

import os
import warnings
from typing import Any
import pandas as pd

# Suppress benign openpyxl stylesheet warnings when inspecting workbooks
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


# ---------------------------------------------------------------------------
# Signature Scoring Rules
# ---------------------------------------------------------------------------

# Signatures for Clover POS exports
CLOVER_SHEET_WEIGHTS = {
    "tax rates": 10,
    "instructions & glossary": 6,
    "modifier groups": 8,
    "categories": 4,
    "items": 3,
}

CLOVER_COLUMN_WEIGHTS = {
    "clover id": 20,
    "modifier group id": 12,
    "pop up automatically?": 10,
    "popup automatically?": 10,
    "printer labels": 8,
    "price type": 6,
    "price unit": 4,
    "variant attribute": 6,
    "variant option": 6,
    "default tax rates?": 8,
    "non-revenue item?": 8,
}

# Signatures for KwickPOS exports
KWICKPOS_SHEET_WEIGHTS = {
    "global modifiers": 12,
    "special requests": 8,
    "vendors": 6,
    "category": 6,  # KwickPOS uses singular 'Category', Clover uses plural 'Categories'
    "items": 3,
    "instructions": 3,
}

KWICKPOS_COLUMN_WEIGHTS = {
    "kwickpos-id": 20,
    "kwickpos id": 20,
    "item alt name": 10,
    "category alt name": 10,
    "short name": 6,
    "menu alt name": 6,
    "vendor name": 6,
    "category name": 4,
    "item name": 4,
    "group alt name": 6,
}

# Minimum score threshold to declare a confident vendor match
MIN_DETECTION_SCORE = 10


def _normalize_name(name: str | None) -> str:
    """Normalize a sheet or column name for case-insensitive, whitespace-trimmed comparison."""
    if not name:
        return ""
    return str(name).strip().lower()


def _read_workbook_structure(file_path: str) -> tuple[list[str], dict[str, list[str]]]:
    """
    Extract sheet names and first-row headers across all sheets using pandas.ExcelFile.
    """
    headers_by_sheet: dict[str, list[str]] = {}

    with pd.ExcelFile(file_path) as xl:
        sheet_names = list(xl.sheet_names)
        for sheet_name in sheet_names:
            try:
                # Read first row only
                df = pd.read_excel(xl, sheet_name=sheet_name, nrows=1)
                headers_by_sheet[sheet_name] = [
                    str(col).strip() for col in df.columns
                    if not str(col).startswith("Unnamed:")
                ]
            except Exception:
                headers_by_sheet[sheet_name] = []

    return sheet_names, headers_by_sheet


def detect_vendor(file_path: str) -> dict[str, Any]:
    """
    Inspect an Excel workbook file and determine its originating POS vendor.

    Parameters
    ----------
    file_path : str
        Path to the target Excel (.xlsx / .xls) file.

    Returns
    -------
    dict[str, Any]
        Dictionary containing:
        - 'vendor': 'clover' | 'kwickpos' | 'unknown'
        - 'display_name': Human-readable vendor name
        - 'confidence': Float score between 0.0 and 1.0
        - 'clover_score': Internal Clover match score
        - 'kwick_score': Internal KwickPOS match score
        - 'matched_signatures': List of key matching tokens found
        - 'sheet_names': All sheet names in the workbook
        - 'message': Descriptive diagnostic explanation
    """
    if not os.path.exists(file_path):
        return {
            "vendor": "unknown",
            "display_name": "File Not Found",
            "confidence": 0.0,
            "clover_score": 0,
            "kwick_score": 0,
            "matched_signatures": [],
            "sheet_names": [],
            "message": f"File does not exist: {file_path}",
        }

    try:
        sheet_names, headers_by_sheet = _read_workbook_structure(file_path)
    except Exception as exc:
        return {
            "vendor": "unknown",
            "display_name": "Corrupt or Unreadable Excel",
            "confidence": 0.0,
            "clover_score": 0,
            "kwick_score": 0,
            "matched_signatures": [],
            "sheet_names": [],
            "message": f"Failed to parse Excel workbook: {exc}",
        }

    normalized_sheets = [_normalize_name(s) for s in sheet_names]

    # Collect all column names across all sheets for column-level signature checking
    all_headers: list[str] = []
    for sheet_headers in headers_by_sheet.values():
        all_headers.extend([_normalize_name(h) for h in sheet_headers])

    # ------------------------------------------------------------------
    # Score Clover Signatures
    # ------------------------------------------------------------------
    clover_score = 0
    clover_matches: list[str] = []

    for sheet, weight in CLOVER_SHEET_WEIGHTS.items():
        if sheet in normalized_sheets:
            clover_score += weight
            clover_matches.append(f"sheet '{sheet}' (+{weight})")

    for col, weight in CLOVER_COLUMN_WEIGHTS.items():
        if any(col == h or col in h for h in all_headers):
            clover_score += weight
            clover_matches.append(f"column '{col}' (+{weight})")

    # ------------------------------------------------------------------
    # Score KwickPOS Signatures
    # ------------------------------------------------------------------
    kwick_score = 0
    kwick_matches: list[str] = []

    for sheet, weight in KWICKPOS_SHEET_WEIGHTS.items():
        if sheet in normalized_sheets:
            kwick_score += weight
            kwick_matches.append(f"sheet '{sheet}' (+{weight})")

    for col, weight in KWICKPOS_COLUMN_WEIGHTS.items():
        if any(col == h or col in h for h in all_headers):
            kwick_score += weight
            kwick_matches.append(f"column '{col}' (+{weight})")

    # ------------------------------------------------------------------
    # Decision Logic
    # ------------------------------------------------------------------
    if clover_score > kwick_score and clover_score >= MIN_DETECTION_SCORE:
        margin = clover_score - kwick_score
        confidence = min(round(0.75 + (margin / 60.0) * 0.25, 2), 1.0)
        return {
            "vendor": "clover",
            "display_name": "Clover POS",
            "confidence": confidence,
            "clover_score": clover_score,
            "kwick_score": kwick_score,
            "matched_signatures": clover_matches,
            "sheet_names": sheet_names,
            "message": (
                f"Identified as Clover POS (Confidence {int(confidence * 100)}%) "
                f"based on {len(clover_matches)} matching signatures."
            ),
        }

    elif kwick_score > clover_score and kwick_score >= MIN_DETECTION_SCORE:
        margin = kwick_score - clover_score
        confidence = min(round(0.75 + (margin / 60.0) * 0.25, 2), 1.0)
        return {
            "vendor": "kwickpos",
            "display_name": "KwickPOS",
            "confidence": confidence,
            "clover_score": clover_score,
            "kwick_score": kwick_score,
            "matched_signatures": kwick_matches,
            "sheet_names": sheet_names,
            "message": (
                f"Identified as KwickPOS (Confidence {int(confidence * 100)}%) "
                f"based on {len(kwick_matches)} matching signatures."
            ),
        }

    else:
        return {
            "vendor": "unknown",
            "display_name": "Unknown POS Format",
            "confidence": 0.0,
            "clover_score": clover_score,
            "kwick_score": kwick_score,
            "matched_signatures": clover_matches + kwick_matches,
            "sheet_names": sheet_names,
            "message": (
                f"Could not identify POS format (Clover score: {clover_score}, "
                f"KwickPOS score: {kwick_score}, required >= {MIN_DETECTION_SCORE}). "
                f"Sheets found: {sheet_names}"
            ),
        }
