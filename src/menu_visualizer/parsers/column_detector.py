"""
parsers/column_detector.py
===========================
Generic engine for mapping semantic field names to actual Excel column names
or sheet names using keyword scoring.

This module is completely independent of Excel/pandas — it operates only on
plain lists of strings, making it straightforward to test with mock data.

HOW SCORING WORKS
-----------------
For each semantic field (e.g. "item_name", "price"), every candidate string
(actual column or sheet name from the Excel file) is scored:

  +10  Exact match              : "Price" vs keyword "price"
  + 5  Whole-word match         : "Base Price" contains whole word "price"
  + 4  Prefix / suffix match    : "Printer Labels" starts with "print"
  + 2  Substring match          : "Default tax rates" contains "tax"
  - 4  Anti-keyword penalty     : "Category Name" penalised for anti-kw "categ"
                                   when looking for "modifier_groups"

The candidate with the highest score (>= MIN_SCORE) wins.  Once assigned,
that candidate is removed from the pool so it cannot be claimed by another
field (greedy allocation).  Ties are broken by the original column order.

USAGE EXAMPLE
-------------
    detector = ColumnDetector()

    field_spec = {
        "item_name": {
            "keywords":      ["name", "item name", "product name"],
            "anti_keywords": ["alt", "group", "modifier", "categ"],
            "required":      True,
        },
        "price": {
            "keywords":      ["price", "amount", "sale price"],
            "anti_keywords": ["cost", "tax", "type"],
            "required":      False,
        },
    }

    actual_cols = ["Name", "Price", "Category", "Alternate Name"]
    resolved, extras, warnings = detector.resolve(actual_cols, field_spec)
    # resolved  → {"item_name": "Name", "price": "Price"}
    # extras    → ["Category", "Alternate Name"]
    # warnings  → []
"""

from __future__ import annotations


class ColumnDetector:
    """
    Scores and maps semantic field names to actual Excel column/sheet names.

    Attributes
    ----------
    MIN_SCORE : int
        Minimum score a candidate must achieve to be considered a valid match.
        Candidates scoring below this threshold are treated as unmatched.
    """

    MIN_SCORE: int = 1

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def resolve(
        self,
        candidates: list[str],
        field_spec: dict[str, dict],
    ) -> tuple[dict[str, str | None], list[str], list[str]]:
        """
        Resolve semantic fields to actual column or sheet names.

        Parameters
        ----------
        candidates : list[str]
            Actual column names (or sheet names) read directly from the
            Excel workbook.
        field_spec : dict
            Mapping of semantic field name → spec dict.  Each spec dict
            supports the following keys:
                keywords      : list[str]  – scoring keywords (required)
                anti_keywords : list[str]  – penalty keywords (optional, default [])
                required      : bool       – emit a warning when unmatched
                                            (optional, default False)

        Returns
        -------
        resolved : dict[str, str | None]
            {field_name: matched_candidate} or {field_name: None} when no
            match was found above MIN_SCORE.
        extras : list[str]
            Candidates that were not matched to any semantic field.
            These represent new or unexpected columns in the export — they
            are NOT discarded; callers should pass them through as
            ``extra_fields`` to preserve the data.
        warnings : list[str]
            Human-readable diagnostic messages for required fields that
            could not be matched, and informational notes for optional
            fields that were skipped.
        """
        resolved:  dict[str, str | None] = {}
        warnings:  list[str]             = []
        used:      set[str]              = set()

        for field_name, spec in field_spec.items():
            keywords     = spec.get("keywords",      [])
            anti_kws     = spec.get("anti_keywords", [])
            required     = spec.get("required",      False)

            # Score every unused candidate against this field's keywords
            scores = {
                col: self._score_candidate(col, keywords, anti_kws)
                for col in candidates
                if col not in used
            }

            # Pick the highest-scoring candidate (ties → first in list order)
            best_col   = max(scores, key=lambda c: scores[c], default=None)
            best_score = scores[best_col] if best_col else 0

            if best_col is not None and best_score >= self.MIN_SCORE:
                resolved[field_name] = best_col
                used.add(best_col)
            else:
                resolved[field_name] = None
                level = "WARNING" if required else "INFO"
                warnings.append(
                    f"[{level}] Field '{field_name}' could not be matched "
                    f"(keywords={keywords}). "
                    f"Available candidates: {[c for c in candidates if c not in used]}"
                )

        extras = [col for col in candidates if col not in used]
        return resolved, extras, warnings

    def score_all(
        self,
        candidates: list[str],
        keywords: list[str],
        anti_keywords: list[str] | None = None,
    ) -> dict[str, int]:
        """
        Return the score of every candidate against a single keyword set.
        Useful for debugging and understanding why a column was or wasn't
        selected for a given field.

        Parameters
        ----------
        candidates    : column/sheet names to score
        keywords      : scoring keywords
        anti_keywords : penalty keywords (optional)

        Returns
        -------
        dict mapping each candidate to its integer score.
        """
        anti_keywords = anti_keywords or []
        return {
            col: self._score_candidate(col, keywords, anti_keywords)
            for col in candidates
        }

    # ------------------------------------------------------------------
    # Private scoring logic
    # ------------------------------------------------------------------

    @staticmethod
    def _score_candidate(
        candidate: str,
        keywords: list[str],
        anti_keywords: list[str],
    ) -> int:
        """
        Compute the match score for a single candidate string.

        Scoring tiers (applied per keyword, cumulative):
          +10  Exact match (full string equals keyword, case-insensitive)
          + 5  Whole-word match (keyword appears as a complete token)
          + 4  Prefix or suffix match
          + 2  Substring match (keyword anywhere inside candidate)
          - 4  Anti-keyword penalty (per anti-keyword found in candidate)

        The score can be negative when anti-keywords dominate.
        """
        c = candidate.lower().strip()
        score = 0

        for kw in keywords:
            k = kw.lower().strip()
            if k == c:
                score += 10                          # exact
            elif f" {k} " in f" {c} ":
                score += 5                           # whole-word (padded spaces trick)
            elif c.startswith(k + " ") or c.endswith(" " + k):
                score += 4                           # prefix / suffix word
            elif k in c:
                score += 2                           # substring

        for akw in anti_keywords:
            if akw.lower().strip() in c:
                score -= 4                           # penalty

        return score
