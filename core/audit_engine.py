"""
core/audit_engine.py
====================
Audit Engine for the POS Menu Audit Tool (Phase 4).

PURPOSE:
--------
The Audit Engine traverses the unified 4-tier menu tree after construction
and automatically inspects every node for business logic anomalies, human data-entry
errors, hardware routing gaps, and multi-channel pricing projections.

ARCHITECTURAL PRINCIPLES:
-------------------------
1. Decoupled from Ingestion:
   Parsers (Stage 1) only extract raw vendor data. The audit engine runs exclusively
   on the completed Unified JSON Tree. Rules are 100% agnostic to whether the source
   spreadsheet was Clover, KwickPOS, Toast, or another vendor.

2. Non-Destructive Flagging:
   The audit engine never deletes or mutates core menu data (names, prices, or structures).
   It appends error codes to `details['errors']`, detailed messages to
   `details['audit_warnings']`, language flags to `details['has_korean']`, and
   multi-channel pricing models to `details['pricing_vectors']`.

3. Multi-Channel Revenue Vectors:
   Calculates cash discount dual-pricing (-4%), direct online ordering (+10%),
   and third-party delivery marketplace markup (+25%) for every priced item.

4. Audit Summary Rollup:
   Aggregates total audit findings at the root node level (`details['audit_summary']`)
   for high-level dashboard metrics and technician sign-off.
"""

from __future__ import annotations

import re
from typing import Any

from core.schema import NodeType

# ---------------------------------------------------------------------------
# Constants & Regular Expressions
# ---------------------------------------------------------------------------

# Regular expression matching any Korean Hangul syllables, Jamo, and compatibility characters
RE_KOREAN = re.compile(
    r"[\uac00-\ud7af\u1100-\u11ff\u3130-\u318f\ua960-\ua97f\ud7b0-\ud7ff]"
)

# Regular expression matching combo, set, choice, and customization keywords
RE_COMBO_KEYWORDS = re.compile(
    r"(?i)\b(combo|set|choice|selection|custom|platter|bundle|option)\b|세트|콤보"
)

# Outlier multiplier threshold relative to category average price
PRICE_OUTLIER_MULTIPLIER = 2.5

# Multi-channel pricing projection multipliers
CASH_DISCOUNT_FACTOR = 0.96   # -4% Cash Dual Pricing
ONLINE_MARKUP_FACTOR = 1.10   # +10% Direct Online Ordering Buffer
DELIVERY_MARKUP_FACTOR = 1.25 # +25% DoorDash / UberEats Commission Offset


# ---------------------------------------------------------------------------
# Helper Inspection Functions
# ---------------------------------------------------------------------------

def is_korean_text(text: str | None) -> bool:
    """
    Check if a string contains any Korean Hangul characters.

    Parameters
    ----------
    text : str | None
        String to inspect.

    Returns
    -------
    bool
        True if Hangul syllables or Jamo are present, False otherwise.
    """
    if not text:
        return False
    return bool(RE_KOREAN.search(str(text)))


def calculate_pricing_vectors(base_price: float) -> dict[str, float]:
    """
    Calculate projected retail prices across multiple ordering channels.

    Parameters
    ----------
    base_price : float
        Standard menu retail price.

    Returns
    -------
    dict[str, float]
        Projected pricing dictionary with keys 'cash', 'online', 'delivery'.
    """
    if base_price <= 0:
        return {"cash": 0.0, "online": 0.0, "delivery": 0.0}

    return {
        "cash": round(base_price * CASH_DISCOUNT_FACTOR, 2),
        "online": round(base_price * ONLINE_MARKUP_FACTOR, 2),
        "delivery": round(base_price * DELIVERY_MARKUP_FACTOR, 2),
    }


def add_audit_issue(
    node: dict[str, Any],
    code: str,
    message: str,
    severity: str = "warning",
) -> None:
    """
    Safely append an audit issue to a node's details.

    Parameters
    ----------
    node : dict[str, Any]
        Target node dictionary.
    code : str
        Machine-readable error code (e.g. 'MISSING_PRINTER_ROUTING').
    message : str
        Human-readable explanation for POS technician review.
    severity : str
        'error', 'warning', or 'info'.
    """
    details = node.setdefault("details", {})
    errors = details.setdefault("errors", [])
    if code not in errors:
        errors.append(code)

    warnings = details.setdefault("audit_warnings", [])
    # Avoid duplicate warning records for the same error code
    if not any(w.get("code") == code for w in warnings):
        warnings.append({
            "code": code,
            "message": message,
            "severity": severity,
        })


# ---------------------------------------------------------------------------
# Dedicated Rule Auditing Functions
# ---------------------------------------------------------------------------

def audit_node_language(node: dict[str, Any]) -> None:
    """
    Rule 1: Language Safety Check.
    Inspects node name and alt_name for Korean Unicode characters. Sets
    `details['has_korean'] = True` to guide the UI and font fallback.
    """
    name = node.get("name", "")
    alt = node.get("alt_name", "")
    has_kr = is_korean_text(name) or is_korean_text(alt)

    details = node.setdefault("details", {})
    details["has_korean"] = has_kr


def audit_category_price_outliers(category_node: dict[str, Any]) -> None:
    """
    Rule 2: Price Outlier Detection.
    Computes the average price of all priced items in a category.
    Flags any item whose price exceeds 2.5x the category average.
    """
    item_nodes = [
        c for c in category_node.get("children", [])
        if c.get("type") in (NodeType.ITEM.value, "item")
    ]

    # Collect valid base prices > 0
    priced_items: list[tuple[dict[str, Any], float]] = []
    for item in item_nodes:
        price = float(item.get("details", {}).get("base_price", 0.0))
        if price > 0:
            priced_items.append((item, price))

    # We need at least 2 items to establish a statistically meaningful category baseline
    if len(priced_items) >= 2:
        for item, price in priced_items:
            peer_prices = [p for i, p in priced_items if i is not item]
            if peer_prices:
                peer_avg = sum(peer_prices) / len(peer_prices)
                threshold = peer_avg * PRICE_OUTLIER_MULTIPLIER

                if price > threshold:
                    item_name = item.get("name", "Item")
                    add_audit_issue(
                        node=item,
                        code="POTENTIAL_PRICE_ANOMALY",
                        message=(
                            f"Price ${price:.2f} is significantly higher than category "
                            f"'{category_node.get('name', 'Category')}' peer average (${peer_avg:.2f}). "
                            f"Threshold is ${threshold:.2f} (2.5x peer average)."
                        ),
                        severity="warning",
                    )


def audit_item_node(item_node: dict[str, Any], check_printers: bool = True) -> None:
    """
    Audit an individual Item node across multiple rules:
    - Rule 3: Kitchen & KDS Printer Routing Check (skipped if check_printers is False)
    - Rule 4: Combo / Modifier Integrity Check
    - Multi-Channel Pricing Vectors computation
    - Rule 5: Modifier Surcharge Threshold Check (on children)
    """
    details = item_node.setdefault("details", {})
    item_name = item_node.get("name", "")
    alt_name = item_node.get("alt_name", "")
    base_price = float(details.get("base_price", 0.0))

    # 1. Multi-channel pricing vectors
    if base_price > 0:
        details["pricing_vectors"] = calculate_pricing_vectors(base_price)

    # 2. Rule 3: Kitchen & KDS Printer Routing Check
    # Items with no printers assigned cannot route tickets to order preparation.
    # Note: Suppressed for POS vendors like KwickPOS where the export format does not support printer routing.
    if check_printers:
        printers = details.get("printers", [])
        if not printers or len(printers) == 0:
            add_audit_issue(
                node=item_node,
                code="MISSING_PRINTER_ROUTING",
                message=(
                    f"No kitchen printers or KDS routing stations configured for '{item_name}'. "
                    "Orders placed on POS will not print or display in the kitchen."
                ),
                severity="error",
            )

    # 3. Rule 4: Combo / Modifier Integrity Check
    # Items whose name contains combo/set/choice/option keywords should have modifiers
    combined_name = f"{item_name} {alt_name or ''}"
    has_combo_keyword = bool(RE_COMBO_KEYWORDS.search(combined_name))
    children = item_node.get("children", [])
    has_mod_groups = any(
        c.get("type") in (NodeType.MODIFIER_GROUP.value, "modifier_group")
        for c in children
    )

    if has_combo_keyword and not has_mod_groups:
        add_audit_issue(
            node=item_node,
            code="POSSIBLE_MISSING_MODIFIERS",
            message=(
                f"Item name '{item_name}' indicates a combo, set, or choice, but zero "
                "modifier groups are linked. Cashiers may be unable to capture choices."
            ),
            severity="warning",
        )

    # 4. Rule 5: Modifier Surcharge Threshold Check
    # Check each modifier child under attached modifier groups
    if base_price > 0:
        for mg in children:
            if mg.get("type") in (NodeType.MODIFIER_GROUP.value, "modifier_group"):
                for mod in mg.get("children", []):
                    mod_price = float(mod.get("details", {}).get("price", 0.0))
                    if mod_price > base_price:
                        add_audit_issue(
                            node=mod,
                            code="MODIFIER_EXCEEDS_BASE_PRICE",
                            message=(
                                f"Modifier '{mod.get('name')}' price (${mod_price:.2f}) "
                                f"exceeds parent item base price (${base_price:.2f})."
                            ),
                            severity="warning",
                        )


# ---------------------------------------------------------------------------
# Main Audit Orchestrator
# ---------------------------------------------------------------------------

def run_audit(tree_root: dict[str, Any]) -> dict[str, Any]:
    """
    Execute all audit verification rules across the complete menu tree.

    Traverses the hierarchy:
      tree_root -> category -> item -> modifier_group -> modifier

    Applies language checks, price anomaly detection, hardware routing checks,
    modifier integrity checks, pricing projection vectors, and compiles a comprehensive
    root-level summary.

    Parameters
    ----------
    tree_root : dict[str, Any]
        The root node dictionary of the constructed menu tree.

    Returns
    -------
    dict[str, Any]
        The audited tree root dictionary, enriched with audit warnings, language tags,
        pricing vectors, and an audit summary.
    """
    if not isinstance(tree_root, dict):
        return tree_root

    # Language check on Root
    audit_node_language(tree_root)

    issue_counts: dict[str, int] = {}
    total_items = 0
    items_with_issues = 0
    korean_nodes_count = 1 if tree_root.get("details", {}).get("has_korean") else 0

    system_name = str(tree_root.get("details", {}).get("system", "")).strip().lower()
    # KwickPOS export templates do not include hardware/printer routing columns
    check_printers = "kwick" not in system_name

    categories = tree_root.get("children", [])

    for cat in categories:
        # Language check on Category
        audit_node_language(cat)
        if cat.get("details", {}).get("has_korean"):
            korean_nodes_count += 1

        # Rule 2: Category Price Outlier Detection
        audit_category_price_outliers(cat)

        items = cat.get("children", [])
        for item in items:
            total_items += 1

            # Language check on Item
            audit_node_language(item)
            if item.get("details", {}).get("has_korean"):
                korean_nodes_count += 1

            # Audit Item (Rules 3, 4, 5, Pricing Vectors)
            audit_item_node(item, check_printers=check_printers)

            item_errors = item.get("details", {}).get("errors", [])
            if item_errors:
                items_with_issues += 1
                for err in item_errors:
                    issue_counts[err] = issue_counts.get(err, 0) + 1

            # Check modifier groups & individual modifiers
            for mg in item.get("children", []):
                audit_node_language(mg)
                if mg.get("details", {}).get("has_korean"):
                    korean_nodes_count += 1

                for mod in mg.get("children", []):
                    audit_node_language(mod)
                    if mod.get("details", {}).get("has_korean"):
                        korean_nodes_count += 1

                    mod_errors = mod.get("details", {}).get("errors", [])
                    for err in mod_errors:
                        issue_counts[err] = issue_counts.get(err, 0) + 1

    total_issues = sum(issue_counts.values())

    # Attach Root-Level Audit Summary
    root_details = tree_root.setdefault("details", {})
    root_details["audit_summary"] = {
        "total_issues": total_issues,
        "items_audited": total_items,
        "items_with_issues": items_with_issues,
        "korean_nodes_count": korean_nodes_count,
        "issue_counts": issue_counts,
    }

    return tree_root
