"""
core/schema.py
==============
Single Source of Truth (SSoT) for the Unified JSON Tree Schema.

This module provides the central data definitions and factory functions that
all parsers, converters, audit engines, and user interfaces must adhere to.

ARCHITECTURAL PRINCIPLES:
-------------------------
1. Schema Decoupling:
   POS exports from Clover, KwickPOS, Toast, or future systems differ widely in
   column names, row structures, and format quirks. By having an authoritative
   unified schema, all POS systems map into this identical data structure.
   The visualization engine (Phase 3) only needs to understand this schema.

2. 4-Tier Hierarchy:
   The visual tree is structured as follows:
       Root (NodeType.ROOT)
         └── Category (NodeType.CATEGORY)
               └── Item (NodeType.ITEM)
                     └── Modifier Group (NodeType.MODIFIER_GROUP)
                           └── Modifier (NodeType.MODIFIER)

3. Zero Data Loss:
   Any vendor-specific columns that are not part of the standard core schema
   are preserved inside `details.extra_fields` so that specialized information
   (such as "Default tax rates?", "Unit", "Vendor Name", etc.) is never dropped.
"""

from __future__ import annotations

from enum import Enum
from typing import Any


# ---------------------------------------------------------------------------
# Node Types Enum
# ---------------------------------------------------------------------------

class NodeType(str, Enum):
    """
    Enumeration of all valid node types in the menu tree.

    Using `(str, Enum)` ensures that JSON serialization converts each enum
    value directly to a string (e.g., "item", "category") without requiring
    custom JSON encoders.

    Values:
    -------
    ROOT           : Top-level container representing the entire menu.
    CATEGORY       : Grouping of menu items (e.g. "Beverages", "김밥 Gimbap").
    ITEM           : Individual saleable menu item (e.g. "Americano", "5줄 세트").
    MODIFIER_GROUP : Container of choices belonging to an item (e.g. "Choose your size").
    MODIFIER       : Specific option or choice within a group (e.g. "Small", "Large").
    """
    ROOT = "root"
    CATEGORY = "category"
    ITEM = "item"
    MODIFIER_GROUP = "modifier_group"
    MODIFIER = "modifier"


# ---------------------------------------------------------------------------
# Node Factory Function
# ---------------------------------------------------------------------------

def build_node(
    node_id: str,
    name: str,
    node_type: NodeType | str,
    *,
    alt_name: str | None = None,
    details: dict[str, Any] | None = None,
    children: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """
    Construct a standardized dictionary representation of a menu tree node.

    Every node in the tree—regardless of whether it is a category, item,
    modifier group, or individual modifier—has this exact uniform structure.

    Parameters
    ----------
    node_id : str
        A unique string identifier for this node (e.g., 'cat_1', 'item_58P4G8HXNX4H2').
        Must be non-empty and safe for DOM IDs in the HTML viewer.
    name : str
        Primary display label. Supports multi-line wrapping and mixed Korean/English
        strings (e.g. '5줄 세트 (5 Rolls Set)').
    node_type : NodeType | str
        The hierarchical level of this node (root, category, item, modifier_group, modifier).
        If passed as a `NodeType` Enum, it is automatically converted to its string value.
    alt_name : str | None, optional
        Secondary language name (e.g. Korean-only portion '5줄 세트'). Default is None.
    details : dict[str, Any] | None, optional
        Dictionary containing entity-specific attributes (prices, printer labels,
        audit error flags, extra vendor fields). Defaults to empty dict `{}`.
    children : list[dict[str, Any]] | None, optional
        List of child node dictionaries. Leaf nodes (e.g., individual modifiers)
        have an empty list `[]`. Defaults to `[]`.

    Returns
    -------
    dict[str, Any]
        Standardized node dictionary matching the unified schema.
    """
    # Convert NodeType enum to pure string so json.dumps produces clean output
    type_str = node_type.value if isinstance(node_type, NodeType) else str(node_type)

    return {
        "id": str(node_id),
        "name": str(name),
        "type": type_str,
        "alt_name": alt_name,
        "details": details if details is not None else {},
        "children": children if children is not None else [],
    }


# ---------------------------------------------------------------------------
# Specialized Details Builders
# ---------------------------------------------------------------------------

def build_item_details(
    *,
    base_price: float = 0.0,
    cost: float = 0.0,
    sku: str = "",
    printers: list[str] | None = None,
    hidden: bool = False,
    taxable: bool = True,
    discountable: bool = True,
    errors: list[str] | None = None,
    extra: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """
    Construct the `details` dictionary for an Item node (`NodeType.ITEM`).

    Parameters
    ----------
    base_price : float, optional
        Standard retail price of the item before modifiers or taxes (default 0.0).
    cost : float, optional
        Ingredient/wholesale cost of the item (default 0.0).
    sku : str, optional
        Stock Keeping Unit or barcode / product code (default "").
    printers : list[str] | None, optional
        List of kitchen printers or prep station tags (e.g., ['KDS', 'BAR']).
        An empty list triggers the 'MISSING_PRINTER_ROUTING' audit warning.
    hidden : bool, optional
        Whether the item is hidden from the POS register / customer ordering (default False).
    taxable : bool, optional
        Whether sales tax applies to this item (default True).
    discountable : bool, optional
        Whether line-item discounts can be applied to this item (default True).
    errors : list[str] | None, optional
        List of audit warnings or rule violation flags detected by the audit engine.
    extra : dict[str, Any] | None, optional
        Unmapped vendor columns preserved to guarantee zero data loss.
        Stored under `details['extra_fields']`.

    Returns
    -------
    dict[str, Any]
        Item details payload.
    """
    details: dict[str, Any] = {
        "base_price": float(base_price),
        "cost": float(cost),
        "sku": str(sku),
        "printers": list(printers) if printers is not None else [],
        "hidden": bool(hidden),
        "taxable": bool(taxable),
        "discountable": bool(discountable),
        "errors": list(errors) if errors is not None else [],
    }
    # Preserve unknown/vendor-specific columns under 'extra_fields'
    if extra:
        details["extra_fields"] = extra
    return details


def build_modifier_details(
    *,
    price: float = 0.0,
    required_qty: int | None = None,
    max_qty: int | None = None,
    errors: list[str] | None = None,
) -> dict[str, Any]:
    """
    Construct the `details` dictionary for an individual Modifier node (`NodeType.MODIFIER`).

    Parameters
    ----------
    price : float, optional
        Additional charge for choosing this modifier (default 0.0).
        Note: in some systems like KwickPOS, this represents the full item price
        when chosen as an option in a combo set.
    required_qty : int | None, optional
        Minimum quantity required for this choice.
    max_qty : int | None, optional
        Maximum quantity allowed for this choice.
    errors : list[str] | None, optional
        Audit rule violation flags for this modifier.

    Returns
    -------
    dict[str, Any]
        Modifier details payload.
    """
    return {
        "price": float(price),
        "required_qty": required_qty,
        "max_qty": max_qty,
        "errors": list(errors) if errors is not None else [],
    }


def build_modifier_group_details(
    *,
    auto_popup: bool = False,
    min_select: int | None = None,
    max_select: int | None = None,
) -> dict[str, Any]:
    """
    Construct the `details` dictionary for a Modifier Group node (`NodeType.MODIFIER_GROUP`).

    Parameters
    ----------
    auto_popup : bool, optional
        Whether the POS register automatically pops up this group upon ringing up the item.
    min_select : int | None, optional
        Minimum number of selections the cashier/customer must choose.
    max_select : int | None, optional
        Maximum number of selections allowed.

    Returns
    -------
    dict[str, Any]
        Modifier group details payload.
    """
    return {
        "auto_popup": bool(auto_popup),
        "min_select": min_select,
        "max_select": max_select,
    }


# ---------------------------------------------------------------------------
# Intermediate Dictionary Contract
# ---------------------------------------------------------------------------
#
# Every parser's `.parse()` method MUST return a dictionary adhering to this
# exact structure before passing it to `core/tree_converter.py`:
#
# {
#   "system": "Clover" | "KwickPOS" | "Toast",
#   "categories": [
#       {
#           "id": str | int,
#           "name": str,
#           "alt_name": str | None
#       }
#   ],
#   "modifier_groups": [
#       {
#           "id": str | int | None,
#           "name": str,
#           "alt_name": str | None,
#           "auto_popup": bool,
#           "min_select": int | None,
#           "max_select": int | None,
#           "modifiers": [
#               {
#                   "name": str,
#                   "alt_name": str | None,
#                   "price": float,
#                   "required_qty": int | None,
#                   "max_qty": int | None
#               }
#           ]
#       }
#   ],
#   "items": [
#       {
#           "id": str | int,
#           "category": str,              # References a category name
#           "name": str,
#           "alt_name": str | None,
#           "base_price": float,
#           "cost": float,
#           "sku": str,
#           "printers": list[str],
#           "hidden": bool,
#           "taxable": bool,
#           "discountable": bool,
#           "modifier_groups": list[str], # References modifier group names
#           "extra_fields": dict[str, Any] # Preserves unmapped vendor columns
#       }
#   ]
# }
# ---------------------------------------------------------------------------
