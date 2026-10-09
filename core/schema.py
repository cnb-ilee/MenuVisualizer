"""
core/schema.py
==============
Single source of truth for the unified JSON tree schema.

All parsers and converters must use `build_node()` to construct tree nodes
and must output an intermediate dictionary that matches the contract defined
in `INTERMEDIATE_DICT_CONTRACT` below.
"""

from enum import Enum
from typing import Any


# ---------------------------------------------------------------------------
# Node Types
# ---------------------------------------------------------------------------

class NodeType(str, Enum):
    """All valid tree node type identifiers."""
    ROOT = "root"
    CATEGORY = "category"
    ITEM = "item"
    MODIFIER_GROUP = "modifier_group"
    MODIFIER = "modifier"


# ---------------------------------------------------------------------------
# Node Factory
# ---------------------------------------------------------------------------

def build_node(
    node_id: str,
    name: str,
    node_type: NodeType,
    *,
    alt_name: str | None = None,
    details: dict[str, Any] | None = None,
    children: list[dict] | None = None,
) -> dict:
    """
    Construct a standard unified tree node dict.

    Parameters
    ----------
    node_id   : Unique identifier string for this node.
    name      : Primary display label (supports Korean/English mixed text).
    node_type : One of NodeType enum values.
    alt_name  : Optional alternate-language name (e.g. Korean-only portion).
    details   : Optional dict of node-specific metadata (price, printers, errors, …).
    children  : Optional list of child node dicts.

    Returns
    -------
    dict matching the unified schema.
    """
    node: dict[str, Any] = {
        "id": node_id,
        "name": name,
        "type": node_type.value if isinstance(node_type, NodeType) else node_type,
        "alt_name": alt_name,
        "details": details or {},
        "children": children or [],
    }
    return node


# ---------------------------------------------------------------------------
# Default details builders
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
) -> dict:
    """
    Build the `details` dict for an item node.
    Audit rules will append to `errors` after tree construction.
    """
    details: dict[str, Any] = {
        "base_price": base_price,
        "cost": cost,
        "sku": sku,
        "printers": printers if printers is not None else [],
        "hidden": hidden,
        "taxable": taxable,
        "discountable": discountable,
        "errors": errors if errors is not None else [],
    }
    if extra:
        details["extra_fields"] = extra
    return details


def build_modifier_details(
    *,
    price: float = 0.0,
    required_qty: int | None = None,
    max_qty: int | None = None,
    errors: list[str] | None = None,
) -> dict:
    """Build the `details` dict for a modifier node."""
    return {
        "price": price,
        "required_qty": required_qty,
        "max_qty": max_qty,
        "errors": errors if errors is not None else [],
    }


def build_modifier_group_details(
    *,
    auto_popup: bool = False,
    min_select: int | None = None,
    max_select: int | None = None,
) -> dict:
    """Build the `details` dict for a modifier_group node."""
    return {
        "auto_popup": auto_popup,
        "min_select": min_select,
        "max_select": max_select,
    }


# ---------------------------------------------------------------------------
# Intermediate Dictionary Contract (documentation only — not enforced at runtime)
# ---------------------------------------------------------------------------
#
# Every parser's .parse() method MUST return a dict matching this shape:
#
# {
#   "system": str,            # e.g. "Clover" | "KwickPOS"
#   "categories": [
#       { "id": str|int, "name": str, "alt_name": str|None }
#   ],
#   "modifier_groups": [
#       {
#           "id": str|int|None,
#           "name": str,
#           "alt_name": str|None,
#           "auto_popup": bool,
#           "min_select": int|None,
#           "max_select": int|None,
#           "modifiers": [
#               {
#                   "name": str,
#                   "alt_name": str|None,
#                   "price": float,
#                   "required_qty": int|None,
#                   "max_qty": int|None,
#               }
#           ]
#       }
#   ],
#   "items": [
#       {
#           "id": str|int,
#           "category": str,          # Must match a category "name"
#           "name": str,
#           "alt_name": str|None,
#           "base_price": float,
#           "cost": float,
#           "sku": str,
#           "printers": [str],
#           "hidden": bool,
#           "taxable": bool,
#           "discountable": bool,
#           "modifier_groups": [str], # List of modifier group "name" values
#       }
#   ]
# }
#
# ---------------------------------------------------------------------------
