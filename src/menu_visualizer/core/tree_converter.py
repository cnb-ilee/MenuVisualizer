"""
core/tree_converter.py
======================
Universal Tree Converter for the POS Menu Audit Tool.

This module is responsible for Phase 2 of the pipeline: transforming the flat
relational Intermediate Dictionary produced by Stage 1 parsers into the unified
4-tier hierarchical menu tree ready for visualization in the Phase 3 web dashboard.

HIERARCHY STRUCTURE:
--------------------
  Level 0: Root (NodeType.ROOT)
    └── Level 1: Category (NodeType.CATEGORY)
          └── Level 2: Item (NodeType.ITEM)
                └── Level 3: Modifier Group (NodeType.MODIFIER_GROUP)
                      └── Level 4: Modifier (NodeType.MODIFIER)

KEY CAPABILITIES:
-----------------
1. Relational Linking:
   Matches items to categories, and resolves item modifier group references
   using fast indexed lookup tables (by both name and ID).
2. Robust Fallbacks:
   Items that have an empty, missing, or unknown category are never dropped.
   Instead, they are safely grouped under an auto-generated 'Uncategorized' node.
3. Schema Uniformity:
   Every single node is built using `build_node()` from `core/schema.py`,
   ensuring that front-end renderers receive a predictable contract.
4. Zero Data Loss:
   All vendor-specific columns from the source spreadsheets are carried through
   in `details.extra_fields`.
5. Automated Disk Export:
   On conversion, the tree is automatically serialized and written to
   `exports/<system>_tree.json` so the Flask web app can read it instantly.
"""

from __future__ import annotations

import json
import os
import re
from typing import Any

from menu_visualizer.core.schema import (
    NodeType,
    build_node,
    build_item_details,
    build_modifier_details,
    build_modifier_group_details,
)
from menu_visualizer.core.audit_engine import run_audit


def _source_id(value: Any) -> str:
    """
    The ID exactly as the POS file gave it ('' when the row had none).

    Stored as details['source_id'] so exporters can tell a real POS ID from the
    internal node ID built here (e.g. 'item_blank_id_gizmo_16') and leave the ID
    cell blank for new entries, as Clover's import template requires.
    """
    if value is None:
        return ""
    if isinstance(value, float) and value != value:  # NaN
        return ""
    return str(value).strip()


def _slugify(text: str) -> str:
    """
    Generate a clean, URL-safe, DOM-safe string identifier from arbitrary text.

    Replaces non-alphanumeric characters with underscores, converts to lowercase,
    and strips leading/trailing dashes.

    Examples:
    ---------
    >>> _slugify("Basic Coffee")
    'basic_coffee'
    >>> _slugify("5줄 세트 (5 Rolls Set)")
    '5_5_rolls_set'
    >>> _slugify("")
    'id'

    Parameters
    ----------
    text : str
        Input string to slugify.

    Returns
    -------
    str
        Sanitized slug identifier.
    """
    clean = re.sub(r"[^\w\s-]", "", str(text)).strip().lower()
    return re.sub(r"[-\s]+", "_", clean) or "id"


def convert_to_tree(
    pos_dict: dict[str, Any],
    export_path: str | None = None,
    run_audits: bool = True,
    auto_export: bool = True,
) -> dict[str, Any]:
    """
    Convert a standardized POS intermediate dictionary into the unified tree structure.

    Algorithm Workflow:
    -------------------
    Step 1: Index Modifier Groups
      Build in-memory hash maps of all modifier groups keyed by both `name` and `id`.
      This provides O(1) lookup when attaching modifier options to items.

    Step 2: Initialize Category Nodes
      Create category nodes in the exact order declared in `pos_dict['categories']`.
      Maintain a lookup dictionary to place items into their respective parent categories.

    Step 3: Build Items & Relational Nesting
      For each item:
        a. Build the item node using `build_item_details()`.
        b. Look up all referenced modifier groups from the index built in Step 1.
        c. Clone and nest each modifier group (and its child modifiers) under the item.
        d. Place the item node inside its parent category (or into 'Uncategorized' fallback).

    Step 4: Construct the Root Node
      Assemble all populated category nodes under a single top-level Root node.

    Step 5: Execute Audit Engine (Placeholder)
      Pass the completed tree to `core/audit_engine.py` to evaluate business rules.

    Step 6: Export to Disk
      Save the complete tree JSON into `exports/<system>_tree.json` for the web UI.

    Parameters
    ----------
    pos_dict : dict[str, Any]
        Standardized intermediate dictionary containing 'system', 'categories',
        'modifier_groups', and 'items'.
    export_path : str | None, optional
        Custom file path to write the JSON tree. If None, defaults to
        'exports/<system>_tree.json'.
    run_audits : bool, optional
        Whether to invoke the audit engine over the completed tree (default True).
    auto_export : bool, optional
        Whether to write the resulting JSON to disk (default True).

    Returns
    -------
    dict[str, Any]
        The root node dictionary of the unified menu tree.
    """
    system_name = pos_dict.get("system", "POS")

    # ------------------------------------------------------------------
    # Step 1: Index modifier groups for O(1) relational lookups
    # ------------------------------------------------------------------
    raw_mod_groups = pos_dict.get("modifier_groups", [])
    mg_by_name: dict[str, dict] = {}
    mg_by_id: dict[str, dict] = {}
    mg_by_alias: dict[str, dict] = {}

    for g in raw_mod_groups:
        g_name = str(g.get("name", "")).strip()
        if g_name:
            mg_by_name[g_name] = g
        gid = g.get("id")
        if gid is not None and str(gid).strip():
            gid_str = str(gid).strip()
            mg_by_id[gid_str] = g
            mg_by_alias[f"group {gid_str}".lower()] = g
            mg_by_alias[f"group id {gid_str}".lower()] = g
            mg_by_alias[f"group id: {gid_str}".lower()] = g
            mg_by_alias[f"group#{gid_str}".lower()] = g
            mg_by_alias[f"group #{gid_str}".lower()] = g
            try:
                gid_num = str(int(float(gid_str)))
                mg_by_id[gid_num] = g
                mg_by_alias[gid_num] = g
                mg_by_alias[f"group {gid_num}".lower()] = g
                mg_by_alias[f"group id {gid_num}".lower()] = g
                mg_by_alias[f"group id: {gid_num}".lower()] = g
                mg_by_alias[f"group#{gid_num}".lower()] = g
                mg_by_alias[f"group #{gid_num}".lower()] = g
            except (ValueError, TypeError):
                pass

    mg_by_name_lower: dict[str, dict] = {k.lower(): v for k, v in mg_by_name.items()}

    def build_mod_group_subtree(group_data: dict) -> dict:
        """
        Construct a modifier_group node containing all its child modifier choices.

        Every item that uses this modifier group gets its own subtree copy,
        ensuring node instances are completely independent and self-contained.
        """
        g_name = group_data.get("name", "Unnamed Option")
        g_id = group_data.get("id") or _slugify(g_name)

        # Build Level 3: Modifier Group Node
        mg_node = build_node(
            node_id=f"modgrp_{g_id}",
            name=g_name,
            node_type=NodeType.MODIFIER_GROUP,
            alt_name=group_data.get("alt_name"),
            details=build_modifier_group_details(
                auto_popup=bool(group_data.get("auto_popup", False)),
                min_select=group_data.get("min_select"),
                max_select=group_data.get("max_select"),
            ),
            children=[],
        )
        mg_node["details"]["source_id"] = _source_id(group_data.get("id"))

        # Build Level 4: Modifier Nodes (leaf choices)
        for idx, mod in enumerate(group_data.get("modifiers", [])):
            m_name = mod.get("name", "Option")
            raw_mod_id = mod.get("id")
            if raw_mod_id is not None and str(raw_mod_id).strip():
                m_id = f"mod_{raw_mod_id}"
            else:
                m_id = f"mod_{_slugify(m_name)}_{idx}"
            m_node = build_node(
                node_id=m_id,
                name=m_name,
                node_type=NodeType.MODIFIER,
                alt_name=mod.get("alt_name"),
                details=build_modifier_details(
                    price=float(mod.get("price", 0.0)),
                    required_qty=mod.get("required_qty"),
                    max_qty=mod.get("max_qty"),
                ),
                children=[],  # Modifiers are leaf nodes; no children
            )
            m_node["details"]["source_id"] = _source_id(raw_mod_id)
            mg_node["children"].append(m_node)

        return mg_node

    # ------------------------------------------------------------------
    # Step 2: Initialize Category Nodes in declared sequence
    # ------------------------------------------------------------------
    category_nodes: dict[str, dict] = {}
    category_sort_orders: dict[str, list[str]] = {}
    raw_categories = pos_dict.get("categories", [])

    for cat in raw_categories:
        c_name = str(cat.get("name", "")).strip()
        if not c_name:
            continue
        c_id = cat.get("id") or _slugify(c_name)
        cat_details: dict[str, Any] = {"source_id": _source_id(cat.get("id"))}
        if cat.get("menu_name"):
            cat_details["menu_name"] = cat["menu_name"]
        if cat.get("item_sort_order"):
            cat_details["item_sort_order"] = list(cat["item_sort_order"])
            category_sort_orders[c_name] = list(cat["item_sort_order"])

        cat_node = build_node(
            node_id=f"cat_{c_id}",
            name=c_name,
            node_type=NodeType.CATEGORY,
            alt_name=cat.get("alt_name"),
            details=cat_details,
            children=[],
        )
        category_nodes[c_name] = cat_node

    def get_or_create_category(cat_name: str) -> dict:
        """
        Retrieve existing category node or dynamically create an 'Uncategorized'
        fallback container for orphan items.
        """
        name = cat_name.strip() if cat_name else "Uncategorized"
        if not name:
            name = "Uncategorized"
        if name not in category_nodes:
            c_id = _slugify(name)
            category_nodes[name] = build_node(
                node_id=f"cat_{c_id}",
                name=name,
                node_type=NodeType.CATEGORY,
                alt_name=None,
                details={},
                children=[],
            )
        return category_nodes[name]

    # ------------------------------------------------------------------
    # Step 3: Build Items & Attach Modifiers and Categories
    # ------------------------------------------------------------------
    raw_items = pos_dict.get("items", [])

    for idx, item in enumerate(raw_items):
        item_name = str(item.get("name", "Unnamed Item")).strip()
        item_id = item.get("id") or f"{_slugify(item_name)}_{idx}"

        # Construct Item Details payload with all properties & extra fields
        raw_hidden = bool(item.get("hidden", False))
        raw_show = item.get("show_on_pos")
        if raw_show is None:
            raw_show = not raw_hidden
        else:
            raw_show = bool(raw_show)
            if not raw_show:
                raw_hidden = True

        item_details = build_item_details(
            base_price=float(item.get("base_price", 0.0)),
            cost=float(item.get("cost", 0.0)),
            sku=str(item.get("sku", "")),
            printers=list(item.get("printers", [])),
            hidden=raw_hidden,
            show_on_pos=raw_show,
            taxable=bool(item.get("taxable", True)),
            discountable=bool(item.get("discountable", True)),
            extra=item.get("extra_fields"),
        )
        if isinstance(item.get("extra_fields"), dict) and item["extra_fields"].get("Price Type"):
            item_details["price_type"] = str(item["extra_fields"]["Price Type"]).strip()
        item_details["source_id"] = _source_id(item.get("id"))

        # Build Level 2: Item Node
        item_node = build_node(
            node_id=f"item_{item_id}",
            name=item_name,
            node_type=NodeType.ITEM,
            alt_name=item.get("alt_name"),
            details=item_details,
            children=[],
        )

        # Relational nesting: find and attach modifier groups for this item
        for mg_ref in item.get("modifier_groups", []):
            mg_ref_str = str(mg_ref).strip()
            group_data = (
                mg_by_name.get(mg_ref_str)
                or mg_by_id.get(mg_ref_str)
                or mg_by_name_lower.get(mg_ref_str.lower())
                or mg_by_alias.get(mg_ref_str.lower())
            )
            if not group_data:
                m = re.match(r"^group\s*(?:id)?\s*[:#]?\s*(\d+)$", mg_ref_str, re.IGNORECASE)
                if m:
                    group_data = mg_by_id.get(m.group(1)) or mg_by_alias.get(m.group(1))
            if group_data:
                mg_subtree = build_mod_group_subtree(group_data)
                item_node["children"].append(mg_subtree)

        # Attach item under its parent category
        cat_name = item.get("category", "Uncategorized")
        parent_cat = get_or_create_category(cat_name)
        parent_cat["children"].append(item_node)

    # ------------------------------------------------------------------
    # Step 3.5: Apply Item Sort Order within each Category
    # ------------------------------------------------------------------
    for c_name, c_node in category_nodes.items():
        sort_order = category_sort_orders.get(c_name)
        if sort_order:
            # Order items by index in sort_order; items not in sort_order follow at the end
            order_index = {name.strip().lower(): idx for idx, name in enumerate(sort_order)}
            c_node["children"].sort(
                key=lambda itm: order_index.get(str(itm.get("name", "")).strip().lower(), 999999)
            )

    # ------------------------------------------------------------------
    # Step 4: Construct Level 0 Root Node
    # ------------------------------------------------------------------
    root_node = build_node(
        node_id="root",
        name=f"{system_name} Menu Tree",
        node_type=NodeType.ROOT,
        details={
            "system": system_name,
            "total_categories": len(category_nodes),
            "total_items": len(raw_items),
            "total_modifier_groups": len(raw_mod_groups),
            **({"tax_rates": pos_dict["tax_rates"]} if pos_dict.get("tax_rates") else {}),
        },
        children=list(category_nodes.values()),
    )

    # ------------------------------------------------------------------
    # Step 5: Execute Audit Engine (Placeholder pass-through)
    # ------------------------------------------------------------------
    if run_audits:
        root_node = run_audit(root_node)

    # ------------------------------------------------------------------
    # Step 6: Automatically persist formatted JSON tree to disk
    # ------------------------------------------------------------------
    if auto_export:
        if export_path is None:
            export_dir = "exports"
            os.makedirs(export_dir, exist_ok=True)
            safe_system = _slugify(system_name)
            export_path = os.path.join(export_dir, f"{safe_system}_tree.json")
        else:
            parent_dir = os.path.dirname(export_path)
            if parent_dir:
                os.makedirs(parent_dir, exist_ok=True)

        with open(export_path, "w", encoding="utf-8") as f:
            json.dump(root_node, f, indent=2, ensure_ascii=False)

    return root_node
