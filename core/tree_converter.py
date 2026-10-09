"""
core/tree_converter.py
======================
Universal Tree Converter for the POS Menu Audit Tool.

Converts any POS intermediate dictionary (from CloverParser, KwickPOSParser, etc.)
into a standard 4-tier visual tree hierarchy:
    Root ➔ Category ➔ Item ➔ Modifier Group ➔ Modifier

Features:
  - Uses `build_node()` from `core/schema.py` for every node.
  - Relational linking: resolves category and modifier group references.
  - Graceful fallbacks: orphan items placed into 'Uncategorized'.
  - Passes through extra columns in `details.extra_fields`.
  - Integrates with `core/audit_engine.py` (placeholder).
  - Automatically exports the formatted JSON to `exports/<system>_tree.json`.
"""

from __future__ import annotations

import json
import os
import re
from typing import Any

from core.schema import (
    NodeType,
    build_node,
    build_item_details,
    build_modifier_details,
    build_modifier_group_details,
)
from core.audit_engine import run_audit


def _slugify(text: str) -> str:
    """Create a URL/ID friendly slug from text."""
    clean = re.sub(r"[^\w\s-]", "", str(text)).strip().lower()
    return re.sub(r"[-\s]+", "_", clean) or "id"


def convert_to_tree(
    pos_dict: dict[str, Any],
    export_path: str | None = None,
    run_audits: bool = True,
    auto_export: bool = True,
) -> dict[str, Any]:
    """
    Convert a POS intermediate dictionary into the unified tree structure.

    Parameters
    ----------
    pos_dict : dict
        Intermediate dictionary following core/schema.py contract
        (keys: system, categories, modifier_groups, items).
    export_path : str | None
        Optional path where the resulting JSON should be saved.
        Defaults to 'exports/<system>_tree.json'.
    run_audits : bool
        Whether to run the audit engine over the resulting tree.
    auto_export : bool
        Whether to write the resulting JSON to disk.

    Returns
    -------
    dict
        Unified tree root dictionary.
    """
    system_name = pos_dict.get("system", "POS")

    # ------------------------------------------------------------------
    # 1. Index modifier groups for fast relational lookup
    # ------------------------------------------------------------------
    raw_mod_groups = pos_dict.get("modifier_groups", [])
    mg_by_name: dict[str, dict] = {}
    mg_by_id: dict[str, dict] = {}

    for g in raw_mod_groups:
        g_name = str(g.get("name", "")).strip()
        if g_name:
            mg_by_name[g_name] = g
        gid = g.get("id")
        if gid is not None and str(gid).strip():
            mg_by_id[str(gid).strip()] = g

    def build_mod_group_subtree(group_data: dict) -> dict:
        """Construct a modifier_group node with all its modifier children."""
        g_name = group_data.get("name", "Unnamed Option")
        g_id = group_data.get("id") or _slugify(g_name)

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

        for idx, mod in enumerate(group_data.get("modifiers", [])):
            m_name = mod.get("name", "Option")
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
                children=[],
            )
            mg_node["children"].append(m_node)

        return mg_node

    # ------------------------------------------------------------------
    # 2. Build Category Nodes in order
    # ------------------------------------------------------------------
    category_nodes: dict[str, dict] = {}
    raw_categories = pos_dict.get("categories", [])

    for cat in raw_categories:
        c_name = str(cat.get("name", "")).strip()
        if not c_name:
            continue
        c_id = cat.get("id") or _slugify(c_name)
        cat_details: dict[str, Any] = {}
        if cat.get("menu_name"):
            cat_details["menu_name"] = cat["menu_name"]

        cat_node = build_node(
            node_id=f"cat_{c_id}",
            name=c_name,
            node_type=NodeType.CATEGORY,
            alt_name=cat.get("alt_name"),
            details=cat_details,
            children=[],
        )
        category_nodes[c_name] = cat_node

    # Helper to get or create category
    def get_or_create_category(cat_name: str) -> dict:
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
    # 3. Build Items and attach to Categories
    # ------------------------------------------------------------------
    raw_items = pos_dict.get("items", [])

    for idx, item in enumerate(raw_items):
        item_name = str(item.get("name", "Unnamed Item")).strip()
        item_id = item.get("id") or f"{_slugify(item_name)}_{idx}"

        item_details = build_item_details(
            base_price=float(item.get("base_price", 0.0)),
            cost=float(item.get("cost", 0.0)),
            sku=str(item.get("sku", "")),
            printers=list(item.get("printers", [])),
            hidden=bool(item.get("hidden", False)),
            taxable=bool(item.get("taxable", True)),
            discountable=bool(item.get("discountable", True)),
            extra=item.get("extra_fields"),
        )

        item_node = build_node(
            node_id=f"item_{item_id}",
            name=item_name,
            node_type=NodeType.ITEM,
            alt_name=item.get("alt_name"),
            details=item_details,
            children=[],
        )

        # Attach referenced modifier groups to this item
        for mg_ref in item.get("modifier_groups", []):
            mg_ref_str = str(mg_ref).strip()
            group_data = mg_by_name.get(mg_ref_str) or mg_by_id.get(mg_ref_str)
            if group_data:
                mg_subtree = build_mod_group_subtree(group_data)
                item_node["children"].append(mg_subtree)

        cat_name = item.get("category", "Uncategorized")
        parent_cat = get_or_create_category(cat_name)
        parent_cat["children"].append(item_node)

    # ------------------------------------------------------------------
    # 4. Construct Root Node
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
        },
        children=list(category_nodes.values()),
    )

    # ------------------------------------------------------------------
    # 5. Run Audit Engine (Placeholder)
    # ------------------------------------------------------------------
    if run_audits:
        root_node = run_audit(root_node)

    # ------------------------------------------------------------------
    # 6. Auto-export to disk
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
