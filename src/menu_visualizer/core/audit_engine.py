"""
core/audit_engine.py
====================
Audit Engine for the POS Menu Audit Tool (Phase 4 & Usability Upgrades).

PURPOSE:
--------
The Audit Engine traverses the unified 4-tier menu tree after construction
and automatically inspects every node for business logic anomalies, human data-entry
errors, hardware routing gaps, grammar & typo warnings (English & Korean), and
multi-channel pricing projections.

ARCHITECTURAL PRINCIPLES:
-------------------------
1. Decoupled from Ingestion:
   Parsers (Stage 1) only extract raw vendor data. The audit engine runs exclusively
   on the completed Unified JSON Tree. Rules are 100% agnostic to whether the source
   spreadsheet was Clover, KwickPOS, Toast, or another vendor.

2. Non-Destructive Flagging:
   The audit engine never deletes or mutates core menu data (names, prices, or structures).
   It appends error codes to `details['errors']`, detailed messages to
   `details['audit_warnings']`, and multi-channel pricing models to `details['pricing_vectors']`.

3. Grammar & Typo Detection (English & Korean):
   Audits text across name, alt_name, and description fields for unbalanced brackets,
   consecutive repeated words, punctuation glitches, dangling operators, incomplete
   standalone Korean Jamo, and common food & restaurant typos.

4. Multi-Channel Revenue Vectors:
   Calculates cash discount dual-pricing (-4%), direct online ordering (+10%),
   and third-party delivery marketplace markup (+25%) for every priced item.

5. Audit Summary Rollup:
   Aggregates total audit findings at the root node level (`details['audit_summary']`)
   for high-level dashboard metrics and technician sign-off.
"""

from __future__ import annotations

import math
import re
from typing import Any

from menu_visualizer.core.schema import NodeType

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
# Grammar & Typo Detection Patterns (English & Korean)
# ---------------------------------------------------------------------------

# Common Korean restaurant menu misspellings / typos: incorrect -> suggested
KOREAN_MENU_TYPOS: dict[str, str] = {
    "찌게": "찌개",
    "감밥": "김밥",
    "떡복이": "떡볶이",
    "떡복기": "떡볶이",
    "떡볶기": "떡볶이",
    "육계장": "육개장",
    "복음밥": "볶음밥",
    "덥밥": "덮밥",
    "갈국수": "칼국수",
    "비빕밥": "비빔밥",
}

# Common English restaurant menu typos: regex pattern -> recommended spelling
ENGLISH_MENU_TYPOS: list[tuple[re.Pattern, str]] = [
    (re.compile(r"\b([sS])andwitch(es)?\b"), "Sandwich"),
    (re.compile(r"\b([tT])omatos\b"), "Tomatoes"),
    (re.compile(r"\b([pP])otatos\b"), "Potatoes"),
    (re.compile(r"\b([bB])everge(s)?\b"), "Beverage"),
    (re.compile(r"\b([bB])evarag(es)?\b"), "Beverage"),
    (re.compile(r"\b([cC])heeze\b"), "Cheese"),
    (re.compile(r"\b([aA])petizer(s)?\b"), "Appetizer"),
    (re.compile(r"\b([dD])esert(s)?\b"), "Dessert"),
    (re.compile(r"\b([cC])hiken\b"), "Chicken"),
    (re.compile(r"\b([bB])urgar(s)?\b"), "Burger"),
    (re.compile(r"\b([eE])ntre\b"), "Entree"),
    (re.compile(r"\b([sS])ource\b"), "Sauce"),
    (re.compile(r"\b([gG])iberish\b"), "Gibberish"),
    (re.compile(r"\b([rR])estaraunt\b"), "Restaurant"),
    (re.compile(r"\b([rR])esturant\b"), "Restaurant"),
    (re.compile(r"\b([cC])offe\b"), "Coffee"),
    (re.compile(r"\b([eE])xpresso\b"), "Espresso"),
    (re.compile(r"\b([sS])peical\b"), "Special"),
    (re.compile(r"\b([fF])rys\b"), "Fries"),
    (re.compile(r"\b([oO])mlet(e)?\b"), "Omelet"),
    (re.compile(r"\b([nN])oodels\b"), "Noodles"),
    (re.compile(r"\b([bB])arbeque\b"), "Barbecue"),
]

# Standalone Hangul Jamo (uncomposed consonants or vowels, e.g. 치킨ㄱ, ㅎ)
RE_STANDALONE_JAMO = re.compile(r"[\u3131-\u318e]")

# Repeated Hangul Jamo (e.g. ㅋㅋㅋ, ㅎㅎㅎ)
RE_REPEATED_HANGUL_JAMO = re.compile(r"([ㄱ-ㅎㅏ-ㅣ])\1+")

# Excessive repeated characters / elongation (3+ identical characters, e.g. "cooool", "aaaa")
RE_ELONGATED_CHARS = re.compile(r"([a-zA-Z가-힣])\1{2,}", re.IGNORECASE)

# Obvious placeholder / testing text (e.g. "gibberish", "placeholder", "dummy")
RE_PLACEHOLDER_TEXT = re.compile(
    r"(?i)\b(gibberish|placeholder|dummy)\b"
)

# Obvious keyboard walking / mashing sequences (e.g. "asdfgh", "qwertyui", "zxcvbnm", "ㅁㄴㅇㄹ", "ㅂㅈㄷㄱ")
RE_KEYBOARD_WALK = re.compile(
    r"(?i)(asdfgh|qwertyui|zxcvbnm|ㅁㄴㅇㄹ|ㅂㅈㄷㄱ)"
)

# Consecutive duplicate word (English): "word word"
RE_CONSECUTIVE_WORDS_EN = re.compile(r"\b([a-zA-Z]{2,})\s+\1\b", re.IGNORECASE)

# Consecutive duplicate word (Korean): "단어 단어"
RE_CONSECUTIVE_WORDS_KR = re.compile(r"([가-힣]{2,})\s+\1")

# Multiple consecutive punctuation marks like ,, or ;; or ::
RE_MULTIPLE_PUNCT = re.compile(r"([,;:?!]){2,}")


# ---------------------------------------------------------------------------
# Helper Inspection Functions
# ---------------------------------------------------------------------------

def is_korean_text(text: str | None) -> bool:
    """
    Check if a string contains any Korean Hangul characters.
    Maintained for backward compatibility.
    """
    if not text:
        return False
    return bool(RE_KOREAN.search(str(text)))


def round_up_price(amount: float) -> float:
    """
    Round up a currency amount to the nearest cent ($0.01),
    preventing floating-point precision artifacts.
    """
    if amount <= 0:
        return 0.0
    return math.ceil(round(amount, 6) * 100.0) / 100.0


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
        "cash": round_up_price(base_price * CASH_DISCOUNT_FACTOR),
        "online": round_up_price(base_price * ONLINE_MARKUP_FACTOR),
        "delivery": round_up_price(base_price * DELIVERY_MARKUP_FACTOR),
    }


def add_audit_issue(
    node: dict[str, Any],
    code: str,
    message: str,
    severity: str = "warning",
) -> None:
    """
    Safely append an audit issue to a node's details.
    Respects any warnings manually dismissed or ignored by the user.

    Parameters
    ----------
    node : dict[str, Any]
        Target node dictionary.
    code : str
        Machine-readable error code (e.g. 'MISSING_PRINTER_ROUTING', 'GRAMMAR_OR_SPELLING_WARNING').
    message : str
        Human-readable explanation for POS technician review.
    severity : str
        'error', 'warning', or 'info'.
    """
    details = node.setdefault("details", {})
    ignored = details.get("ignored_warnings", [])
    ignored_sigs = details.get("ignored_signatures", [])
    sig = f"{code}:{message}"
    if sig in ignored or code in ignored or sig in ignored_sigs or code in ignored_sigs:
        return

    errors = details.setdefault("errors", [])
    if code not in errors:
        errors.append(code)

    warnings = details.setdefault("audit_warnings", [])
    # Append if not an exact duplicate message
    if not any(w.get("code") == code and w.get("message") == message for w in warnings):
        warnings.append({
            "code": code,
            "message": message,
            "severity": severity,
        })


# ---------------------------------------------------------------------------
# Grammar & Typo Auditing Logic
# ---------------------------------------------------------------------------

def check_unbalanced_brackets(text: str) -> list[str]:
    """Check for mismatched opening and closing brackets/parentheses and quotes."""
    findings: list[str] = []
    pairs = [("(", ")"), ("[", "]"), ("{", "}")]
    for open_b, close_b in pairs:
        c_open = text.count(open_b)
        c_close = text.count(close_b)
        if c_open != c_close:
            findings.append(
                f"Unbalanced '{open_b}{close_b}' brackets ({c_open} open vs {c_close} close)"
            )
    if text.count('"') % 2 != 0:
        findings.append("Unclosed double quotation mark '\"'")
    clean_sq = re.sub(r"\b'\b", "", text)
    if clean_sq.count("'") % 2 != 0:
        findings.append("Unclosed single quotation mark '\''")
    return findings


def audit_text_field(field_name: str, text: str, node: dict[str, Any]) -> None:
    """
    Audit an individual string field (name, alt_name, description) for
    grammar, punctuation, typos, and formatting anomalies in English and Korean.
    """
    if not text or not isinstance(text, str):
        return

    val = text.strip()
    if not val:
        return

    # 1. Unbalanced brackets / parentheses / quotes
    for bracket_err in check_unbalanced_brackets(val):
        add_audit_issue(
            node,
            code="GRAMMAR_OR_SPELLING_WARNING",
            message=f"{field_name} '{val}': {bracket_err}.",
            severity="warning",
        )

    # 2. Consecutive duplicate words
    en_dup = RE_CONSECUTIVE_WORDS_EN.search(val)
    if en_dup:
        word = en_dup.group(1)
        add_audit_issue(
            node,
            code="GRAMMAR_OR_SPELLING_WARNING",
            message=f"{field_name} '{val}': Repeated consecutive word '{word}'.",
            severity="warning",
        )

    kr_dup = RE_CONSECUTIVE_WORDS_KR.search(val)
    if kr_dup:
        word = kr_dup.group(1)
        add_audit_issue(
            node,
            code="GRAMMAR_OR_SPELLING_WARNING",
            message=f"{field_name} '{val}': Repeated consecutive Korean word '{word}'.",
            severity="warning",
        )

    # 3. Excessive repeated punctuation (e.g. ",,", ";;", "??", "!!")
    if RE_MULTIPLE_PUNCT.search(val):
        add_audit_issue(
            node,
            code="GRAMMAR_OR_SPELLING_WARNING",
            message=f"{field_name} '{val}': Consecutive duplicate punctuation detected.",
            severity="warning",
        )

    # 4. Incomplete Korean Hangul (standalone or repeated Jamo like "치킨ㄱ" or "ㅋㅋㅋㅋ")
    jamo_match = RE_STANDALONE_JAMO.search(val)
    if jamo_match:
        add_audit_issue(
            node,
            code="GRAMMAR_OR_SPELLING_WARNING",
            message=f"{field_name} '{val}': Uncomposed standalone Korean character (Jamo '{jamo_match.group(0)}') detected.",
            severity="warning",
        )
    elif RE_REPEATED_HANGUL_JAMO.search(val):
        add_audit_issue(
            node,
            code="GRAMMAR_OR_SPELLING_WARNING",
            message=f"{field_name} '{val}': Informal Korean consonant/vowel repetition detected.",
            severity="warning",
        )

    # 5. Excessive repeated letters / elongation (3+ identical letters, e.g. "Cooool", "aaaa")
    elongated = RE_ELONGATED_CHARS.search(val)
    if elongated:
        add_audit_issue(
            node,
            code="GRAMMAR_OR_SPELLING_WARNING",
            message=f"{field_name} '{val}': Excessive repeated characters '{elongated.group(0)}' (potential typo or elongation).",
            severity="warning",
        )

    # 6. Obvious placeholder / testing text or keyboard mashing (e.g. "gibberish", "asdfgh", "ㅁㄴㅇㄹ")
    placeholder = RE_PLACEHOLDER_TEXT.search(val)
    if placeholder:
        add_audit_issue(
            node,
            code="GRAMMAR_OR_SPELLING_WARNING",
            message=f"{field_name} '{val}': Test or placeholder text '{placeholder.group(0)}' detected.",
            severity="warning",
        )
    keyboard_walk = RE_KEYBOARD_WALK.search(val)
    if keyboard_walk:
        add_audit_issue(
            node,
            code="GRAMMAR_OR_SPELLING_WARNING",
            message=f"{field_name} '{val}': Potential keyboard-mashing sequence detected in '{keyboard_walk.group(0)}'.",
            severity="warning",
        )

    # 7. Common Korean menu spelling typos
    for typo, correction in KOREAN_MENU_TYPOS.items():
        if typo in val:
            add_audit_issue(
                node,
                code="GRAMMAR_OR_SPELLING_WARNING",
                message=f"{field_name} '{val}': Common Korean typo '{typo}' detected (suggested spelling: '{correction}').",
                severity="warning",
            )

    # 11. Common English menu spelling typos
    for pattern, suggestion in ENGLISH_MENU_TYPOS:
        match = pattern.search(val)
        if match:
            typo_word = match.group(0)
            add_audit_issue(
                node,
                code="GRAMMAR_OR_SPELLING_WARNING",
                message=f"{field_name} '{val}': Possible English spelling error '{typo_word}' (suggested spelling: '{suggestion}').",
                severity="warning",
            )


def audit_node_grammar(node: dict[str, Any]) -> None:
    """
    Inspect all human-readable string fields of any menu tree node for grammar & spelling anomalies.
    """
    name = node.get("name")
    if name:
        audit_text_field("Name", str(name), node)

    alt_name = node.get("alt_name")
    if alt_name:
        audit_text_field("Alternate Name", str(alt_name), node)

    details = node.get("details", {})
    if isinstance(details, dict):
        desc = details.get("description") or details.get("Description")
        if desc:
            audit_text_field("Description", str(desc), node)


# ---------------------------------------------------------------------------
# Dedicated Rule Auditing Functions
# ---------------------------------------------------------------------------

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

    Applies grammar & typo checks, price anomaly detection, hardware routing checks,
    modifier integrity checks, pricing projection vectors, and compiles a comprehensive
    root-level summary.

    Parameters
    ----------
    tree_root : dict[str, Any]
        The root node dictionary of the constructed menu tree.

    Returns
    -------
    dict[str, Any]
        The audited tree root dictionary, enriched with audit warnings,
        pricing vectors, and an audit summary.
    """
    if not isinstance(tree_root, dict):
        return tree_root

    # Grammar check on Root
    audit_node_grammar(tree_root)

    issue_counts: dict[str, int] = {}
    total_items = 0
    items_with_issues = 0

    system_name = str(tree_root.get("details", {}).get("system", "")).strip().lower()
    # KwickPOS export templates do not include hardware/printer routing columns
    check_printers = "kwick" not in system_name

    def record_node_issues(node: dict[str, Any]) -> None:
        errs = node.get("details", {}).get("errors", [])
        for err in errs:
            issue_counts[err] = issue_counts.get(err, 0) + 1

    # Record any root errors
    record_node_issues(tree_root)

    categories = tree_root.get("children", [])

    for cat in categories:
        # Grammar & outlier checks on Category
        audit_node_grammar(cat)
        audit_category_price_outliers(cat)
        record_node_issues(cat)

        items = cat.get("children", [])
        for item in items:
            total_items += 1

            # Grammar check on Item
            audit_node_grammar(item)

            # Audit Item (Rules 3, 4, 5, Pricing Vectors)
            audit_item_node(item, check_printers=check_printers)

            item_errors = item.get("details", {}).get("errors", [])
            if item_errors:
                items_with_issues += 1
            record_node_issues(item)

            # Check modifier groups & individual modifiers
            for mg in item.get("children", []):
                audit_node_grammar(mg)
                record_node_issues(mg)

                for mod in mg.get("children", []):
                    audit_node_grammar(mod)
                    record_node_issues(mod)

    total_issues = sum(issue_counts.values())

    # Attach Root-Level Audit Summary (KR language count removed per user request)
    root_details = tree_root.setdefault("details", {})
    root_details["audit_summary"] = {
        "total_issues": total_issues,
        "items_audited": total_items,
        "items_with_issues": items_with_issues,
        "issue_counts": issue_counts,
    }

    return tree_root
