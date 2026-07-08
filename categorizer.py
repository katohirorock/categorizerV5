"""
Categorize a list of transactions using the loaded rule set.
Applies first-match-wins rules for income and expense separately.

The March $1,218 Connection accounting-split is applied for business accounts.

Credit card statement transactions:
  - section == 'credit_card_payment' -> tagged 'CREDIT CARD PAYMENT' directly,
    bypassing keyword rules. This category should be marked as
    Capital/Non-Operating in the rules (it is, by default) since the
    outflow is normally already counted as an expense on the checking
    account statement that paid the card off — counting it again here
    would double it.
  - section == 'credit_card_purchase' -> categorized normally via the usual
    expense keyword rules (same rule set as debit card purchases).

Also provides helpers for the "review before generating" workflow:
  group_uncategorized()      — collapse uncategorized transactions into
                                unique vendor/counterparty groups so the
                                user only answers once per vendor.
  apply_manual_categories()  — apply the user's answers back onto the
                                actual transactions.
  build_rule_from_group()    — turn a group + chosen category into a new
                                [keyword, category] rule for persistence.
"""

import re


def _match_rule(description_lower, rules):
    """Return category if any rule matches, else None. Rules format: [[keyword, category], ...]"""
    for kw, cat in rules:
        if not kw:
            continue
        if kw in description_lower:
            return cat
    return None


def categorize_transactions(transactions, rules, account_type="business"):
    """
    Apply rules in-place. Adds tx['category'] to each transaction.
    Splits the March $1,218 Connection payment for business accounts.
    """
    income_rules = rules.get("income_rules", [])
    expense_rules = rules.get("expense_rules", [])

    for tx in transactions:
        # Credit card statement special-casing
        if tx.get("section") == "credit_card_payment":
            tx["category"] = "CREDIT CARD PAYMENT"
            continue

        desc = tx["description"].lower()
        if tx["type"] == "income":
            cat = _match_rule(desc, income_rules)
            tx["category"] = cat or "UNCATEGORIZED INCOME"
        else:
            cat = _match_rule(desc, expense_rules)
            if cat:
                tx["category"] = cat
            elif tx.get("section") == "fees":
                tx["category"] = "FEES"
            elif tx.get("section") in ("checks_paid", "other_withdrawals"):
                tx["category"] = "OUTROS"
            else:
                tx["category"] = "UNCATEGORIZED EXPENSE"

    if account_type == "business":
        i = 0
        while i < len(transactions):
            tx = transactions[i]
            if (tx["type"] == "expense" and
                "zelle payment to connection" in tx["description"].lower() and
                abs(tx["amount"] - 1218.00) < 0.01):
                splits = []
                for portion, cat, tag in [
                    (430.00, "BUSINESS TAX", "1/3 Business Tax"),
                    (430.00, "BUSINESS TAX", "2/3 Business Tax"),
                    (358.00, "PERSONAL TAX", "3/3 Personal Tax"),
                ]:
                    s = tx.copy()
                    s["amount"] = portion
                    s["category"] = cat
                    s["description"] = tx["description"] + f" [SPLIT - {tag}]"
                    splits.append(s)
                transactions[i:i+1] = splits
                i += len(splits)
            else:
                i += 1


# ==============================================================
# Pre-generation review workflow helpers
# ==============================================================

_REF_PATTERNS = [
    re.compile(r"\bcard\s*\d{3,4}\b", re.IGNORECASE),
    re.compile(r"transaction\s*#:\s*\S+", re.IGNORECASE),
    re.compile(r"ppd id:\s*\S+", re.IGNORECASE),
    re.compile(r"tel id:\s*\S+", re.IGNORECASE),
    re.compile(r"\b[a-z0-9]{8,}\b\s*$", re.IGNORECASE),
    re.compile(r"\s+\d{5,}\s*$"),
]


def normalize_for_grouping(description):
    """Collapse a transaction description to a stable vendor/counterparty key."""
    d = description
    for pat in _REF_PATTERNS:
        d = pat.sub("", d)
    d = re.sub(r"\s{2,}", " ", d).strip()
    return d.lower()


def group_uncategorized(months_data):
    """
    Group uncategorized transactions across all periods by normalized
    description, so the review UI only needs to ask once per distinct
    vendor/counterparty rather than once per individual transaction.
    Returns a list of dicts sorted by total amount descending.
    """
    groups = {}
    for period, txs in months_data:
        for tx in txs:
            if not tx["category"].startswith("UNCATEGORIZED"):
                continue
            key = normalize_for_grouping(tx["description"])
            if key not in groups:
                groups[key] = {
                    "key": key,
                    "sample_description": tx["description"][:120],
                    "type": tx["type"],
                    "count": 0,
                    "total_amount": 0.0,
                    "periods": set(),
                }
            groups[key]["count"] += 1
            groups[key]["total_amount"] += tx["amount"]
            groups[key]["periods"].add(period)

    result = sorted(groups.values(), key=lambda g: -g["total_amount"])
    for g in result:
        g["periods"] = sorted(g["periods"])
    return result


def apply_manual_categories(months_data, category_map):
    """
    category_map: {normalized_key: category_name}
    Applies the chosen category to every transaction whose normalized
    description matches a key with a non-empty category. Returns the
    number of transactions updated.
    """
    updated = 0
    for period, txs in months_data:
        for tx in txs:
            if not tx["category"].startswith("UNCATEGORIZED"):
                continue
            key = normalize_for_grouping(tx["description"])
            chosen = category_map.get(key)
            if chosen:
                tx["category"] = chosen
                updated += 1
    return updated


def build_rule_from_group(group, category):
    """Turn a resolved group into a persistable [keyword, category] rule."""
    return [group["key"], category]
