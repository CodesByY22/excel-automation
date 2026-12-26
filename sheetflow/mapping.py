"""Flexible intelligent column mapping for SheetFlow.

Matches diverse business headers (e.g., Sales / Revenue / Total Amount,
Customer / Client, Unit Purchase Cost / COGS) using normalized aliases and
token/similarity scoring, while exposing confidence scores so users always
confirm or override mappings explicitly.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from difflib import SequenceMatcher
from typing import Dict, List, Optional, Sequence, Tuple

from sheetflow.utils import canonical_header


@dataclass(frozen=True)
class MappingRole:
    key: str
    label: str
    group: str  # "Core Sales", "Financials & Profit", "Operations & Inventory"
    description: str
    aliases: tuple[str, ...]


MAPPING_ROLES: tuple[MappingRole, ...] = (
    MappingRole(
        key="order_id",
        label="Order / Invoice ID",
        group="Core Sales",
        description="Unique transaction or invoice reference (repeated IDs may be multi-item orders).",
        aliases=("order id", "invoice id", "invoice no", "invoice number", "order no", "order number", "transaction id", "receipt id", "receipt no", "id"),
    ),
    MappingRole(
        key="date",
        label="Date / Order Date",
        group="Core Sales",
        description="Transaction, invoice, or order date for trends and period comparisons.",
        aliases=("order date", "invoice date", "sale date", "sales date", "transaction date", "date", "call timestamp", "created date", "start date"),
    ),
    MappingRole(
        key="product",
        label="Product / Item",
        group="Core Sales",
        description="Product, SKU, or service name sold.",
        aliases=("product", "product name", "item", "item name", "sku", "service", "service name", "description"),
    ),
    MappingRole(
        key="category",
        label="Category",
        group="Core Sales",
        description="Product category, department, or service group.",
        aliases=("category", "product category", "department", "item category", "group", "segment"),
    ),
    MappingRole(
        key="customer",
        label="Customer / Client",
        group="Core Sales",
        description="Buyer, client, or account name.",
        aliases=("customer", "customer name", "client", "client name", "buyer", "account", "account name"),
    ),
    MappingRole(
        key="quantity",
        label="Quantity Sold",
        group="Core Sales",
        description="Units sold per line item.",
        aliases=("quantity", "qty", "units", "units sold", "number of units sold", "count"),
    ),
    MappingRole(
        key="unit_price",
        label="Unit Selling Price",
        group="Financials & Profit",
        description="Selling price per unit before discount.",
        aliases=("unit selling price", "unit price", "selling price", "price", "rate", "mrp"),
    ),
    MappingRole(
        key="discount",
        label="Discount",
        group="Financials & Profit",
        description="Line-item discount amount (optional).",
        aliases=("discount", "discount amount", "rebate", "promo discount"),
    ),
    MappingRole(
        key="revenue",
        label="Revenue / Sales Total",
        group="Financials & Profit",
        description="Net sales or total line revenue.",
        aliases=("revenue", "total revenue", "sales", "total sales", "net sales", "total amount", "sales amount", "line total", "amount", "total", "grand total"),
    ),
    MappingRole(
        key="unit_cost",
        label="Unit Purchase Cost",
        group="Financials & Profit",
        description="Wholesale/purchase cost per unit (needed for Gross Profit).",
        aliases=("unit purchase cost", "unit cost", "purchase cost", "cost price per unit", "cost price per unit usd", "cost per unit", "cogs per unit"),
    ),
    MappingRole(
        key="total_cost",
        label="Total Cost / COGS",
        group="Financials & Profit",
        description="Total cost of goods sold per line item (alternative to Unit Purchase Cost).",
        aliases=("total cost", "cogs", "cost of goods sold", "cost price total", "cost price total usd", "purchase total"),
    ),
    MappingRole(
        key="expense",
        label="Operating Expense",
        group="Financials & Profit",
        description="Operating/overhead expense amount (needed for Net Profit).",
        aliases=("expense", "operating expense", "expense amount", "overhead", "opex"),
    ),
    MappingRole(
        key="payment_method",
        label="Payment Method",
        group="Operations & Inventory",
        description="How the customer paid (Cash, UPI, Card, Bank Transfer).",
        aliases=("payment method", "payment mode", "payment type", "pay method", "mode of payment"),
    ),
    MappingRole(
        key="payment_status",
        label="Payment Status",
        group="Operations & Inventory",
        description="Paid, Pending, Partial, Overdue, Refunded.",
        aliases=("payment status", "status", "invoice status", "pay status"),
    ),
    MappingRole(
        key="amount_paid",
        label="Amount Paid",
        group="Operations & Inventory",
        description="Amount already collected (used to compute Outstanding Payments).",
        aliases=("amount paid", "paid amount", "collected", "payment received", "received amount"),
    ),
    MappingRole(
        key="branch",
        label="Branch / Region",
        group="Operations & Inventory",
        description="Store location, branch, region, or sales channel.",
        aliases=("branch", "store", "region", "location", "territory", "warehouse", "outlet", "channel", "city"),
    ),
    MappingRole(
        key="stock_on_hand",
        label="Stock on Hand",
        group="Operations & Inventory",
        description="Current inventory quantity (used to flag Low-Stock Products).",
        aliases=("stock on hand", "hand in stock", "closing stock", "current stock", "inventory", "stock qty", "stock quantity", "available stock"),
    ),
)

ROLE_BY_KEY: Dict[str, MappingRole] = {r.key: r for r in MAPPING_ROLES}


@dataclass
class MappingSuggestion:
    role_key: str
    column: Optional[str]
    confidence: str  # "High", "Medium", "Low", "None"
    score: float
    reason: str
    ambiguous_candidates: List[str] = field(default_factory=list)


@dataclass
class ColumnMapping:
    """User-confirmed mapping dictionary (role_key -> dataset column or None)."""

    values: Dict[str, Optional[str]] = field(default_factory=dict)

    def get(self, role_key: str) -> Optional[str]:
        return self.values.get(role_key)

    def set(self, role_key: str, column: Optional[str]) -> None:
        self.values[role_key] = column

    @property
    def order_id(self) -> Optional[str]:
        return self.values.get("order_id")

    @property
    def date(self) -> Optional[str]:
        return self.values.get("date")

    @property
    def product(self) -> Optional[str]:
        return self.values.get("product")

    @property
    def category(self) -> Optional[str]:
        return self.values.get("category")

    @property
    def customer(self) -> Optional[str]:
        return self.values.get("customer")

    @property
    def quantity(self) -> Optional[str]:
        return self.values.get("quantity")

    @property
    def unit_price(self) -> Optional[str]:
        return self.values.get("unit_price")

    @property
    def discount(self) -> Optional[str]:
        return self.values.get("discount")

    @property
    def revenue(self) -> Optional[str]:
        return self.values.get("revenue")

    @property
    def unit_cost(self) -> Optional[str]:
        return self.values.get("unit_cost")

    @property
    def total_cost(self) -> Optional[str]:
        return self.values.get("total_cost")

    @property
    def expense(self) -> Optional[str]:
        return self.values.get("expense")

    @property
    def payment_method(self) -> Optional[str]:
        return self.values.get("payment_method")

    @property
    def payment_status(self) -> Optional[str]:
        return self.values.get("payment_status")

    @property
    def amount_paid(self) -> Optional[str]:
        return self.values.get("amount_paid")

    @property
    def branch(self) -> Optional[str]:
        return self.values.get("branch")

    @property
    def stock_on_hand(self) -> Optional[str]:
        return self.values.get("stock_on_hand")

    @property
    def has_revenue_source(self) -> bool:
        return bool(self.revenue or (self.quantity and self.unit_price))

    @property
    def has_cost_source(self) -> bool:
        return bool(self.total_cost or (self.unit_cost and self.quantity))

    def active_pairs(self) -> List[Tuple[str, str]]:
        return [(k, v) for k, v in self.values.items() if v]


def _score_header_for_role(header_norm: str, role: MappingRole) -> Tuple[float, str]:
    """Return (score in 0..1, explanation)."""
    if not header_norm:
        return 0.0, ""

    # Exact alias match
    for idx, alias in enumerate(role.aliases):
        if header_norm == alias:
            # Prefer earlier (more specific) aliases slightly
            return 1.0 - idx * 0.005, f"exact match '{alias}'"

    # Token overlap / substring match (avoid matching 'total' inside 'cost price total' for revenue!)
    header_tokens = set(header_norm.split())
    if role.key == "revenue" and "cost" in header_tokens:
        return 0.0, ""
    if role.key == "unit_price" and "cost" in header_tokens:
        return 0.0, ""
    if role.key == "date" and ("update" in header_tokens or "due" in header_tokens or "end" in header_tokens):
        # Allow End Date only if nothing else matches, lower score
        pass

    best = 0.0
    reason = ""
    for alias in role.aliases:
        alias_tokens = set(alias.split())
        if len(alias_tokens) >= 2 and alias_tokens.issubset(header_tokens):
            score = 0.86
            if score > best:
                best = score
                reason = f"contains '{alias}'"
        elif alias in header_norm and len(alias) >= 4:
            score = 0.78 if len(alias_tokens) >= 2 else 0.70
            if role.key == "date" and "end" in header_tokens and "start" not in header_tokens:
                score -= 0.15
            if score > best:
                best = score
                reason = f"similar to '{alias}'"
        else:
            sim = SequenceMatcher(None, header_norm, alias).ratio()
            if sim >= 0.82:
                score = sim * 0.82
                if score > best:
                    best = score
                    reason = f"fuzzy match '{alias}'"
    return best, reason


def suggest_column_mappings(columns: Sequence[str]) -> Dict[str, MappingSuggestion]:
    """Suggest likely column mappings with confidence scores and ambiguity notes."""
    norm_cols = [(col, canonical_header(col)) for col in columns]
    suggestions: Dict[str, MappingSuggestion] = {}
    used_cols: set[str] = set()

    # Pass 1: score all role x column combinations
    for role in MAPPING_ROLES:
        scored: list[Tuple[float, str, str]] = []
        for orig_col, norm_col in norm_cols:
            if orig_col in used_cols:
                continue
            score, reason = _score_header_for_role(norm_col, role)
            if score >= 0.62:
                scored.append((score, orig_col, reason))

        scored.sort(key=lambda item: -item[0])
        if not scored:
            suggestions[role.key] = MappingSuggestion(
                role_key=role.key,
                column=None,
                confidence="None",
                score=0.0,
                reason="No matching column found",
            )
            continue

        top_score, top_col, top_reason = scored[0]
        ambiguous = [col for sc, col, _ in scored[1:] if top_score - sc <= 0.08]
        if top_score >= 0.90 and not ambiguous:
            confidence = "High"
        elif top_score >= 0.74:
            confidence = "Medium"
        else:
            confidence = "Low"

        # Auto-select high and medium confidence matches; leave low/ambiguous suggestions visible
        selected = top_col if top_score >= 0.74 else None
        if selected:
            used_cols.add(selected)

        suggestions[role.key] = MappingSuggestion(
            role_key=role.key,
            column=top_col if selected else top_col,
            confidence=confidence,
            score=round(top_score, 2),
            reason=top_reason,
            ambiguous_candidates=ambiguous,
        )

    return suggestions


def build_default_mapping(columns: Sequence[str]) -> ColumnMapping:
    """Build a ColumnMapping seeded with high/medium-confidence suggestions."""
    suggestions = suggest_column_mappings(columns)
    values: Dict[str, Optional[str]] = {}
    for role in MAPPING_ROLES:
        sug = suggestions[role.key]
        values[role.key] = sug.column if sug.score >= 0.74 and sug.confidence in ("High", "Medium") else None
    return ColumnMapping(values=values)


def detect_dataset_kind(columns: Sequence[str], mapping: Optional[ColumnMapping] = None) -> str:
    """Classify a dataset loosely as 'sales', 'expenses', 'inventory', or 'general'."""
    m = mapping or build_default_mapping(columns)
    if m.has_revenue_source:
        return "sales"
    if m.expense and not m.product:
        return "expenses"
    if m.stock_on_hand:
        return "inventory"
    return "general"
