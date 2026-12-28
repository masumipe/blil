# -*- coding: utf-8 -*-
"""
Budget implementation monitor.

Pure functions (no NiceGUI, no network) so they are easy to unit test.
Tracks allocated vs actual spend, computes variance, and emits improvement
suggestions at both per-budget and portfolio level.

JSON persistence layer is minimal: callers are expected to pass in/out
dicts.  A lightweight in-memory store is provided for CLI testing; the
renderers (docxbuild/pptxbuild) will consume these functions directly.
"""

from __future__ import annotations

import copy
from datetime import date, datetime
from typing import Any


# ---------------------------------------------------------------------------
# Budget CRUD
# ---------------------------------------------------------------------------

def create_budget(budgets: list[dict], name: str, period: str, category: str,
                  allocated: float, actual: float = 0.0,
                  status: str = "active") -> dict:
    """Append a new budget to ``budgets`` and return it."""
    budget = {
        "id": _next_id(budgets),
        "name": name,
        "period": period,
        "category": category,
        "allocated": float(allocated),
        "actual": float(actual),
        "status": status,
        "created_at": date.today().isoformat(),
        "updated_at": date.today().isoformat(),
    }
    budgets.append(copy.deepcopy(budget))
    return budget


def set_actual(budgets: list[dict], budget_id: int, actual: float) -> dict | None:
    """Set the actual spend for a budget; return the updated budget or None."""
    for b in budgets:
        if b["id"] == budget_id:
            b["actual"] = float(actual)
            b["updated_at"] = date.today().isoformat()
            return copy.deepcopy(b)
    return None


def update_budget(budgets: list[dict], budget_id: int, **fields) -> dict | None:
    """Update arbitrary fields on a budget; return it or None."""
    allowed = {"name", "period", "category", "allocated", "actual", "status"}
    for b in budgets:
        if b["id"] == budget_id:
            for k, v in fields.items():
                if k in allowed:
                    b[k] = v
            b["updated_at"] = date.today().isoformat()
            return copy.deepcopy(b)
    return None


def delete_budget(budgets: list[dict], budget_id: int) -> bool:
    """Remove a budget by id. Returns True if removed."""
    for i, b in enumerate(budgets):
        if b["id"] == budget_id:
            budgets.pop(i)
            return True
    return False


def get_budget(budgets: list[dict], budget_id: int) -> dict | None:
    """Return a copy of a budget by id, or None."""
    for b in budgets:
        if b["id"] == budget_id:
            return copy.deepcopy(b)
    return None


def list_budgets(budgets: list[dict]) -> list[dict]:
    """Return copies of all budgets."""
    return copy.deepcopy(budgets)


# ---------------------------------------------------------------------------
# Variance computation
# ---------------------------------------------------------------------------

def budget_variance(budget: dict) -> dict:
    """Return variance detail for a single budget."""
    allocated = float(budget.get("allocated", 0))
    actual = float(budget.get("actual", 0))
    var_abs = actual - allocated
    var_pct = (var_abs / allocated * 100.0) if allocated else 0.0
    status = _budget_status(var_pct)
    return {
        "id": budget["id"],
        "name": budget["name"],
        "period": budget["period"],
        "category": budget["category"],
        "allocated": allocated,
        "actual": actual,
        "variance_abs": round(var_abs, 2),
        "variance_pct": round(var_pct, 2),
        "status": status,
    }


def all_budgets_with_variance(budgets: list[dict]) -> list[dict]:
    """Return variance detail for every budget."""
    return [budget_variance(b) for b in budgets]


# ---------------------------------------------------------------------------
# Portfolio summary + suggestions
# ---------------------------------------------------------------------------

def portfolio_summary(budgets: list[dict]) -> dict:
    """Aggregate portfolio stats across all budgets."""
    details = all_budgets_with_variance(budgets)
    if not details:
        return {
            "budget_count": 0,
            "total_allocated": 0.0,
            "total_actual": 0.0,
            "total_variance_abs": 0.0,
            "total_variance_pct": 0.0,
            "status": "no_data",
            "over_budget_count": 0,
            "on_track_count": 0,
            "under_budget_count": 0,
        }
    total_allocated = sum(d["allocated"] for d in details)
    total_actual = sum(d["actual"] for d in details)
    total_var = total_actual - total_allocated
    total_var_pct = (total_var / total_allocated * 100.0) if total_allocated else 0.0
    over = sum(1 for d in details if d["status"] == "over_budget")
    under = sum(1 for d in details if d["status"] == "under_budget")
    on_track = len(details) - over - under
    overall = _portfolio_status(total_var_pct)
    return {
        "budget_count": len(details),
        "total_allocated": round(total_allocated, 2),
        "total_actual": round(total_actual, 2),
        "total_variance_abs": round(total_var, 2),
        "total_variance_pct": round(total_var_pct, 2),
        "status": overall,
        "over_budget_count": over,
        "on_track_count": on_track,
        "under_budget_count": under,
    }


def portfolio_suggestion(budgets: list[dict]) -> str:
    """Return an improvement suggestion for the whole portfolio."""
    s = portfolio_summary(budgets)
    if s["budget_count"] == 0:
        return "No budgets defined yet. Create a budget first."
    over = s["over_budget_count"]
    under = s["under_budget_count"]
    pct = s["total_variance_pct"]
    if over > under:
        return (
            f"{over} budget(s) are over budget vs {under} under budget "
            f"({pct:+.1f}% overall). Suggested actions: review discretionary "
            f"line items in over-budget categories, defer non-critical "
            f"purchases, and consider reallocating surplus from under-budget "
            f"categories."
        )
    if under > over:
        return (
            f"{under} budget(s) are under budget vs {over} over budget "
            f"({pct:+.1f}% overall). Suggested actions: consider reallocating "
            f"surplus to higher-priority categories or carrying it forward to "
            f"the next period."
        )
    return (
        f"Budgets are balanced ({pct:+.1f}% overall variance). "
        f"Continue monitoring; revisit allocations if any single category drifts "
        f"beyond ±10%."
    )


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _next_id(budgets: list[dict]) -> int:
    return max((b["id"] for b in budgets), default=0) + 1


def _budget_status(var_pct: float) -> str:
    if var_pct > 10.0:
        return "over_budget"
    if var_pct < -10.0:
        return "under_budget"
    return "on_track"


def _portfolio_status(var_pct: float) -> str:
    if var_pct > 10.0:
        return "over_budget"
    if var_pct < -10.0:
        return "under_budget"
    return "on_track"


# ---------------------------------------------------------------------------
# Lightweight in-memory store for standalone / CLI testing
# ---------------------------------------------------------------------------

class BudgetStore:
    """Thread-unsafe in-memory list-backed store. Useful for CLI/tests."""

    def __init__(self) -> None:
        self._budgets: list[dict] = []

    # CRUD
    def create(self, name: str, period: str, category: str, allocated: float,
               actual: float = 0.0) -> dict:
        return create_budget(self._budgets, name, period, category, allocated, actual)

    def set_actual(self, budget_id: int, actual: float) -> dict | None:
        return set_actual(self._budgets, budget_id, actual)

    def update(self, budget_id: int, **fields) -> dict | None:
        return update_budget(self._budgets, budget_id, **fields)

    def delete(self, budget_id: int) -> bool:
        return delete_budget(self._budgets, budget_id)

    def get(self, budget_id: int) -> dict | None:
        return get_budget(self._budgets, budget_id)

    def list(self) -> list[dict]:
        return list_budgets(self._budgets)

    # Variance / portfolio
    def variance(self, budget_id: int) -> dict | None:
        b = self.get(budget_id)
        return budget_variance(b) if b else None

    def all_variance(self) -> list[dict]:
        return all_budgets_with_variance(self._budgets)

    def summary(self) -> dict:
        return portfolio_summary(self._budgets)

    def suggestion(self) -> str:
        return portfolio_suggestion(self._budgets)
