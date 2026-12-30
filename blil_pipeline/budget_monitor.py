# -*- coding: utf-8 -*-
"""
Budget implementation monitor.

Pure functions (no NiceGUI, no network) so they are easy to unit test.
Tracks allocated vs actual spend, computes variance, and emits improvement
suggestions at both per-budget and portfolio level.

JSON persistence layer is minimal: callers are expected to pass in/out
dicts.  The renderers (docxbuild/pptxbuild) will consume these functions
directly.
"""

from __future__ import annotations

import copy
from datetime import date


# ---------------------------------------------------------------------------
# Budget helpers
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
    overall = _budget_status(total_var_pct)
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
