# -*- coding: utf-8 -*-
"""
Recovery action plan monitor.

Pure functions (no NiceGUI, no network) so they are easy to unit test.
Tracks corrective-action plans, per-action progress, flags overdue/blocked
items, and emits improvement suggestions at plan + portfolio level.
"""

from __future__ import annotations

import copy
from datetime import date, datetime
from typing import Any


# ---------------------------------------------------------------------------
# Recovery plan CRUD
# ---------------------------------------------------------------------------

def create_recovery_plan(plans: list[dict], name: str, description: str = "",
                         target_date: str | None = None,
                         status: str = "active") -> dict:
    """Append a new recovery plan and return it."""
    plan = {
        "id": _next_id(plans),
        "name": name,
        "description": description,
        "target_date": target_date,
        "status": status,
        "created_at": date.today().isoformat(),
        "updated_at": date.today().isoformat(),
    }
    plans.append(copy.deepcopy(plan))
    return plan


def update_recovery_plan(plans: list[dict], plan_id: int, **fields) -> dict | None:
    """Update arbitrary fields on a plan; return it or None."""
    allowed = {"name", "description", "target_date", "status"}
    for p in plans:
        if p["id"] == plan_id:
            for k, v in fields.items():
                if k in allowed:
                    p[k] = v
            p["updated_at"] = date.today().isoformat()
            return copy.deepcopy(p)
    return None


def delete_recovery_plan(plans: list[dict], plan_id: int,
                         actions: list[dict] | None = None) -> bool:
    """Remove a plan by id. If ``actions`` is passed, cascade-delete its actions.
    Returns True if removed."""
    for i, p in enumerate(plans):
        if p["id"] == plan_id:
            plans.pop(i)
            if actions is not None:
                actions[:] = [a for a in actions if a.get("plan_id") != plan_id]
            return True
    return False


def get_recovery_plan(plans: list[dict], plan_id: int) -> dict | None:
    """Return a copy of a plan by id, or None."""
    for p in plans:
        if p["id"] == plan_id:
            return copy.deepcopy(p)
    return None


def list_recovery_plans(plans: list[dict]) -> list[dict]:
    """Return copies of all plans."""
    return copy.deepcopy(plans)


# ---------------------------------------------------------------------------
# Recovery action CRUD
# ---------------------------------------------------------------------------

_actions_store: list[dict] = []  # module-level action registry


def create_recovery_action(actions: list[dict], plan_id: int, description: str,
                           owner: str = "", due_date: str | None = None,
                           progress: float = 0.0,
                           status: str = "pending") -> dict:
    """Append a recovery action to ``actions`` and return it."""
    action = {
        "id": _next_id(actions),
        "plan_id": plan_id,
        "description": description,
        "owner": owner,
        "due_date": due_date,
        "progress": float(max(0.0, min(100.0, progress))),
        "status": status,
        "created_at": date.today().isoformat(),
        "updated_at": date.today().isoformat(),
    }
    actions.append(copy.deepcopy(action))
    return action


def update_recovery_action(actions: list[dict], action_id: int, **fields) -> dict | None:
    """Update arbitrary fields on an action; return it or None."""
    allowed = {"description", "owner", "due_date", "progress", "status"}
    for a in actions:
        if a["id"] == action_id:
            if "progress" in fields:
                fields["progress"] = float(max(0.0, min(100.0, fields["progress"])))
            for k, v in fields.items():
                if k in allowed:
                    a[k] = v
            a["updated_at"] = date.today().isoformat()
            return copy.deepcopy(a)
    return None


def delete_recovery_action(actions: list[dict], action_id: int) -> bool:
    """Remove an action by id. Returns True if removed."""
    for i, a in enumerate(actions):
        if a["id"] == action_id:
            actions.pop(i)
            return True
    return False


def get_recovery_action(actions: list[dict], action_id: int) -> dict | None:
    """Return a copy of an action by id, or None."""
    for a in actions:
        if a["id"] == action_id:
            return copy.deepcopy(a)
    return None


def list_recovery_actions(actions: list[dict]) -> list[dict]:
    """Return copies of all actions."""
    return copy.deepcopy(actions)


def actions_for_plan(actions: list[dict], plan_id: int) -> list[dict]:
    """Return all actions belonging to a plan."""
    return [copy.deepcopy(a) for a in actions if a.get("plan_id") == plan_id]


# ---------------------------------------------------------------------------
# Progress rollup + overdue / blocked detection
# ---------------------------------------------------------------------------

def plan_summary(plan: dict, actions: list[dict]) -> dict:
    """Return progress detail for a single plan + its actions."""
    plan_actions = [copy.deepcopy(a) for a in actions if a.get("plan_id") == plan["id"]]
    total = len(plan_actions)
    completed = sum(1 for a in plan_actions if a["status"] == "completed")
    progress = round((completed / total * 100.0) if total else 0.0, 2)
    overdue = _count_overdue(plan_actions)
    blocked = sum(1 for a in plan_actions if a["status"] == "blocked")
    in_progress = sum(1 for a in plan_actions if a["status"] == "in_progress")
    pending = sum(1 for a in plan_actions if a["status"] == "pending")
    plan_status = _plan_status(progress, overdue, blocked)
    return {
        "id": plan["id"],
        "name": plan["name"],
        "description": plan.get("description", ""),
        "target_date": plan.get("target_date"),
        "status": plan_status,
        "total_actions": total,
        "completed": completed,
        "progress": progress,
        "overdue": overdue,
        "blocked": blocked,
        "in_progress": in_progress,
        "pending": pending,
    }


def all_plans_with_summary(plans: list[dict], actions: list[dict]) -> list[dict]:
    """Return progress detail for every plan."""
    return [plan_summary(p, actions) for p in plans]


# ---------------------------------------------------------------------------
# Portfolio summary + suggestions
# ---------------------------------------------------------------------------

def recovery_portfolio_summary(plans: list[dict], actions: list[dict]) -> dict:
    """Aggregate portfolio stats across all plans."""
    details = all_plans_with_summary(plans, actions)
    if not details:
        return {
            "plan_count": 0,
            "total_actions": 0,
            "completed_actions": 0,
            "overall_progress": 0.0,
            "status": "no_data",
            "overdue_plan_count": 0,
            "overdue_actions": 0,
            "blocked_actions": 0,
        }
    total_actions = sum(d["total_actions"] for d in details)
    completed = sum(d["completed"] for d in details)
    progress = round((completed / total_actions * 100.0) if total_actions else 0.0, 2)
    overdue_plans = sum(1 for d in details if d["overdue"] > 0)
    total_overdue = sum(d["overdue"] for d in details)
    total_blocked = sum(d["blocked"] for d in details)
    overall = _portfolio_status(details)
    return {
        "plan_count": len(details),
        "total_actions": total_actions,
        "completed_actions": completed,
        "overall_progress": progress,
        "status": overall,
        "overdue_plan_count": overdue_plans,
        "overdue_actions": total_overdue,
        "blocked_actions": total_blocked,
    }


def recovery_portfolio_suggestion(plans: list[dict], actions: list[dict]) -> str:
    """Return an improvement suggestion for the whole recovery portfolio."""
    s = recovery_portfolio_summary(plans, actions)
    if s["plan_count"] == 0:
        return "No recovery plans defined yet. Create a plan first."
    overdue = s["overdue_actions"]
    blocked = s["blocked_actions"]
    progress = s["overall_progress"]
    if overdue > 0 or blocked > 0:
        return (
            f"{overdue} action(s) overdue and {blocked} blocked across "
            f"{s['overdue_plan_count']} plan(s). Suggested actions: escalate "
            f"to plan owners, reassign blocked tasks, add resources, or revise "
            f"due dates."
        )
    if progress < 50.0:
        return (
            f"Overall progress {progress:.1f}% is below half. Suggested "
            f"actions: confirm owners and due dates, set up weekly check-ins, "
            f"and prioritize high-impact actions."
        )
    if progress >= 100.0:
        return (
            "All recovery actions complete. Suggested actions: run a "
            "retrospective, capture lessons learned, and close the plans."
        )
    return (
        f"Recovery on track at {progress:.1f}% overall progress. Continue "
        "monitoring; escalate any action that slips past its due date."
    )


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _next_id(items: list[dict]) -> int:
    return max((i["id"] for i in items), default=0) + 1


def _count_overdue(actions: list[dict]) -> int:
    """Actions with a due date in the past that are not completed/blocked."""
    today = date.today().isoformat()
    count = 0
    for a in actions:
        due = a.get("due_date")
        if not due or a["status"] in ("completed", "blocked"):
            continue
        if due < today:
            count += 1
    return count


def _plan_status(progress: float, overdue: int, blocked: int) -> str:
    if overdue > 0:
        return "overdue"
    if blocked > 0:
        return "blocked"
    if progress >= 100.0:
        return "completed"
    if progress > 0:
        return "in_progress"
    return "pending"


def _portfolio_status(details: list[dict]) -> str:
    if any(d["overdue"] > 0 for d in details):
        return "overdue"
    if any(d["blocked"] > 0 for d in details):
        return "blocked"
    if all(d["progress"] >= 100.0 for d in details):
        return "completed"
    return "in_progress"
