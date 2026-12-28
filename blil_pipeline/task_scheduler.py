# -*- coding: utf-8 -*-
"""
Task scheduler with reminders.

Task CRUD is pure (no NiceGUI, no network) for easy unit testing.
The reminder scheduler is a single asyncio TaskScheduler that polls every 30 s
and fires a reminder alert when a task's reminder time arrives.

Usage (CLI / test):
    from blil_pipeline.task_scheduler import create_task, TaskScheduler
    sched = TaskScheduler()
    t = create_task(tasks, "Review Q3 budget", "Check variance report",
                    "2026-10-15", "14:00", "high", [60])
    await sched.start()
    ... later ...
    await sched.stop()
"""

from __future__ import annotations

import asyncio
import copy
from datetime import date, datetime, time
from typing import Any


# ---------------------------------------------------------------------------
# Task CRUD (pure functions)
# ---------------------------------------------------------------------------

def create_task(tasks: list[dict], title: str, description: str = "",
                due_date: str | None = None, due_time: str | None = None,
                priority: str = "medium",
                reminders_minutes_before: list[int] | None = None,
                status: str = "pending") -> dict:
    """Append a new task and return it."""
    task = {
        "id": _next_id(tasks),
        "title": title,
        "description": description,
        "due_date": due_date,
        "due_time": due_time,
        "priority": priority,
        "reminders_minutes_before": reminders_minutes_before or [],
        "status": status,
        "created_at": date.today().isoformat(),
        "updated_at": date.today().isoformat(),
    }
    tasks.append(copy.deepcopy(task))
    return task


def update_task(tasks: list[dict], task_id: int, **fields) -> dict | None:
    """Update arbitrary fields on a task; return it or None."""
    allowed = {"title", "description", "due_date", "due_time", "priority",
               "reminders_minutes_before", "status"}
    for t in tasks:
        if t["id"] == task_id:
            for k, v in fields.items():
                if k in allowed:
                    t[k] = v
            t["updated_at"] = date.today().isoformat()
            return copy.deepcopy(t)
    return None


def delete_task(tasks: list[dict], task_id: int) -> bool:
    """Remove a task by id. Returns True if removed."""
    for i, t in enumerate(tasks):
        if t["id"] == task_id:
            tasks.pop(i)
            return True
    return False


def get_task(tasks: list[dict], task_id: int) -> dict | None:
    """Return a copy of a task by id, or None."""
    for t in tasks:
        if t["id"] == task_id:
            return copy.deepcopy(t)
    return None


def list_tasks(tasks: list[dict]) -> list[dict]:
    """Return copies of all tasks."""
    return copy.deepcopy(tasks)


def pending_tasks(tasks: list[dict]) -> list[dict]:
    """Return tasks that are not completed or cancelled."""
    return [copy.deepcopy(t) for t in tasks if t["status"] not in ("completed", "cancelled")]


def tasks_due_today(tasks: list[dict]) -> list[dict]:
    """Return tasks whose due_date is today."""
    today = date.today().isoformat()
    return [copy.deepcopy(t) for t in tasks if t.get("due_date") == today]


# ---------------------------------------------------------------------------
# Reminder alert message
# ---------------------------------------------------------------------------

def reminder_alert_message(task: dict, minutes_before: int) -> str:
    """Build the reminder alert text for a task."""
    due = f"{task.get('due_date','?')} {task.get('due_time','')}".strip()
    return (
        f"⏰ REMINDER: '{task['title']}' is due in {minutes_before} minute(s) "
        f"(due {due}). Priority: {task.get('priority','medium').upper()}."
    )


# ---------------------------------------------------------------------------
# Asyncio reminder scheduler
# ---------------------------------------------------------------------------

class TaskScheduler:
    """Background asyncio loop that fires reminders when they become due.

    Polls every 30 seconds. For each pending task with reminders configured,
    computes each reminder's ``run_at`` (due datetime minus minutes) and fires
    once when ``now >= run_at`` and the reminder has not already fired.
    """

    def __init__(self, poll_interval: float = 30.0) -> None:
        self.poll_interval = poll_interval
        self._task: asyncio.Task | None = None
        self._running = False
        self._fired: set[int] = set()  # reminder keys already fired
        self.callback: callable | None = None  # optional hook: (task, minutes) -> None

    @property
    def running(self) -> bool:
        return self._running

    async def start(self) -> None:
        """Start the scheduler loop."""
        if self._running:
            return
        self._running = True
        self._task = asyncio.create_task(self._loop())
        print("[TaskScheduler] started (poll every "
              f"{self.poll_interval:.0f}s)")

    async def stop(self) -> None:
        """Stop the scheduler loop."""
        self._running = False
        if self._task:
            self._task.cancel()
            try:
                await self._task
            except asyncio.CancelledError:
                pass
            self._task = None
        print("[TaskScheduler] stopped")

    async def _loop(self) -> None:
        while self._running:
            try:
                await self._tick()
            except Exception as exc:  # pragma: no cover - defensive
                print(f"[TaskScheduler] tick error: {exc}")
            await asyncio.sleep(self.poll_interval)

    async def _tick(self) -> None:
        now = datetime.now()
        # We need access to the task list; the scheduler holds a reference.
        tasks = getattr(self, "_tasks", [])
        for task in tasks:
            if task["status"] in ("completed", "cancelled"):
                continue
            due_date = task.get("due_date")
            due_time = task.get("due_time")
            if not due_date:
                continue
            try:
                due_dt = datetime.combine(
                    date.fromisoformat(due_date),
                    time.fromisoformat(due_time) if due_time else time(23, 59),
                )
            except ValueError:
                continue
            for minutes in task.get("reminders_minutes_before", []):
                run_at = due_dt - __import__("datetime").timedelta(minutes=minutes)
                key = (task["id"], minutes)
                if key in self._fired:
                    continue
                if now >= run_at:
                    self._fired.add(key)
                    msg = reminder_alert_message(task, minutes)
                    print(msg)
                    if self.callback:
                        try:
                            self.callback(task, minutes)
                        except Exception:  # pragma: no cover - defensive
                            pass

    def attach_tasks(self, tasks: list[dict]) -> None:
        """Give the scheduler a reference to the live task list."""
        self._tasks = tasks

    def add_reminder(self, tasks: list[dict], task_id: int,
                     minutes_before: int) -> bool:
        """Append an extra reminder (minutes-before) to a task."""
        for t in tasks:
            if t["id"] == task_id:
                mins = t.setdefault("reminders_minutes_before", [])
                if minutes_before not in mins:
                    mins.append(minutes_before)
                    mins.sort()
                t["updated_at"] = date.today().isoformat()
                return True
        return False


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _next_id(tasks: list[dict]) -> int:
    return max((t["id"] for t in tasks), default=0) + 1
