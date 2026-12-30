"""Respawn guard: the per-card decision whether a ready/review task may be
re-spawned on this tick.

Split out of ``hermes_cli.kanban_db_dispatch``; origin-resident helpers are
reached late-bound via ``_kb`` (import-cycle breaking) so monkeypatching
``kanban_db.<name>`` keeps working. ``kanban_db_dispatch`` re-imports
:func:`check_respawn_guard` at the bottom of the module — callers and tests
keep reading/patching ``kanban_db_dispatch.check_respawn_guard``.
"""

from __future__ import annotations

from dataclasses import dataclass
import re
import sqlite3
import time
from typing import Any
from typing import Iterator
from typing import Optional

# Route provenance belongs to the original claim, not the task's mutable override.
# Unknown legacy runs deliberately do not enter the M365 retry budget.
CLAIMED_M365 = (
    "EXISTS (SELECT 1 FROM task_events e WHERE e.run_id=r.id "
    "AND e.task_id=r.task_id AND e.kind='claimed' "
    "AND json_extract(CASE WHEN json_valid(e.payload) THEN e.payload ELSE '{}' END, "
    "'$.provider_override')='custom:m365-copilot')"
)


# Patterns in a failed run's recorded error that indicate a quota / auth
# blocker. These errors won't resolve by retrying immediately — auto-block
# instead. The auth family is a curated list, not an open `auth\w*` stem: that
# stem also matched ordinary English words like "author"/"authored"/
# "authoring"/"authoritative" in worker progress prose, parking a healthy card
# forever (#117009).
_RESPAWN_BLOCKER_RE = re.compile(
    r"\b(quota|rate[\s_\-]?limit|429|403|"
    r"auth|authenticat(?:e|es|ed|ing|ion)|authoriz(?:e|es|ed|ing|ation)|"
    r"authoris(?:e|es|ed|ing|ation)|authz|"
    r"unauthorized|forbidden|billing|subscription|"
    r"access[\s_]denied|permission[\s_]denied|"
    r"invalid[\s_]api[\s_]key)\b",
    re.IGNORECASE,
)

# Within this window a completed run counts as "recent proof"; don't re-spawn.
_RESPAWN_GUARD_SUCCESS_WINDOW = 3600  # 1 hour

# Within this window a GitHub PR URL in a comment blocks re-spawn.
_RESPAWN_GUARD_PR_WINDOW = 86400  # 24 hours

_RESPAWN_GUARD_PR_URL_RE = re.compile(
    r"https?://github\.com/[^/\s]+/[^/\s]+/pull/\d+",
    re.IGNORECASE,
)


def check_respawn_guard(
    conn: sqlite3.Connection, task_id: str, *, lane: str = "ready",
) -> Optional[str]:
    """Return a guard reason if ``task_id`` should NOT be re-spawned, else None.

    Called per ready/review row before any claim attempt. Priority order:
    ``"infrastructure_cooldown"`` (latest run is a ``spawn_failed`` the host
    refused — no restart-safe scope — within the cooldown; never counted),
    ``"rate_limit_cooldown"`` (latest run ``rate_limited`` within the cooldown;
    checked BEFORE ``blocker_auth`` because the run's own recorded error is
    quota-flavored and would otherwise park the task forever — that path never
    increments ``consecutive_failures``), ``"blocker_auth"`` (the evidence
    picked by ``_blocker_evidence`` matches a quota/auth pattern while the
    task's ``last_failure_error`` stamp still stands — ``unblock_task``,
    ``complete_task`` or ``assign_task`` to a different profile NULLs the stamp, and a cleared
    stamp is the operator's "retry"; the breaker still trips eventually), then
    for the ready lane only ``"recent_success"`` (completed run within the window, unless
    a re-queue event arrived after it — a deliberate re-run) and ``"active_pr"``
    (PR URL in a recent comment; re-spawning risks a duplicate PR — unless a
    handoff event followed the comment: the named profile must work on that
    PR). The review lane skips the last two: they are the *inputs* to a review
    handoff. Stale / dead claim locks are NOT a guard reason — the reclaim
    passes own those.
    """
    row = conn.execute(
        "SELECT last_failure_error, provider_override FROM tasks WHERE id = ?",
        (task_id,),
    ).fetchone()
    if row is None:
        return None

    now = int(time.time())

    # 1. Rate-limit cooldown — see docstring for why this precedes blocker_auth.
    #    LATEST run only: a newer crash/completion supersedes the rate-limit run.
    #    An infrastructure spawn refusal (#114720) shares the cooldown: the host
    #    condition is not the card's (its text may still say 403), so it retries
    #    forever, spaced, and reaches neither the breaker nor blocker_auth.
    rl_cooldown = _kb._resolve_rate_limit_cooldown_seconds()
    if rl_cooldown > 0 and row["provider_override"] == "custom:m365-copilot":
        # Explicit M365 tasks on this board share the native provider route.
        # A peer throttle delays new/reclaimed workers, without cancelling
        # in-flight work or changing another provider's policy.
        peer = conn.execute(
            "SELECT r.ended_at FROM task_runs r WHERE r.outcome='rate_limited' "
            "AND r.ended_at IS NOT NULL AND " + CLAIMED_M365 +
            " ORDER BY r.ended_at DESC, r.id DESC LIMIT 1",
        ).fetchone()
        peer_ended = _kb._to_epoch(peer["ended_at"]) if peer else None
        if peer_ended is not None and (now - peer_ended) < rl_cooldown:
            return "rate_limit_cooldown"
    latest_run = conn.execute(
        "SELECT outcome, ended_at, metadata, error FROM task_runs "
        "WHERE task_id = ? AND ended_at IS NOT NULL "
        "ORDER BY ended_at DESC, id DESC LIMIT 1",  # runs end on whole seconds: the later insert wins a tie
        (task_id,),
    ).fetchone()
    infrastructure = (latest_run is not None and latest_run["outcome"] == "spawn_failed"
                      and bool(_kb._json_dict(latest_run["metadata"]).get("infrastructure")))
    ended_at = _kb._to_epoch(latest_run["ended_at"]) if infrastructure else None
    if rl_cooldown > 0 and ended_at is not None and (now - ended_at) < rl_cooldown:
        return "infrastructure_cooldown"
    if latest_run is not None and latest_run["outcome"] == "rate_limited":
        if rl_cooldown <= 0:
            # Cooldown disabled — respawn immediately, skipping blocker_auth so
            # the stamped rate-limit text doesn't re-trap the task.
            return None
        ended_at = _kb._to_epoch(latest_run["ended_at"])
        if ended_at is not None and (now - ended_at) < rl_cooldown:
            return "rate_limit_cooldown"
        # Cooldown elapsed — return early so blocker_auth doesn't catch the
        # stamped rate-limit text; this path intentionally retries forever
        # (spaced by the cooldown) until quota returns or a real run supersedes it.
        return None

    # 2. Quota / auth blocker: retrying immediately will not help.  The text
    #    judged is normally the LATEST ended run's own ``error`` (fallbacks in
    #    ``_blocker_evidence``), not the task-level ``last_failure_error``:
    #    that stamp is only written on failures and cleared only on success,
    #    unblock, a manual reclaim, reassignment or a board transfer, so a later run ending ``blocked``/
    #    ``review_requested``/``changes_requested`` leaves a stale quota
    #    string parked over evidence that no longer holds it (#119070).  The
    #    stamp still gates the match (``_blocker_evidence`` returns None while
    #    it is NULL) because NULLing it is the operator's "retry"; without the
    #    gate, a cleared task would re-park on the same run's error with no CLI
    #    escape left.  A plain crash is different: its
    #    persisted error includes the worker's last captured output, which is
    #    context rather than a diagnosis and may contain benign commands such
    #    as ``claude auth status`` (#117097).
    err = _blocker_evidence(row["last_failure_error"], latest_run)
    latest_outcome = latest_run["outcome"] if latest_run is not None else None
    if err and latest_outcome != "crashed" and not infrastructure and _RESPAWN_BLOCKER_RE.search(err):
        return "blocker_auth"

    # Review-lane spawns stop here: a recent completed run and a fresh PR URL
    # are the canonical *inputs* to a review handoff, not duplicate-work signals.
    if lane == "review":
        return None

    # 3. Completed run within guard window. Exception: an explicit re-queue
    #    AFTER that success (done→ready drag, re-promotion, unblock, reclaim) is
    #    a deliberate "run it again" — otherwise a manual done→ready would sit
    #    silently held until the window elapses.
    success = max((t for t, _ in _rows_since(
        conn, "task_runs", task_id, now - _RESPAWN_GUARD_SUCCESS_WINDOW, "AND outcome = 'completed'")), default=None)
    if success is not None and not any(_rows_since(
            conn, "task_events", task_id, success, "AND kind IN ('status', 'promoted', 'unblocked', 'reclaimed')")):
        return "recent_success"

    # 4. GitHub PR URL in a recent comment — prior worker already opened a PR.
    #    Exception: a handoff AFTER the newest PR comment (operator reassign,
    #    reviewer changes_requested, review reopen) names the profile that must
    #    now work on THAT PR — a closer or the implementer finishing it, not a
    #    duplicate implementation (#111910). A crash/reclaim is not a handoff,
    #    so the worker that opened the PR is still not re-spawned against it.
    pr_times = [t for t, c in _rows_since(conn, "task_comments", task_id, now - _RESPAWN_GUARD_PR_WINDOW,
                                          cols=", body", unreadable=now)  # duplicate-PR risk: fail closed
                if _RESPAWN_GUARD_PR_URL_RE.search(_kb._lossy_text(c["body"]) or "")]
    if pr_times:
        # Strictly after: a same-second tie stays guarded (fail closed).
        if any(_is_handoff_event(e["kind"], e["payload"]) for _, e in _rows_since(
                conn, "task_events", task_id, max(pr_times),
                "AND kind IN ('assigned', 'changes_requested', 'review_reopened')", cols=", kind, payload", strict=True)):
            return None
        return "active_pr"

    return None


_GUARD_TIME_COLS = {"task_runs": "ended_at", "task_events": "created_at", "task_comments": "created_at"}

# Failing outcomes whose ``_record_task_failure`` path stamps ``last_failure_error`` together
# with closing the run: when such a run carries no text of its own, the stamp stands in for it.
_STAMPING_OUTCOMES = frozenset({"spawn_failed", "timed_out", "gave_up"})


def _blocker_evidence(stamp: Any, latest_run: Optional[sqlite3.Row]) -> Optional[str]:
    """Text that may still claim a quota/auth blocker, or None.

    None while the stamp is cleared (the operator's retry latch). Otherwise the latest ended run's
    own ``error``; the stamp stands in when there is no ended run at all (boards migrated from
    ``last_spawn_error``) or the latest run is a stamping failure that recorded no text."""
    if stamp is None:
        return None
    if latest_run is None:
        return _kb._lossy_text(stamp)
    if latest_run["error"] is not None:
        return _kb._lossy_text(latest_run["error"])
    return _kb._lossy_text(stamp) if latest_run["outcome"] in _STAMPING_OUTCOMES else None


def _rows_since(conn: sqlite3.Connection, table: str, task_id: str, since: int, where: str = "", *,
                cols: str = "", strict: bool = False, unreadable: Optional[int] = None) -> Iterator[tuple[int, Any]]:
    """``(epoch, row)`` for ``task_id``'s ``table`` rows timed at/after ``since`` (after, if ``strict``).
    SQLite sorts TEXT above every INTEGER, so the indexed range also returns every text stamp (written
    outside the mutators, #97455); those are decided on their parsed epoch. An unreadable time is
    dropped (never guards or lifts) unless the caller substitutes ``unreadable``."""
    col = _GUARD_TIME_COLS[table]
    sql = f"SELECT {col}{cols} FROM {table} WHERE task_id = ? {where} AND {col} {'>' if strict else '>='} ?"
    for row in conn.execute(sql, (task_id, since)):
        t = _kb._to_epoch(row[0])
        t = unreadable if t is None else t
        if t is not None and (t > since if strict else t >= since):
            yield t, row


def _is_handoff_event(kind: str, payload: Optional[str]) -> bool:
    """Only an ``assigned`` event that moves the card to a DIFFERENT profile is
    a handoff. A no-op re-assign (dev→dev via CLI/dashboard/``reassign
    --reclaim``), an unassign, or the dispatcher's own
    ``kanban.default_assignee`` write would otherwise lift ``active_pr`` for
    the very implementer that opened the PR. Events without ``from`` (written
    before it was recorded) are not trusted as handoffs — fail closed."""
    if kind != "assigned":
        return True
    data = _kb._json_or(payload, {})
    if not isinstance(data, dict) or data.get("source") == "kanban.default_assignee":
        return False
    to = data.get("assignee")
    return bool(to) and "from" in data and data["from"] != to


from hermes_cli import kanban_db as _kb


@dataclass
class DeadWorker:
    """How ``detect_crashed_workers`` should book one dead worker."""

    kind: str
    code: Optional[int]
    error_text: str
    event_kind: str
    event_payload: dict
    protocol_violation: bool = False
    rate_limited: bool = False
    terminal_provider: bool = False
    """``KANBAN_TERMINAL_PROVIDER_EXIT_CODE``: the provider rejected the worker's
    credential/model — trips the breaker on this first occurrence."""

    @property
    def run_outcome(self) -> str:
        # A rate-limited requeue is recorded as ``rate_limited`` so board history
        # doesn't show a phantom crash for a quota wall.
        if self.kind in {"provider_refused", "terminal_integration_error", "provider_outcome_unknown"}:
            return "blocked"
        return "rate_limited" if self.rate_limited else "crashed"


def classify_terminal_stop(kind, code, pid, claimer):
    """Terminal typed stops do not spend the crash budget or auto-reenter."""
    if kind in {"provider_refused", "terminal_integration_error", "provider_outcome_unknown"}:
        reason = {
            "provider_refused": "provider refusal; no replay authorized",
            "terminal_integration_error": "terminal integration error; correct the fault before distinct work",
            "provider_outcome_unknown": "provider outcome or teardown unknown; reconcile before any further send",
        }[kind]
        return DeadWorker(
            kind, code, f"pid {pid} stopped: {reason}", kind,
            {"pid": pid, "claimer": claimer, "exit_kind": kind, "exit_code": code,
             "retryable": False},
        )
    return None


def stop_after_worker_exit(conn, row, dead: DeadWorker) -> bool:
    """Set the bounded terminal disposition using the exact original claim."""
    terminal_stop = dead.kind in {"provider_refused", "terminal_integration_error", "provider_outcome_unknown"}
    claimed_m365 = dead.rate_limited and conn.execute(
        "SELECT 1 FROM task_runs r WHERE r.id=? AND r.task_id=? AND " + CLAIMED_M365,
        (row["current_run_id"], row["id"]),
    ).fetchone()
    if claimed_m365:
        # An explicit M365 worker may make at most two automatic
        # reentries after its initial throttle. History is durable
        # across cron ticks/restarts; owner must authorize distinct work.
        prior_limits = conn.execute(
            "SELECT COUNT(*) FROM task_runs r WHERE r.task_id=? AND r.outcome='rate_limited' AND " + CLAIMED_M365,
            (row["id"],),
        ).fetchone()[0]
        if prior_limits >= 2:
            terminal_stop = True
            dead.event_kind = "rate_limit_exhausted"
            dead.error_text = "M365 rate-limit retry budget exhausted; operator review required"
            dead.event_payload["rate_limit_budget_exhausted"] = True
            dead.event_payload["rate_limited_attempts"] = prior_limits + 1
    return terminal_stop


def record_terminal_stop(conn, task_id, dead: DeadWorker, source_status, run_id):
    """Record sticky operator hold within the caller's reclaim transaction."""
    from hermes_cli import kanban_db as _kb
    # Stop atomically under the original PID/claim; never charge the
    # crash breaker or release the refused task to another worker.
    conn.execute(
        "UPDATE tasks SET block_kind='needs_input', block_recurrences=1, "
        "last_failure_error=? WHERE id=? AND status='blocked'",
        (dead.error_text[:500], task_id),
    )
    # The blocked event is the durable sticky hold recognized by
    # recompute_ready, even with a zero crash counter.
    _kb._append_event(conn, task_id, "blocked", {
        "kind": "needs_input", "reason": dead.error_text,
        "disposition": dead.event_kind, "source_status": source_status,
    }, run_id=run_id)
