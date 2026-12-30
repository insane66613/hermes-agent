"""The respawn guard's ``blocker_auth`` evidence (``hermes_cli.kanban_db_respawn_guard``).

A quota/auth ``tasks.last_failure_error`` stamp left by an older run must not park a card a newer
run superseded (#119070; live write-up shimpeiws/hermes-setup#545), and clearing the stamp stays
the operator's retry. Cooldown order, the ``crashed`` exclusion and the curated pattern live in
``test_kanban_db.py``.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from hermes_cli import kanban_db as kb
from hermes_cli import kanban_db_connect as kbc
from hermes_cli import kanban_db_dispatch as kbd


@pytest.fixture
def kanban_home(tmp_path, monkeypatch):
    """Isolated HERMES_HOME with an empty kanban DB."""
    home = tmp_path / ".hermes"
    home.mkdir()
    monkeypatch.setenv("HERMES_HOME", str(home))
    monkeypatch.setattr(Path, "home", lambda: tmp_path)
    kb.init_db()
    return home


def _seed_ended_run(conn, tid, *, outcome, error=None, ended_at=5_000_000):
    """Claim ``tid`` and close its run with ``outcome``/``error``; the caller
    then resets the task row."""
    kb.claim_task(conn, tid)
    run_id = kb.get_task(conn, tid).current_run_id
    conn.execute(
        "UPDATE task_runs SET outcome=?, status='failed', ended_at=?, error=? WHERE id=?",
        (outcome, ended_at, error, run_id),
    )


def test_respawn_guard_ignores_stale_stamp_after_later_run(kanban_home):
    """A quota/auth ``last_failure_error`` left by an OLDER failure must not
    park the card once a later run ended without that diagnosis.

    The stamp is written only on failures and cleared only on success, an
    unblock, a manual reclaim, ``assign_task`` to another profile or a board transfer, so a run that ends
    ``blocked`` (observation timeout) or ``review_requested`` leaves the stale
    quota string behind.
    Judging the stamp instead of the latest run's own ``error`` parked ready
    cards forever — observed live in shimpeiws/hermes-setup#545 and the same
    wedge as upstream #119070 in the review lane.
    """
    with kbc.connect() as conn:
        stale_stamp = "pid 1 exited rate-limited (quota wall) — requeued"

        # Latest run ended ``blocked`` with no error text: the quota stamp is
        # stale and the card must be allowed to respawn.
        timed_out = kb.create_task(conn, title="timed out", assignee="a")
        _seed_ended_run(conn, timed_out, outcome="blocked")
        conn.execute(
            "UPDATE tasks SET status='ready', current_run_id=NULL, "
            "claim_lock=NULL, claim_expires=NULL, worker_pid=NULL, "
            "last_failure_error=? WHERE id=?",
            (stale_stamp, timed_out),
        )

        # Same stale stamp on the review lane after a ``review_requested``
        # run — the #119070 wedge.
        handed_off = kb.create_task(conn, title="handed off", assignee="a")
        _seed_ended_run(conn, handed_off, outcome="review_requested")
        conn.execute(
            "UPDATE tasks SET status='review', current_run_id=NULL, "
            "claim_lock=NULL, claim_expires=NULL, worker_pid=NULL, "
            "last_failure_error=? WHERE id=?",
            (stale_stamp, handed_off),
        )

        conn.commit()

        assert kbd.check_respawn_guard(conn, timed_out) is None
        assert kbd.check_respawn_guard(conn, handed_off, lane="review") is None


def test_respawn_guard_cleared_stamp_lets_operator_retry(kanban_home):
    """``unblock_task`` NULLs ``last_failure_error`` — the operator's "retry".

    A card blocked by a quota/auth ``gave_up`` run must respawn after a real
    unblock even though the run's recorded ``error`` still matches the blocker
    pattern: otherwise the cleared stamp buys nothing and the card re-parks on
    the next tick with no CLI escape left.
    """
    with kbc.connect() as conn:
        tid = kb.create_task(conn, title="auth gave up", assignee="a")
        _seed_ended_run(
            conn, tid, outcome="gave_up", error="provider authentication failed",
        )
        conn.execute(
            "UPDATE tasks SET status='blocked', current_run_id=NULL, "
            "claim_lock=NULL, claim_expires=NULL, worker_pid=NULL, "
            "consecutive_failures=2, last_failure_error=? WHERE id=?",
            ("provider authentication failed", tid),
        )
        conn.commit()

        # Guarded while still blocked-fresh: fresh auth evidence, stamp set.
        assert kbd.check_respawn_guard(conn, tid) == "blocker_auth"

        assert kb.unblock_task(conn, tid)
        assert kb.get_task(conn, tid).status == "ready"
        assert kbd.check_respawn_guard(conn, tid) is None


def _exited_status(code: int) -> int:
    """Raw wait-status for an exited child."""
    return code << 8


@pytest.mark.parametrize("reason,code,event", [
    ("content_policy_blocked", 79, "provider_refused"),
    ("terminal_m365_integration", 80, "terminal_integration_error"),
    ("provider_outcome_unknown", 81, "provider_outcome_unknown"),
])
def test_terminal_turn_disposition_blocks_without_crash_budget(kanban_home, monkeypatch, reason, code, event):
    from hermes_cli import kanban_db as _kb
    from hermes_cli import kanban_db_dispatch as _kbd
    from hermes_cli.turn_exit import turn_exit_code

    assert turn_exit_code({"failed": True, "failure_reason": reason,
                           "failure_retryable": False}, kanban_worker=True) == code
    monkeypatch.setattr(_kb, "_pid_alive", lambda _pid: False)
    monkeypatch.setenv("HERMES_KANBAN_CRASH_GRACE_SECONDS", "0")
    with kbc.connect() as conn:
        host = _kb._claimer_id().split(":", 1)[0]
        tid = kb.create_task(conn, title="terminal-stop", assignee="a", max_retries=5)
        assert kb.claim_task(conn, tid, claimer=f"{host}:w0") is not None
        pid = 71031
        conn.execute("UPDATE tasks SET worker_pid=? WHERE id=?", (pid, tid))
        conn.commit()
        _kbd._record_worker_exit(pid, _exited_status(code))
        crashed = kbd.detect_crashed_workers(conn)
        assert tid not in crashed
        task = kb.get_task(conn, tid)
        assert task.status == "blocked"
        assert task.consecutive_failures == 0
        assert task.block_kind == "needs_input"
        assert conn.execute("SELECT COUNT(*) FROM task_events WHERE task_id=? AND kind=?",
                            (tid, event)).fetchone()[0] == 1
        assert conn.execute("SELECT outcome FROM task_runs WHERE task_id=?", (tid,)).fetchone()[0] == "blocked"
        kb.recompute_ready(conn)
        assert kb.get_task(conn, tid).status == "blocked"


def test_m365_rate_limit_budget_is_bounded_and_sticky(kanban_home, monkeypatch):
    from hermes_cli import kanban_db as _kb
    from hermes_cli import kanban_db_dispatch as _kbd

    monkeypatch.setattr(_kb, "_pid_alive", lambda _pid: False)
    monkeypatch.setenv("HERMES_KANBAN_CRASH_GRACE_SECONDS", "0")
    with kbc.connect() as conn:
        host = _kb._claimer_id().split(":", 1)[0]
        tid = kb.create_task(conn, title="limited", assignee="a",
                             model_override="m365-copilot-gpt62-sol-reasoning",
                             provider_override="custom:m365-copilot")
        for i in range(3):
            assert kb.claim_task(conn, tid, claimer=f"{host}:w{i}") is not None
            pid = 71100 + i
            conn.execute("UPDATE tasks SET worker_pid=? WHERE id=?", (pid, tid))
            conn.commit()
            _kbd._record_worker_exit(pid, _exited_status(_kb.KANBAN_RATE_LIMIT_EXIT_CODE))
            _kbd.detect_crashed_workers(conn)
            task = kb.get_task(conn, tid)
            assert task.status == ("blocked" if i == 2 else "ready")
            assert task.consecutive_failures == 0
        kb.recompute_ready(conn)
        assert kb.get_task(conn, tid).status == "blocked"
        assert conn.execute("SELECT COUNT(*) FROM task_runs WHERE task_id=? AND outcome='rate_limited'",
                            (tid,)).fetchone()[0] == 3
        assert conn.execute("SELECT COUNT(*) FROM task_events WHERE task_id=? AND kind='rate_limit_exhausted'",
                            (tid,)).fetchone()[0] == 1


def test_m365_shared_cooldown_defers_other_task(kanban_home, monkeypatch):
    monkeypatch.setenv("HERMES_KANBAN_RATE_LIMIT_COOLDOWN_SECONDS", "300")
    with kbc.connect() as conn:
        kwargs = {"assignee": "a", "model_override": "m365-copilot-gpt62-sol-reasoning",
                  "provider_override": "custom:m365-copilot"}
        first = kb.create_task(conn, title="limited one", **kwargs)
        second = kb.create_task(conn, title="limited two", **kwargs)
        assert kb.claim_task(conn, first) is not None
        kb._end_run(conn, first, outcome="rate_limited")
        conn.commit()
        # A subsequent override cannot erase the actual originating route.
        kb.set_model_override(conn, first, "other-model", "custom:other")
        assert kbd.check_respawn_guard(conn, second) == "rate_limit_cooldown"


def test_m365_budget_excludes_previous_other_route(kanban_home, monkeypatch):
    from hermes_cli import kanban_db as _kb
    from hermes_cli import kanban_db_dispatch as _kbd
    monkeypatch.setattr(_kb, "_pid_alive", lambda _pid: False)
    monkeypatch.setenv("HERMES_KANBAN_CRASH_GRACE_SECONDS", "0")
    with kbc.connect() as conn:
        host = _kb._claimer_id().split(":", 1)[0]
        tid = kb.create_task(conn, title="switched", assignee="a",
                             model_override="other-model", provider_override="custom:other")
        peer = kb.create_task(conn, title="peer", assignee="a",
                              model_override="m365-copilot-gpt62-sol-reasoning",
                              provider_override="custom:m365-copilot")
        for i in range(3):
            if i == 2:
                kb.set_model_override(conn, tid, "m365-copilot-gpt62-sol-reasoning", "custom:m365-copilot")
                assert kbd.check_respawn_guard(conn, peer) is None
            assert kb.claim_task(conn, tid, claimer=f"{host}:w{i}") is not None
            # Even a mid-run edit applies to the next claim, not this receipt.
            if i == 2:
                kb.set_model_override(conn, tid, "other-model", "custom:other")
            pid = 71200 + i
            conn.execute("UPDATE tasks SET worker_pid=? WHERE id=?", (pid, tid))
            conn.commit()
            _kbd._record_worker_exit(pid, _exited_status(_kb.KANBAN_RATE_LIMIT_EXIT_CODE))
            _kbd.detect_crashed_workers(conn)
            assert kb.get_task(conn, tid).status == "ready"
        assert kbd.check_respawn_guard(conn, peer) == "rate_limit_cooldown"
