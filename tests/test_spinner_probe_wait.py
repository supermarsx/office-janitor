"""Tests for prompt completion of read-only probe groups."""

from concurrent.futures import FIRST_COMPLETED, Future

import pytest

from src.office_janitor import spinner


def test_probe_wait_wakes_on_completion(monkeypatch):
    completed: Future[int] = Future()
    pending: Future[int] = Future()
    completed.set_result(1)
    monkeypatch.setattr(spinner, "is_cancelled", lambda: False)

    def complete_on_wait(futures, *, timeout, return_when):
        assert futures == [pending]
        assert timeout == 0.1
        assert return_when == FIRST_COMPLETED
        pending.set_result(2)

    monkeypatch.setattr(spinner, "wait", complete_on_wait)
    assert spinner.wait_for_futures({"ready": completed, "pending": pending}) == {
        "ready": 1,
        "pending": 2,
    }


def test_probe_wait_remaining_timeout_and_cancel(monkeypatch):
    pending: Future[int] = Future()
    ticks = iter((0.0, 0.01, 0.05))
    monkeypatch.setattr(spinner.time, "monotonic", lambda: next(ticks))
    monkeypatch.setattr(spinner, "is_cancelled", lambda: False)
    waits = []

    def advance(_futures, *, timeout, return_when):
        waits.append(timeout)

    monkeypatch.setattr(spinner, "wait", advance)
    with pytest.raises(TimeoutError):
        spinner.wait_for_futures({"pending": pending}, timeout=0.05)
    assert waits == [pytest.approx(0.04)]
    assert pending.cancelled()

    pending = Future()
    monkeypatch.setattr(spinner.time, "monotonic", lambda: 0.0)
    monkeypatch.setattr(spinner, "is_cancelled", lambda: True)
    with pytest.raises(KeyboardInterrupt):
        spinner.wait_for_futures({"pending": pending})
    assert pending.cancelled()
