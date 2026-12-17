"""Synthetic tests for the inventory future wait (no Office probes)."""

from concurrent.futures import FIRST_COMPLETED, Future
from unittest import TestCase
from unittest.mock import patch

from office_janitor import spinner


class FutureWaitTests(TestCase):
    def test_wait_for_futures_ready_never_waits(self):
        ready = Future()
        ready.set_result("already done")

        with patch.object(spinner.concurrent.futures, "wait") as wait:
            assert spinner.wait_for_futures({"ready": ready}) == {"ready": "already done"}
        wait.assert_not_called()

    def test_wait_for_futures_wakes_when_last_probe_finishes(self):
        ready = Future()
        ready.set_result(1)
        late = Future()

        def complete_probe(futures, *, timeout, return_when):
            assert futures == [late]
            assert timeout == 0.1
            assert return_when == FIRST_COMPLETED
            late.set_result(2)

        with patch.object(spinner.concurrent.futures, "wait", side_effect=complete_probe) as wait:
            assert spinner.wait_for_futures({"ready": ready, "late": late}) == {"ready": 1, "late": 2}
        wait.assert_called_once()

    def test_wait_for_futures_never_waits_past_remaining_timeout(self):
        stalled = Future()
        with (
            patch.object(spinner.time, "monotonic", side_effect=[0.0, 0.03, 0.05]),
            patch.object(spinner.concurrent.futures, "wait") as wait,
            self.assertRaises(TimeoutError),
        ):
            spinner.wait_for_futures({"stalled": stalled}, timeout=0.05)

        wait.assert_called_once()
        self.assertAlmostEqual(wait.call_args.kwargs["timeout"], 0.02)
        assert stalled.cancelled()

    def test_wait_for_futures_checks_cancel_after_bounded_wait(self):
        stalled = Future()
        with (
            patch.object(spinner, "is_cancelled", side_effect=[False, True]),
            patch.object(spinner.concurrent.futures, "wait") as wait,
            self.assertRaises(KeyboardInterrupt),
        ):
            spinner.wait_for_futures({"stalled": stalled}, poll_interval=0.05)

        wait.assert_called_once_with([stalled], timeout=0.05, return_when=FIRST_COMPLETED)
        assert stalled.cancelled()

    def test_wait_for_futures_preserves_probe_exception(self):
        failed = Future()
        error = ValueError("synthetic probe failed")
        failed.set_exception(error)

        with self.assertRaises(ValueError) as caught:
            spinner.wait_for_futures({"failed": failed})
        assert caught.exception is error
