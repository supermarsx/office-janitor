"""Regression tests for routing CLI progress to the TUI display."""

from __future__ import annotations

import pytest

from src.office_janitor import main_progress, progress_sink


@pytest.mark.parametrize("outcome", ["OK", "FAILED", "SKIP"])
def test_scoped_progress_matches_cli_status_and_restores_stdout(capsys, outcome):
    stage = "Mocked Office cleanup"
    status_name = {"OK": "ok", "FAILED": "fail", "SKIP": "skip"}[outcome]
    report = getattr(main_progress, f"progress_{status_name}")

    main_progress.progress(stage, newline=False)
    report("synthetic result")
    cli = capsys.readouterr().out
    assert stage in cli and outcome in cli and "synthetic result" in cli

    frames = []
    with pytest.raises(RuntimeError, match="mocked interruption"):
        with progress_sink.route_to(frames.append):
            main_progress.progress(stage, newline=False)
            report("synthetic result")
            raise RuntimeError("mocked interruption")
    assert len(frames) == 2
    assert stage in frames[0]
    assert frames[1] == f"[{outcome}] (synthetic result)"
    assert not capsys.readouterr().out

    main_progress.progress("Returned to CLI")
    assert "Returned to CLI" in capsys.readouterr().out
