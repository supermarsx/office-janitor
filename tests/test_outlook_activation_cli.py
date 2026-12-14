"""! @brief Test safe dispatch for Outlook scan and targeted activation reset."""

from __future__ import annotations

import json
from pathlib import Path
from types import SimpleNamespace

import pytest

from office_janitor import local_activation, main, outlook_scan

LICENSE_ID = "EWW_12345678-0000-0000-0000-123456789abc_001"


def unexpected(*args, **kwargs):
    raise AssertionError("Unexpected mutation or elevation")


@pytest.mark.parametrize(("status", "code"), [("completed", 0), ("partial", 1), ("unsupported", 1)])
def test_outlook_scan_cli_is_redacted_json_without_bootstrap(monkeypatch, capsys, status, code):
    monkeypatch.setattr(main, "ensure_admin_and_relaunch_if_needed", unexpected)
    monkeypatch.setattr(main, "run_detection", unexpected)
    monkeypatch.setattr(main.scrub, "execute_plan", unexpected)
    monkeypatch.setattr(outlook_scan, "scan_outlook", lambda: {"status": status})
    assert main._main_impl(["diagnose", "--outlook-scan"]) == code
    assert json.loads(capsys.readouterr().out) == {"status": status}


def test_reset_defaults_to_preview(monkeypatch, capsys):
    monkeypatch.setattr(main, "ensure_admin_and_relaunch_if_needed", unexpected)
    monkeypatch.setattr(local_activation.subprocess, "run", unexpected)
    assert main._main_impl(["license", "--reset-local-activation", LICENSE_ID]) == 0
    assert "Preview only" in capsys.readouterr().out


@pytest.mark.parametrize(
    "arguments",
    [
        ["license", "--confirm-reset"],
        ["license", "--clean-vnext"],
        ["license", "--reset-local-activation", LICENSE_ID, "--all-users"],
        ["license", "--reset-local-activation", LICENSE_ID, "--dry-run", "--confirm-reset"],
        ["--dry-run", "license", "--reset-local-activation", LICENSE_ID, "--confirm-reset"],
    ],
)
def test_license_rejects_ambiguous_or_unimplemented_actions(monkeypatch, arguments):
    monkeypatch.setattr(main, "ensure_admin_and_relaunch_if_needed", unexpected)
    monkeypatch.setattr(local_activation.subprocess, "run", unexpected)
    with pytest.raises(SystemExit) as exc:
        main._main_impl(arguments)
    assert exc.value.code == 2


@pytest.mark.parametrize(("active", "result"), [(True, 2), (False, 0)])
def test_only_selected_license_reaches_microsoft_script(monkeypatch, active, result):
    monkeypatch.setattr(local_activation, "os", SimpleNamespace(name="nt"))
    monkeypatch.setattr(
        local_activation.ctypes,
        "windll",
        SimpleNamespace(shell32=SimpleNamespace(IsUserAnAdmin=lambda: 0)),
        raising=False,
    )
    paths = (
        Path("system/tasklist.exe"),
        Path("system/powershell.exe"),
        Path("office/vnextdiag.ps1"),
    )
    monkeypatch.setattr(local_activation, "_installed_tools", lambda: paths)
    calls = []

    def run(argv, **kwargs):
        calls.append(argv)
        if argv[0] == str(paths[0]):
            process = "WINWORD.EXE" if active else "notepad.exe"
            return SimpleNamespace(stdout=f'"{process}","1","Console","1","1024 K"\n')
        return SimpleNamespace(returncode=0)

    monkeypatch.setattr(local_activation.subprocess, "run", run)
    assert (
        main._main_impl(["license", "--reset-local-activation", LICENSE_ID, "--confirm-reset"])
        == result
    )
    assert len(calls) == (1 if active else 2)
    if not active:
        assert calls[-1] == [
            str(paths[1]),
            "-NoProfile",
            "-NonInteractive",
            "-File",
            str(paths[2]),
            "-action",
            "remove",
            "-LicenseId",
            LICENSE_ID,
        ]


def test_cleanup_only_has_own_confirmable_mode():
    args = main.build_arg_parser().parse_args(["remove", "--cleanup-only"])
    assert main._determine_mode(args) == "cleanup-only"
