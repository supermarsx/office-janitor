"""Fixtures for classic Outlook's offline configuration report."""

from __future__ import annotations

import json
import unittest
from unittest.mock import patch

from office_janitor import outlook_scan


class _Key:
    def __init__(self, path: str) -> None:
        self.path = path

    def __enter__(self) -> _Key:
        return self

    def __exit__(self, *exc: object) -> None:
        pass


class _Registry:
    HKEY_CURRENT_USER = 1
    HKEY_LOCAL_MACHINE = 2
    KEY_READ = 0x20019
    KEY_WOW64_32KEY = 0x200
    KEY_WOW64_64KEY = 0x100

    def __init__(self) -> None:
        office = r"Software\Microsoft\Office"
        base = office + r"\16.0\Outlook"
        policy = r"Software\Policies\Microsoft\Office\16.0\Outlook"
        self.keys = {
            base + r"\Profiles": ["sensitive-profile@example.test"],
            office + r"\Outlook\Addins": ["sensitive-addon"],
        }
        self.values = {
            base: {"DefaultProfile": "Sensitive-Profile@example.test"},
            office + r"\Outlook\Addins\sensitive-addon": {"LoadBehavior": 3},
            base + r"\AutoDiscover": {"ExcludeScpLookup": 1},
            policy + r"\AutoDiscover": {"ExcludeScpLookup": 0},
            office
            + r"\ClickToRun\Configuration": {
                "VersionToReport": "16.0.17328.20184",
                "Platform": "x64",
                "SharedComputerLicensing": "1",
            },
            r"Software\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE": {
                "": r"C:\Users\sensitive-path\Outlook.exe",
            },
        }
        self.denied: set[str] = set()
        self.requests: list[tuple[int, str, int]] = []
        self.queries: list[str] = []

    def OpenKey(self, hive: int, path: str, reserved: int, access: int) -> _Key:
        self.requests.append((hive, path, access))
        if path in self.denied:
            raise PermissionError("sensitive exception")
        if path not in self.keys and path not in self.values:
            raise FileNotFoundError(path)
        return _Key(path)

    def EnumKey(self, key: _Key, index: int) -> str:
        names = self.keys.get(key.path, [])
        if index < len(names):
            return names[index]
        error = OSError("no more items")
        error.winerror = 259
        raise error

    def QueryValueEx(self, key: _Key, name: str) -> tuple[object, int]:
        self.queries.append(name)
        try:
            return self.values[key.path][name], 0
        except KeyError:
            raise FileNotFoundError(name) from None


class OutlookScanTests(unittest.TestCase):
    def setUp(self) -> None:
        self.registry = _Registry()

    def scan(self) -> dict[str, object]:
        with patch.object(outlook_scan.sys, "platform", "win32"):
            with patch.object(outlook_scan.registry_tools, "winreg", self.registry):
                return outlook_scan.scan_outlook()

    def test_reads_fixed_configuration_without_emitting_identifiers(self) -> None:
        report = self.scan()
        self.assertEqual(report["status"], "completed")
        self.assertEqual(report["profiles"]["16.0"], {"count": 1, "default": "listed"})
        self.assertEqual(report["addins"]["current_user"]["startup_flag"], 1)
        self.assertEqual(report["office_click_to_run"]["version"], "16.0.17328.20184")
        self.assertIs(report["office_click_to_run"]["shared_computer_licensing"], True)
        settings = report["autodiscover"]["16.0"]
        self.assertIs(settings["user"]["ExcludeScpLookup"], True)
        self.assertIs(settings["policy"]["ExcludeScpLookup"], False)
        self.assertNotIn("sensitive", json.dumps(report).casefold())
        self.assertNotIn("", self.registry.queries)
        self.assertTrue(
            all(mask & ~0x300 == self.registry.KEY_READ for _, _, mask in self.registry.requests)
        )

    def test_missing_default_is_not_confused_with_access_denied(self) -> None:
        base = r"Software\Microsoft\Office\16.0\Outlook"
        self.registry.values[base]["DefaultProfile"] = "missing"
        self.assertEqual(self.scan()["profiles"]["16.0"]["default"], "not listed")
        self.registry.denied.add(base + r"\Profiles")
        report = self.scan()
        self.assertEqual(report["status"], "partial")
        self.assertEqual(report["profiles"]["16.0"]["default"], "unknown")
        self.assertNotIn("sensitive exception", json.dumps(report))

    def test_bound_and_report_partial_instead_of_silent_truncation(self) -> None:
        key = r"Software\Microsoft\Office\16.0\Outlook\Profiles"
        self.registry.keys[key] = [str(i) for i in range(257)]
        report = self.scan()
        self.assertEqual(report["status"], "partial")
        self.assertEqual(report["profiles"]["16.0"], {"count": 256, "default": "unknown"})

    def test_non_windows_reports_unsupported(self) -> None:
        with patch.object(outlook_scan.sys, "platform", "linux"):
            self.assertEqual(outlook_scan.scan_outlook()["status"], "unsupported")
