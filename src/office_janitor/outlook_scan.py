"""Read-only, local Windows configuration diagnostics for classic Outlook."""

from __future__ import annotations

import re
import sys
from typing import Any

from . import registry_tools

_OFFICE = r"Software\Microsoft\Office"
_POLICY = r"Software\Policies\Microsoft\Office"
_APP_PATH = r"Software\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"
_LEGACY_PROFILE = r"Software\Microsoft\Windows NT\CurrentVersion\Windows Messaging Subsystem"
_AUTODISCOVER_VALUES = (
    "ExcludeScpLookup",
    "ExcludeHttpsRootDomain",
    "ExcludeHttpsAutoDiscoverDomain",
    "ExcludeHttpRedirect",
    "ExcludeSrvRecord",
    "ExcludeLastKnownGoodURL",
    "ExcludeExplicitO365Endpoint",
)
_LIMIT = 256
_NO_MORE_ITEMS = 259
_UNAVAILABLE = (
    "new Outlook configuration",
    "mailbox, calendar and data-file contents",
    "live Autodiscover, authentication and connectivity",
    "Microsoft Get Help's rule set",
)


class _Registry:
    """Open fixed registry paths for read only; distinguish missing from unreadable."""

    def __init__(self) -> None:
        self.api = registry_tools.winreg
        self.failures = 0

    def _open(self, hive: int, path: str, view: int) -> Any:
        return self.api.OpenKey(hive, path, 0, self.api.KEY_READ | view)

    def exists(self, hive: int, path: str, view: int = 0) -> bool:
        try:
            with self._open(hive, path, view):
                return True
        except FileNotFoundError:
            return False
        except OSError:
            self.failures += 1
            return False

    def values(self, hive: int, path: str, names: tuple[str, ...], view: int = 0) -> dict[str, Any]:
        values: dict[str, Any] = {}
        try:
            with self._open(hive, path, view) as key:
                for name in names:
                    try:
                        value, _ = self.api.QueryValueEx(key, name)
                        values[name] = value
                    except FileNotFoundError:
                        continue
                    except OSError:
                        self.failures += 1
        except FileNotFoundError:
            pass
        except OSError:
            self.failures += 1
        return values

    def subkeys(self, hive: int, path: str, view: int = 0) -> list[str]:
        names: list[str] = []
        try:
            with self._open(hive, path, view) as key:
                for index in range(_LIMIT + 1):
                    try:
                        name = self.api.EnumKey(key, index)
                    except OSError as exc:
                        if getattr(exc, "winerror", None) != _NO_MORE_ITEMS:
                            self.failures += 1
                        break
                    if index == _LIMIT:
                        self.failures += 1
                        break
                    names.append(name)
        except FileNotFoundError:
            pass
        except OSError:
            self.failures += 1
        return names


def _binary_flag(value: object) -> bool | None:
    return bool(value) if type(value) is int and value in (0, 1) else None


def _profiles(registry: _Registry, hive: int, base: str) -> dict[str, object]:
    failures = registry.failures
    names = {name.casefold() for name in registry.subkeys(hive, base + r"\Profiles")}
    default = registry.values(hive, base, ("DefaultProfile",)).get("DefaultProfile")
    return {
        "count": len(names),
        "default": (
            "unknown"
            if registry.failures != failures
            else (
                "listed"
                if isinstance(default, str) and default.casefold() in names
                else "not listed" if isinstance(default, str) and default else "not configured"
            )
        ),
    }


def _addins(registry: _Registry, hive: int, view: int) -> dict[str, Any]:
    base = _OFFICE + r"\Outlook\Addins"
    names = registry.subkeys(hive, base, view)
    startup = 0
    unknown = 0
    for name in names:
        behavior = registry.values(hive, base + "\\" + name, ("LoadBehavior",), view)
        value = behavior.get("LoadBehavior")
        if type(value) is int and value >= 0:
            startup += bool(value & 2)
        else:
            unknown += 1
    return {"registrations": len(names), "startup_flag": startup, "unknown": unknown}


def scan_outlook() -> dict[str, Any]:
    """Collect a redacted report. No Outlook launch, network requests or writes."""
    report: dict[str, Any] = {
        "schema_version": 1,
        "scope": "Current Windows user and local machine; classic Outlook",
        "status": "unsupported",
        "unavailable_checks": list(_UNAVAILABLE),
        "findings": [],
    }
    if sys.platform != "win32":
        report["findings"].append("Outlook configuration scanning requires Windows.")
        return report

    registry = _Registry()
    hkcu = registry.api.HKEY_CURRENT_USER
    hklm = registry.api.HKEY_LOCAL_MACHINE
    machine_views = {
        "32-bit": registry.api.KEY_WOW64_32KEY,
        "64-bit": registry.api.KEY_WOW64_64KEY,
    }

    report["classic_registration"] = {
        "current_user": registry.exists(hkcu, _APP_PATH),
        **{view: registry.exists(hklm, _APP_PATH, mask) for view, mask in machine_views.items()},
    }

    click_to_run = registry.values(
        hklm,
        _OFFICE + r"\ClickToRun\Configuration",
        ("VersionToReport", "Platform", "SharedComputerLicensing"),
        registry.api.KEY_WOW64_64KEY,
    )
    version = click_to_run.get("VersionToReport")
    platform = click_to_run.get("Platform")
    shared = click_to_run.get("SharedComputerLicensing")
    report["office_click_to_run"] = {
        "version": (
            version
            if isinstance(version, str) and re.fullmatch(r"\d{1,5}(?:\.\d{1,6}){3}", version)
            else None
        ),
        "architecture": (
            platform if isinstance(platform, str) and platform in {"x86", "x64", "arm64"} else None
        ),
        "shared_computer_licensing": (
            shared == "1"
            if isinstance(shared, str) and shared in {"0", "1"}
            else _binary_flag(shared)
        ),
    }

    report["profiles"] = {}
    report["autodiscover"] = {}
    for version_branch in ("16.0", "15.0", "14.0", "12.0"):
        key = _OFFICE + "\\" + version_branch + r"\Outlook"
        policy_key = _POLICY + "\\" + version_branch + r"\Outlook"
        if version_branch in {"16.0", "15.0"}:
            report["profiles"][version_branch] = _profiles(registry, hkcu, key)
        settings = {}
        for label, base in (("user", key), ("policy", policy_key)):
            values = registry.values(hkcu, base + r"\AutoDiscover", _AUTODISCOVER_VALUES)
            settings[label] = {name: _binary_flag(value) for name, value in values.items()}
        if settings["user"] or settings["policy"]:
            report["autodiscover"][version_branch] = settings
    report["profiles"]["legacy"] = _profiles(registry, hkcu, _LEGACY_PROFILE)

    report["addins"] = {
        "current_user": _addins(registry, hkcu, 0),
        **{view: _addins(registry, hklm, mask) for view, mask in machine_views.items()},
    }

    build = sys.getwindowsversion().build if hasattr(sys, "getwindowsversion") else None
    report["windows_build"] = build
    report["registry_read_failures"] = registry.failures
    report["status"] = "partial" if registry.failures else "completed"
    findings = report["findings"]
    if registry.failures:
        findings.append("Some registry checks were unavailable or reached the enumeration limit.")
    else:
        if not any(report["classic_registration"].values()):
            findings.append(
                "No classic Outlook App Paths registration found; Outlook could still be installed."
            )
        if not any(profile["count"] for profile in report["profiles"].values()):
            findings.append("No classic Outlook profiles found for the current Windows user.")
    if any(profile["default"] == "not listed" for profile in report["profiles"].values()):
        findings.append("A configured default profile was not listed in its registry location.")
    if any(
        flag is True
        for settings in report["autodiscover"].values()
        for source in settings.values()
        for flag in source.values()
    ):
        findings.append("Autodiscover exclusions are configured; they may be intentional policy.")
    return report
