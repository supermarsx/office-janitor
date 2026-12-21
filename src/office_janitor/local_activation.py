"""! @brief Explicit, current-user Microsoft 365 activation reset."""

from __future__ import annotations

import csv
import ctypes
import os
import re
import subprocess
import sys
from pathlib import Path

# Only the work/school user subscription ID documented for this operation.
_LICENSE_ID = re.compile(r"EWW_[A-Za-z0-9][A-Za-z0-9_-]{1,149}", re.IGNORECASE | re.ASCII)
_OFFICE_APPS = {
    "excel.exe",
    "msaccess.exe",
    "mspub.exe",
    "onenote.exe",
    "outlook.exe",
    "powerpnt.exe",
    "visio.exe",
    "winproj.exe",
    "winword.exe",
}


def _installed_tools() -> tuple[Path, Path, Path]:
    """Resolve Windows and Office tools without using PATH or per-user overrides."""
    import winreg

    buffer = ctypes.create_unicode_buffer(32768)
    length = ctypes.windll.kernel32.GetSystemDirectoryW(buffer, len(buffer))
    if not 0 < length < len(buffer):
        raise OSError("Unable to identify the Windows system directory")
    system_dir = Path(buffer.value)
    scripts: list[Path] = []
    for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
        try:
            with winreg.OpenKey(
                winreg.HKEY_LOCAL_MACHINE,
                r"SOFTWARE\Microsoft\Windows\CurrentVersion",
                0,
                winreg.KEY_READ | view,
            ) as key:
                program_files, kind = winreg.QueryValueEx(key, "ProgramFilesDir")
        except OSError:
            continue
        if kind != winreg.REG_SZ or not isinstance(program_files, str):
            continue
        root = Path(program_files)
        if not root.is_absolute() or root.drive.startswith("\\"):
            continue
        for parts in (("root", "Office16"), ("Office16",)):
            script = root.joinpath("Microsoft Office", *parts, "vnextdiag.ps1")
            if script.is_file() and script.resolve().is_relative_to(root.resolve()):
                scripts.append(script.resolve())
    unique_scripts = set(scripts)
    if len(unique_scripts) != 1:
        raise OSError("Expected exactly one installed Microsoft vnextdiag.ps1")
    return (
        system_dir / "tasklist.exe",
        system_dir / "WindowsPowerShell" / "v1.0" / "powershell.exe",
        unique_scripts.pop(),
    )


def _running_office(tasklist: Path) -> bool:
    result = subprocess.run(
        [str(tasklist), "/FO", "CSV", "/NH"],
        capture_output=True,
        text=True,
        errors="replace",
        timeout=15,
        check=True,
    )
    rows = list(csv.reader(result.stdout.splitlines(), strict=True))
    if not rows or any(len(row) != 5 or not row[1].isdigit() for row in rows):
        raise OSError("Unable to verify that Office is closed")
    return any(row[0].lower() in _OFFICE_APPS for row in rows)


def is_supported_license_id(license_id: str) -> bool:
    """Return whether the ID has the documented work/school license format."""
    return _LICENSE_ID.fullmatch(license_id) is not None


def reset_local_activation(license_id: str, *, apply: bool) -> int:
    """! @brief Preview or request reset of one current-user work/school license."""
    if not is_supported_license_id(license_id):
        print(
            "Provide the EWW_ license ID from Microsoft's vnextdiag.ps1 -action list.",
            file=sys.stderr,
        )
        return 2
    if not apply:
        print(
            "Preview only: would request reactivation of one current-user Microsoft 365 "
            "work/school license. Close Office and use --confirm-reset to proceed."
        )
        return 0
    if os.name != "nt":
        print("Activation reset requires Windows.", file=sys.stderr)
        return 2
    try:
        # Keep the affected user's identity, never request elevation or use the broad scrub.
        if ctypes.windll.shell32.IsUserAnAdmin():
            print("Run this from the affected user's non-elevated session.", file=sys.stderr)
            return 2
        tasklist, powershell, script = _installed_tools()
        if _running_office(tasklist):
            print(
                "Save your work and close all Office applications before resetting.",
                file=sys.stderr,
            )
            return 2
        # The installed Microsoft script performs the supported product-scoped removal.
        # Do not log its output or change PowerShell execution policy.
        result = subprocess.run(
            [
                str(powershell),
                "-NoProfile",
                "-NonInteractive",
                "-File",
                str(script),
                "-action",
                "remove",
                "-LicenseId",
                license_id,
            ],
            cwd=script.parent,
            capture_output=True,
            timeout=60,
            check=False,
        )
        if result.returncode:
            print("The Microsoft activation reset tool returned an error.", file=sys.stderr)
            return 1
    except (OSError, ValueError, csv.Error, subprocess.SubprocessError):
        print("Activation reset could not be completed. See the licensing guide.", file=sys.stderr)
        return 1
    print("Microsoft's reset command finished. Reopen Office, sign in, and verify activation.")
    return 0
