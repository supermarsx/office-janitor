---
layout: manual
title: "Get started"
permalink: /getting-started/
searchable: true
---

# Get started

<div class="oj-download-actions" role="group" aria-label="Windows x64 downloads">
  <a href="https://github.com/supermarsx/office-janitor/releases/latest/download/office-janitor.exe">Portable EXE</a>
  <a href="https://github.com/supermarsx/office-janitor/releases/latest/download/office-janitor-setup.exe">Setup EXE</a>
  <a href="https://github.com/supermarsx/office-janitor/releases/latest/download/office-janitor.msi">MSI</a>
</div>

Download the [SHA-256 checksum file](https://github.com/supermarsx/office-janitor/releases/latest/download/checksums.sha256) from the same release and compare the hash before running a download.

## Windows executable

1. Download `office-janitor.exe` and `checksums.sha256` from the [latest GitHub release](https://github.com/supermarsx/office-janitor/releases/latest).
2. In PowerShell, run `Get-FileHash .\office-janitor.exe -Algorithm SHA256` and compare the result with the executable's entry in `checksums.sha256` from that release.
3. Open an elevated PowerShell session for changes such as installs, repairs and removals.

~~~powershell
.\office-janitor.exe --help
.\office-janitor.exe diagnose --plan report.json
.\office-janitor.exe remove --dry-run
~~~

Use **Office Janitor 26.23 or later** before opening the interactive menu. Run `.\office-janitor.exe` with no arguments to open it. The rest of the guide uses `office-janitor`; substitute `.\office-janitor.exe` when running the downloaded file from its own directory.

## PowerShell one-liner (portable, Windows x64)

Review the [installer script](https://github.com/supermarsx/office-janitor/blob/main/scripts/install-portable.ps1) before running it: `irm` downloads code and `iex` runs it. The script checks `office-janitor.exe` against `checksums.sha256` from the same GitHub release. It saves the executable under `%LOCALAPPDATA%\Programs\OfficeJanitor` without launching it or changing Office or PATH.

~~~powershell
irm https://raw.githubusercontent.com/supermarsx/office-janitor/main/scripts/install-portable.ps1 | iex
~~~

## Setup executable and MSI

Use the **Setup EXE** for a guided install, or the **MSI** for Windows Installer deployment. Both install Office Janitor, not Microsoft Office. The **Portable EXE** is for running without an installer. Older releases may only have the portable executable.

## Scoop

Install from this repository's [Scoop bucket](https://github.com/supermarsx/office-janitor/tree/main/bucket):

~~~powershell
scoop bucket add office-janitor https://github.com/supermarsx/office-janitor
scoop install office-janitor/office-janitor
~~~

For a newer published manifest, use `scoop update office-janitor`. Run operations requiring Office changes from an elevated session.

## WinGet (local manifest)

The project ID is `supermarsx.office-janitor`. Use the versioned or `latest` directory in the project's [WinGet manifests](https://github.com/supermarsx/office-janitor/tree/main/winget/supermarsx.office-janitor). These are repository manifests, not confirmation of a listing in WinGet's public source.

From a trusted checkout, enable [local manifests](https://learn.microsoft.com/en-us/windows/package-manager/winget/install#local-install) in an elevated PowerShell session if your policy allows it. Then install from the directory containing all manifest files.

~~~powershell
winget settings --enable LocalManifestFiles
winget install --manifest ".\winget\supermarsx.office-janitor\latest"
~~~

To update a local installation, review and install the new version's manifest. Local-file installation does not add a WinGet source or enable automatic discovery.

## Chocolatey (local package, where provided)

If the release includes `office-janitor.<version>.nupkg`, compare its hash with that release's checksum file and save it to a folder containing just the package version you intend to use. From an elevated PowerShell session:

~~~powershell
choco install office-janitor --source "C:\Packages\OfficeJanitor"
~~~

This uses a local package, not the public Chocolatey repository. If the release does not provide a package, use the portable executable or Scoop.

## Python package

If you use Python 3.9 or newer, a separate virtual environment keeps the package isolated:

~~~powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install office-janitor
.\.venv\Scripts\office-janitor.exe --help
~~~

See the [Python package on PyPI](https://pypi.org/project/office-janitor/) and [build from source](development.md). Windows and Microsoft Office's own system, service, and licensing requirements still apply.

## Choose a workflow

- [Install using ODT](install.md)
- [Repair Click-to-Run Office](repair-guide.md)
- [Preview or remove Office](remove.md)
- [Review safety guidance](safety.md)
