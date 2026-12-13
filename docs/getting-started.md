---
layout: manual
title: "Get started"
permalink: /getting-started/
searchable: true
---

# Get started

## Windows executable

1. Download `office-janitor.exe` and `checksums.sha256` from the [latest GitHub release](https://github.com/supermarsx/office-janitor/releases/latest).
2. In PowerShell, run `Get-FileHash .\office-janitor.exe -Algorithm SHA256` and compare the result with the executable's entry in `checksums.sha256` from that release.
3. Open an elevated PowerShell session for changes such as installs, repairs and removals.

~~~powershell
.\office-janitor.exe --help
.\office-janitor.exe diagnose --plan report.json
.\office-janitor.exe remove --dry-run
~~~

Run `.\office-janitor.exe` with no arguments for the interactive menu. The rest of the guide uses `office-janitor`; substitute `.\office-janitor.exe` when running the downloaded file from its own directory.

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
