# Office Janitor

[![CI](https://img.shields.io/github/actions/workflow/status/supermarsx/office-janitor/ci.yml?style=flat-square&label=CI)](https://github.com/supermarsx/office-janitor/actions/workflows/ci.yml)
[![Downloads](https://img.shields.io/github/downloads/supermarsx/office-janitor/total?style=flat-square)](https://github.com/supermarsx/office-janitor/releases)
[![Stars](https://img.shields.io/github/stars/supermarsx/office-janitor?style=flat-square)](https://github.com/supermarsx/office-janitor/stargazers)
[![License](https://img.shields.io/github/license/supermarsx/office-janitor?style=flat-square)](license.md)

Install Microsoft Office with the Office Deployment Tool, repair Click-to-Run, or preview and clean up supported MSI and Click-to-Run installations. Office Janitor runs on Windows as a CLI or an interactive terminal menu. It does not activate or license Office.

<img width="1017" height="902" alt="Office Janitor terminal output showing detection, preflight checks and scrub progress" src="https://github.com/user-attachments/assets/37748fbb-f3a6-446b-81ec-1c2780e7137b" />

This capture shows a scrub already in progress. Start with a dry run on your own machine. See the [screenshot gallery](https://supermarsx.github.io/office-janitor/screenshots/) for the mode picker, presets, repair menu, dry-run plan, and diagnostics.

> **26.22 download caution:** Avoid the interactive menu in this release. F10 can start the generic Run action even on a non-action screen, and live OffScrub can target all detected Office installations instead of just the selected ones. The fixes are on `main` and are not in the 26.22 downloads. Check the release tag before using an installer you previously downloaded.

[![Download portable EXE](https://img.shields.io/badge/Download-Portable%20EXE-006776?style=for-the-badge)](https://github.com/supermarsx/office-janitor/releases/latest/download/office-janitor.exe)
[![Download Setup EXE](https://img.shields.io/badge/Download-Setup%20EXE-006776?style=for-the-badge)](https://github.com/supermarsx/office-janitor/releases/latest/download/office-janitor-setup.exe)
[![Download MSI](https://img.shields.io/badge/Download-MSI-006776?style=for-the-badge)](https://github.com/supermarsx/office-janitor/releases/latest/download/office-janitor.msi)
[![Releases](https://img.shields.io/badge/View-all%20release%20files-364152?style=for-the-badge)](https://github.com/supermarsx/office-janitor/releases/latest)
[![Documentation](https://img.shields.io/badge/Read-the%20docs-364152?style=for-the-badge)](https://supermarsx.github.io/office-janitor/)
[![Build a command](https://img.shields.io/badge/Build-a%20command-346326?style=for-the-badge)](https://supermarsx.github.io/office-janitor/command-builder/)

## Quick start

Download `office-janitor.exe` and `checksums.sha256` from the same release. Compare `Get-FileHash .\office-janitor.exe -Algorithm SHA256` with the executable's entry in that file before running it.

~~~powershell
.\office-janitor.exe diagnose --plan report.json
.\office-janitor.exe remove --dry-run
~~~

Run the executable with no arguments for the interactive menu. Use an elevated terminal for operations that change the machine. Back up important user files separately before removal.

### PowerShell one-liner (portable, Windows x64)

Review the [installer script](https://github.com/supermarsx/office-janitor/blob/main/scripts/install-portable.ps1) before running it: `irm` downloads code and `iex` runs it. The script checks `office-janitor.exe` against `checksums.sha256` from the same GitHub release. It saves the executable under `%LOCALAPPDATA%\Programs\OfficeJanitor` without launching it or changing Office or PATH.

~~~powershell
irm https://raw.githubusercontent.com/supermarsx/office-janitor/main/scripts/install-portable.ps1 | iex
~~~

## When to use it

| Use case | Start here |
| --- | --- |
| Check what Office is installed before a migration | [Inventory and export a plan](https://supermarsx.github.io/office-janitor/examples/#inventory-before-a-migration) |
| Preview a repeatable Office LTSC deployment | [Choose an ODT preset and preview it](https://supermarsx.github.io/office-janitor/examples/#preview-an-office-deployment) |
| Troubleshoot an existing Click-to-Run installation | [Compare quick and full repair](https://supermarsx.github.io/office-janitor/repair-guide/) |
| Deal with an old or incomplete uninstallation | [Preview a scoped cleanup](https://supermarsx.github.io/office-janitor/remove/) before any live change |
| Choose between Office Janitor and Microsoft’s tools | [Compare Office tools](https://supermarsx.github.io/office-janitor/compare/) |

## Most-used commands

Here, `office-janitor` means the installed command. For the portable download, use `.\office-janitor.exe` instead.

| Command | What it does |
| --- | --- |
| `office-janitor` | Opens the interactive menu |
| `office-janitor diagnose --plan report.json` | Inventories Office and exports a plan |
| `office-janitor install --preset office2024-x64 --dry-run` | Previews the Office LTSC 2024 x64 deployment |
| `office-janitor repair --quick --dry-run` | Previews quick repair |
| `office-janitor remove --msi-only --dry-run` | Previews removal of MSI-based Office |
| `office-janitor --help` | Shows commands and options |

For repeatable work, use the [configuration builders](https://supermarsx.github.io/office-janitor/config/) to prepare a preview JSON file or ODT installation XML.

## More ways to install

[Scoop](https://supermarsx.github.io/office-janitor/getting-started/#scoop) · [WinGet (local manifest)](https://supermarsx.github.io/office-janitor/getting-started/#winget-local-manifest) · [Chocolatey (local package, where provided)](https://supermarsx.github.io/office-janitor/getting-started/#chocolatey-local-package-where-provided) · [Python package](https://supermarsx.github.io/office-janitor/getting-started/#python-package). The [release page](https://github.com/supermarsx/office-janitor/releases/latest) lists the installers that are actually available.

## Contribute and share

[Contributing](contributing.md) · [Code of conduct](code_of_conduct.md) · [Security](security.md) · [Report an issue](https://github.com/supermarsx/office-janitor/issues)

If Office Janitor helped, [star the repo](https://github.com/supermarsx/office-janitor/stargazers) or [share it with a friend](https://github.com/supermarsx/office-janitor).

## License

Office Janitor is released under the [MIT License](license.md). Microsoft Office and the Office Deployment Tool are subject to Microsoft’s terms.
