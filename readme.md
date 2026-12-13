# Office Janitor

[![CI](https://img.shields.io/github/actions/workflow/status/supermarsx/office-janitor/ci.yml?style=flat-square&label=CI)](https://github.com/supermarsx/office-janitor/actions/workflows/ci.yml)
[![Downloads](https://img.shields.io/github/downloads/supermarsx/office-janitor/total?style=flat-square)](https://github.com/supermarsx/office-janitor/releases)
[![Stars](https://img.shields.io/github/stars/supermarsx/office-janitor?style=flat-square)](https://github.com/supermarsx/office-janitor/stargazers)
[![License](https://img.shields.io/github/license/supermarsx/office-janitor?style=flat-square)](license.md)

Install Microsoft Office with the Office Deployment Tool, repair Click-to-Run, or remove supported MSI and Click-to-Run installations from Windows. Office Janitor offers a command line and an interactive terminal menu.

[![Download](https://img.shields.io/badge/Download-GitHub%20Releases-006776?style=for-the-badge)](https://github.com/supermarsx/office-janitor/releases/latest)
[![Documentation](https://img.shields.io/badge/Read-the%20docs-364152?style=for-the-badge)](https://supermarsx.github.io/office-janitor/)

## Quick start

Download `office-janitor.exe` and `checksums.sha256` from the same release. Compare the output of `Get-FileHash .\office-janitor.exe -Algorithm SHA256` with the executable's entry in that file before running it.

~~~powershell
.\office-janitor.exe --help
.\office-janitor.exe diagnose --plan report.json
.\office-janitor.exe remove --dry-run
~~~

Run the executable with no arguments for the interactive menu. Preview before removing Office and keep a separate backup of important user files. Use an elevated terminal for operations that change the machine.

<details>
<summary>See Office Janitor in a Windows terminal</summary>

<img width="1017" height="902" alt="Office Janitor terminal output showing detection, preflight checks and scrub progress" src="https://github.com/user-attachments/assets/37748fbb-f3a6-446b-81ec-1c2780e7137b" />

</details>

## Help

[Documentation](https://supermarsx.github.io/office-janitor/) · [Browse Markdown](docs/index.md) · [Report an issue](https://github.com/supermarsx/office-janitor/issues) · [License](license.md)
