---
layout: manual
title: Compare removal tools
permalink: /compare/
searchable: true
---

# Compare Office removal tools

Choose the least invasive option that fits the problem. A normal uninstall or repair is usually the first step; a scrub is for leftovers or an installation that will not uninstall cleanly.

| Tool | Best fit | Scope and trade-offs |
| --- | --- | --- |
| **Windows Installed apps / Control Panel** | A normal Office installation that uninstalls cleanly | Microsoft's normal route for supported installations. No Office Janitor plan or cleanup controls. [Microsoft uninstall instructions][uninstall] |
| **Microsoft Get Help uninstall troubleshooter** | Guided removal of a supported Office release when the normal uninstall fails | Official Microsoft support workflow. Microsoft's guide lists Microsoft 365 and Office 2016, 2019 and 2021, and currently excludes Office 2024 from this troubleshooter. [Microsoft uninstall instructions][uninstall] |
| **Office Deployment Tool (ODT)** | Repeatable Click-to-Run removal or enterprise deployment with an XML configuration | `Remove` controls Click-to-Run product removal. `RemoveMSI` handles supported older MSI installations during deployment; it is not a general-purpose Office residue scrub. [Configuration reference][odt] · [MSI migration][msi] |
| **Legacy Microsoft OffScrub scripts** | Maintaining an existing procedure written for a specific legacy OffScrub variant | Those scripts and modes depend on the target Office generation. Office Janitor offers its own compatibility entry point and does not promise identical behavior or exit codes for every version. [Office Janitor compatibility notes](CLI_COMPATIBILITY.md) · [historical gap analysis](SCRUBBER_GAP_ANALYSIS.md) |
| **Office Janitor** | Inspect first, preview scoped MSI or Click-to-Run cleanup, or automate repair and ODT deployment | Independent Windows utility with a CLI, interactive menu, diagnostics and configurable cleanup. It is not a Microsoft support tool. Dry runs and backups are not a guarantee of reversibility. [Safety guide](safety.md) · [Removal guide](remove.md) |

## Where to start

- **Routine removal:** start with Windows’ normal uninstall.
- **A broken uninstall on a supported release:** try Microsoft’s troubleshooter first if you need Microsoft support.
- **A repeatable managed deployment:** use ODT, directly or through Office Janitor’s [ODT guide](install.md).
- **Leftover installations or an old scripted workflow:** check the [examples](examples.md) and build a [preview command](command-builder.md) before applying changes.

[uninstall]: https://support.microsoft.com/en-us/office/lifecycle/officeinstall/uninstall-microsoft-365-or-office-from-a-pc
[odt]: https://learn.microsoft.com/en-us/microsoft-365-apps/deploy/office-deployment-tool-configuration-options
[msi]: https://learn.microsoft.com/en-us/deployoffice/upgrade-from-msi-version
