---
layout: manual
title: Task examples
permalink: /examples/
searchable: true
---

# Task examples

These are commands for a Windows PowerShell session. If you have the portable download and are in its directory, substitute `.\office-janitor.exe` for `office-janitor`. The examples below don't install, repair or remove Office; exported reports and plans are written locally.

## Inventory before a migration

~~~powershell
office-janitor diagnose --plan report.json
~~~

Review the inventory for side-by-side installations, Visio or Project before deciding what to migrate. Store the report locally and redact it before sharing.

## Preview an Office deployment

~~~powershell
office-janitor install --list-presets
office-janitor install --preset office2024-x64 --dry-run
~~~

For a rollout, first check architecture, licensing, language and the target Office channel. See [ODT presets and XML](install.md).

## Preview a repair

~~~powershell
office-janitor repair --quick --dry-run
office-janitor repair --full --dry-run
~~~

Quick repair and full online repair serve different purposes. See the [repair guide](repair-guide.md) before choosing one.

## Preview a scoped cleanup

~~~powershell
office-janitor remove --msi-only --dry-run --plan msi-plan.json
office-janitor remove --c2r-only --dry-run --plan c2r-plan.json
~~~

Use only the preview that matches the installation type. Check the planned scope, back up separately and follow the [safety guide](safety.md) before any live action.

[Build a preview command](command-builder.md) · [Compare removal tools](compare.md)
