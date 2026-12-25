---
layout: manual
title: "Safety guide"
permalink: /safety/
searchable: true
---

# Safety guide

## Start with one target

1. Run `office-janitor diagnose` and identify the installed product. Use its exact Click-to-Run release ID or MSI product code. If you cannot identify it, stop rather than omitting the selector.
2. Back up your Outlook archives, templates, and other user files separately. Check that you can read the backups before proceeding.
3. Preview the intended removal. This example uses a Click-to-Run ID; substitute the ID from your inventory and use a new report filename.

```powershell
office-janitor remove --release-id O365ProPlusRetail --scrub-level minimal --dry-run --plan office-removal-preview.json
```

Check the product and proposed cleanup in the preview. If anything is unexpected, stop. A preview report is an output, not a saved operation or approval. A live run detects the targets again. If you proceed, repeat the same selector and cleanup options, and re-preview if the inventory, configuration, or options have changed. An unscoped live `remove` targets all detected Office installations.

## Backups and restore points are separate

- The CLI does **not** create a restore point by default for a normal removal. Use `--restore-point` to request one. Windows settings or policy can prevent creation. If your recovery plan depends on a restore point, create and verify one in Windows **before** starting removal.
- `--backup` controls where Office Janitor saves artifacts such as inventory, plans, and applicable registry backups. It does not back up Outlook data or other user files.
- Review keep options such as `--keep-outlook-data`, `--keep-templates`, `--keep-user-settings`, and `--keep-license` where applicable. Include the same options in the preview and live run. Keep options are not backups.

## Managed deployment

Run the same scoped preview on a representative test machine before deploying. Review the logs and recovery plan before using unattended flags such as `--yes` or `--quiet`. Use `--logdir` to choose a log directory and restrict access to logs and reports that identify a machine or user.

See [Remove Office](remove.md) for selectors and cleanup levels.
