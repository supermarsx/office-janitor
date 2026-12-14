---
layout: manual
title: "CLI, TUI and OffScrub"
permalink: /cli/
searchable: true
---

# CLI reference

Check `office-janitor --help` and `office-janitor <command> --help` for the options available in your build.

## CLI Reference

Office Janitor uses a subcommand-based interface. Run `office-janitor <command> --help` for command-specific options.

### Commands

| Command | Description |
|---------|-------------|
| `install` | Install Office via ODT with presets or custom configurations |
| `repair` | Repair Click-to-Run Office installations |
| `remove` | Remove and scrub Office installations |
| `diagnose` | Detection and planning only, no changes |
| `odt` | Generate ODT XML configurations |
| `offscrub` | Legacy OffScrub compatibility mode |
| `c2r` | Click-to-Run management operations |
| `license` | Office license management |
| `config` | Manage configuration files |
| (none) | Launch interactive menu |

### Global Options

Common options on the main command and supported subcommands. Check `--help` for the scope of each option.

| Flag | Description |
|------|-------------|
| `-n, --dry-run` | Simulate without changes |
| `-y, --yes` | Skip confirmations |
| `--config JSON` | Load options from file |
| `--logdir DIR` | Custom log directory |
| `--timeout SEC` | Per-step timeout |
| `-v, -vv, -vvv` | Increase verbosity |
| `--quiet` | Reduce output |
| `--no-color` | Disable colors |

### Install Command

Install Office using Office Deployment Tool:

```powershell
office-janitor install [OPTIONS]
```

| Flag | Description |
|------|-------------|
| `--preset NAME` | Use installation preset |
| `--product ID` | Add product (repeatable) |
| `--language CODE` | Add language (repeatable) |
| `--arch 32/64` | Architecture (default: 64) |
| `--channel CHANNEL` | Update channel |
| `--exclude-app APP` | Exclude app (repeatable) |
| `--shared-computer` | Enable shared licensing |
| `--goobler` | Full LTSC 2024 suite, no bloatware (pt-pt, en-us) |
| `--pupa` | ProPlus 2024 only, no bloatware (pt-pt, en-us) |
| `--list-presets` | List available presets |
| `--list-products` | List product IDs |
| `--list-channels` | List update channels |
| `--list-languages` | List language codes |

### Repair Command

Repair Click-to-Run Office installations:

```powershell
office-janitor repair [OPTIONS]
```

| Flag | Description |
|------|-------------|
| `--quick` | Quick local repair |
| `--full` | Full online repair from CDN |
| `--odt --preset NAME` | Use an OEM configuration preset |
| `--odt --repair-config XML` | Custom XML configuration |
| `--culture LANG` | Language for repair (default: en-us) |
| `--platform ARCH` | Architecture (x86/x64) |
| `--visible` | Show repair UI |
| `--timeout SEC` | Timeout (default: 3600) |

### Remove Command

Remove and scrub Office installations:

```powershell
office-janitor remove [OPTIONS]
```

| Flag | Description |
|------|-------------|
| `--target VER` | Target specific version (2003-2024, 365) |
| `--msi-only` | Remove only MSI-based Office |
| `--c2r-only` | Remove only Click-to-Run Office |
| `--product-code GUID` | Remove specific MSI product |
| `--release-id ID` | Remove specific C2R release |
| `--scrub-level LEVEL` | minimal/standard/aggressive/nuclear |
| `--passes N` | Uninstall passes |
| `--backup DIR` | Backup registry/files |
| `--cleanup-only` | Skip uninstall, clean residue only |
| `--registry-only` | Only registry cleanup |
| `--skip-uninstall` | Skip uninstall phase |
| `--skip-processes` | Don't terminate Office processes |
| `--skip-services` | Don't stop Office services |
| `--skip-tasks` | Don't remove scheduled tasks |
| `--skip-registry` | Don't clean registry |
| `--skip-filesystem` | Don't clean files |

### Diagnose Command

Detection and planning without changes:

```powershell
office-janitor diagnose [OPTIONS]
```

| Flag | Description |
|------|-------------|
| `--plan FILE` | Export plan to JSON |
| `--json` | JSON output to stdout |

#### Classic Outlook configuration scan

```powershell
office-janitor diagnose --outlook-scan > outlook-report.json
```

Run it while signed in as the affected Windows user. It doesn't request elevation,
open Outlook, test the network, or modify Office. The JSON reports Outlook registration,
Click-to-Run build and architecture, profile counts and default-profile consistency,
Autodiscover exclusions, and COM add-in registration counts. It omits account and
profile names, credentials, data-file paths, and mailbox contents. Exit 0 means the
local checks completed, not that Outlook is healthy. Partial or unsupported scans
return nonzero and explain why.

For Microsoft's full classic Outlook scan, including mailbox configuration and
Microsoft's own rules, use [Outlook Scan in Get Help](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365/admin/miscellaneous/get-help-outlook-scan).
That's not reproduced by this local scan. Neither scan targets new Outlook.

### ODT Command

Generate ODT XML configurations:

```powershell
office-janitor odt [OPTIONS]
```

| Flag | Description |
|------|-------------|
| `--download DIR` | Download Office source files |
| `--removal` | Generate removal XML |
| `--remove-msi` | Include RemoveMSI element |
| `--output FILE` | Output XML path |
| `--preset NAME` | Use preset configuration |
| `--product ID` | Add product (repeatable) |
| `--language CODE` | Add language (repeatable) |

### License Command

#### Reset one local Microsoft 365 activation

From the affected user's **non-elevated** Windows session, look up the product's
`EWW_` license ID with [Microsoft's installed vnextdiag.ps1](https://learn.microsoft.com/en-us/microsoft-365-apps/licensing-activation/vnextdiag).
Its list output can contain an email address and tenant ID; don't post it unredacted.
Save your work and close Office first. Use the first command to preview and add
`--confirm-reset` only when you want the change:

```powershell
office-janitor license --reset-local-activation LICENSE_ID
office-janitor license --reset-local-activation LICENSE_ID --confirm-reset
```

This asks Microsoft’s installed tool to clear the selected work/school user activation
so Office can reactivate. It does not remove Office, profiles, mail files, other users'
activations, device join state, or volume keys. Sign in again and verify activation in
Office afterward. This is not the broader [Microsoft enterprise activation reset](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365-apps/activation/reset-activation-state).

### C2R Command

Click-to-Run management:

```powershell
office-janitor c2r [OPTIONS]
```

| Flag | Description |
|------|-------------|
| `--remove` | Remove all C2R products |
| `--repair` | Repair C2R installation |

### User Data Options

Available with `remove` command:

| Flag | Description |
|------|-------------|
| `--keep-templates` | Preserve templates |
| `--keep-user-settings` | Preserve settings |
| `--keep-outlook-data` | Preserve Outlook data |
| `--keep-license` | Preserve license data during removal |
| `--delete-user-settings` | Remove settings |
| `--clean-shortcuts` | Remove shortcuts |

### Cleanup Options

Available with `remove` command:

| Flag | Description |
|------|-------------|
| `--clean-msocache` | Clean MSOCache files |
| `--clean-appx` | Remove AppX/MSIX packages |
| `--clean-wi-metadata` | Clean Windows Installer metadata |
| `--clean-addin-registry` | Clean add-in registry |
| `--clean-com-registry` | Clean COM registry |
| `--clean-shell-extensions` | Clean shell extensions |

### Legacy Flags

For backward compatibility, some legacy flags are still supported:

| Legacy Flag | New Syntax |
|-------------|------------|
| `--auto-all` | `remove` |
| `--repair quick` | `repair --quick` |
| `--odt-install` | `install` |
| `--diagnose` | `diagnose` |

---

## TUI (Text User Interface)

Launch the interactive terminal UI:

```powershell
office-janitor
```

The TUI provides:
- Live progress display with spinner
- Real-time event log
- Detection/planning/execution phases
- Key bindings for control

Auto-selects TUI when terminal supports ANSI sequences. Disable colors with `--no-color`.

---

## OffScrub Compatibility

Legacy OffScrub VBS switches are mapped to native behaviors. See `docs/CLI_COMPATIBILITY.md` for the full matrix.

```powershell
# OffScrub-style flags
office-janitor offscrub --all          # Remove all
office-janitor offscrub --quiet        # Reduce output
office-janitor offscrub --test-rerun   # Double-pass
```

---

See [CLI compatibility notes](CLI_COMPATIBILITY.md).
