---
layout: manual
title: "Repair Office"
permalink: /repair-guide/
searchable: true
---

# Repair Click-to-Run Office

## Office Repair

Repair Click-to-Run Office installations without reinstalling.

### Quick Repair

Fast local repair using cached installation files:

```powershell
# Quick repair (runs silently)
office-janitor repair --quick

# Show repair UI
office-janitor repair --quick --visible

# Preview without executing
office-janitor repair --quick --dry-run
```

Quick repair:
- Uses locally cached files (fast, no download)
- Fixes corrupted files and settings
- Preserves user data and customizations
- Completes in 5-15 minutes

### Full Online Repair

Complete repair that re-downloads Office from CDN:

```powershell
# Full online repair
office-janitor repair --full

# With visible progress UI
office-janitor repair --full --visible

# Specify architecture
office-janitor repair --full --platform x64
```

Full repair:
- Downloads fresh files from Microsoft CDN
- Repairs more severe corruption
- Takes 30-60+ minutes depending on connection
- Requires internet connectivity

### OEM Configurations

Use bundled configuration presets for repair/reconfiguration:

```powershell
# List available OEM presets
office-janitor repair --help

# Quick repair preset
office-janitor repair --odt --preset quick-repair

# Full repair preset  
office-janitor repair --odt --preset full-repair

# Repair specific products
office-janitor repair --odt --preset proplus-x64
office-janitor repair --odt --preset business-x64
office-janitor repair --odt --preset office2024-x64

# Remove all C2R products
office-janitor c2r --remove

# Quick aliases
office-janitor repair --quick
office-janitor repair --full
```

Available OEM presets:
- `full-removal` - Remove all C2R Office products
- `quick-repair` - Quick local repair
- `full-repair` - Full online repair
- `proplus-x64` / `proplus-x86` - Repair Office 365 ProPlus
- `proplus-visio-project` - Repair full suite
- `business-x64` - Repair Microsoft 365 Business
- `office2019-x64` - Repair Office 2019
- `office2021-x64` - Repair Office 2021
- `office2024-x64` - Repair Office 2024
- `multilang` - Multi-language configuration
- `shared-computer` - Shared Computer Licensing
- `interactive` - Show repair UI

### Custom Repair Configuration

Use your own XML configuration:

```powershell
office-janitor repair --odt --repair-config "C:\Configs\custom_repair.xml"
```

---

See [troubleshooting](troubleshooting.md) for logs and common failures, or use the [CLI reference](cli.md#repair-command) for supported switches.
