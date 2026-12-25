---
layout: manual
title: "Remove Office"
permalink: /remove/
searchable: true
---

# Remove Office and scrub leftovers

> **Preview first.** Removal changes the local machine. Read the [safety guide](safety.md), validate the scope and back up data before proceeding.

## Office Removal & Scrubbing

Deep uninstall and cleanup for all Office versions (2003-2024, Microsoft 365).

### Automatic Removal

An unscoped live `remove` targets all detected Office installations. For troubleshooting, use a targeted preview instead of starting with a broad removal. The unscoped preview below is only for reviewing the broad plan; it does not authorize or lock a later run.

```powershell
office-janitor remove --dry-run
```

### Targeted Removal

Preview with a selector that matches your inventory. A year or installer-type filter may still match multiple products. Use an exact release ID or product code when you need one product.

```powershell
# Remove only Office 2016
office-janitor remove --target 2016 --dry-run

# Remove Microsoft 365 only
office-janitor remove --target 365 --dry-run

# Remove Office 2019 including Visio/Project
office-janitor remove --target 2019 --include visio,project --dry-run

# Remove only MSI-based Office
office-janitor remove --msi-only --dry-run

# Remove only Click-to-Run Office
office-janitor remove --c2r-only --dry-run

# Remove specific MSI product by GUID
office-janitor remove --product-code "{90160000-0011-0000-0000-0000000FF1CE}" --dry-run

# Remove specific C2R release
office-janitor remove --release-id O365ProPlusRetail --dry-run
```

### Scrub Levels

Control cleanup intensity:

```powershell
# Minimal - uninstall only
office-janitor remove --scrub-level minimal

# Standard - uninstall + residue cleanup (default)
office-janitor remove --scrub-level standard

# Aggressive - deep registry/filesystem cleanup
office-janitor remove --scrub-level aggressive

# Nuclear - remove everything possible
office-janitor remove --scrub-level nuclear
```

| Level | Uninstall | Files | Registry | Services | Tasks | Licenses |
|-------|-----------|-------|----------|----------|-------|----------|
| minimal | ✅ | ❌ | ❌ | ❌ | ❌ | ❌ |
| standard | ✅ | ✅ | ✅ | ✅ | ✅ | ❌ |
| aggressive | ✅ | ✅ | ✅+ | ✅ | ✅ | ✅ |
| nuclear | ✅ | ✅+ | ✅++ | ✅ | ✅ | ✅+ |

### Cleanup-Only Mode

Skip uninstall, clean residue only:

```powershell
# Clean leftover files/registry after manual uninstall
office-janitor remove --cleanup-only

# Aggressive residue cleanup
office-janitor remove --cleanup-only --scrub-level aggressive

# Registry cleanup only
office-janitor remove --registry-only
```

### License Management

```powershell
# Clean all Office licenses
office-janitor license --clean

# Clean SPP tokens only (KMS/MAK)
office-janitor license --clean-spp

# Clean OSPP tokens
office-janitor license --clean-ospp

# Clean vNext/device-based licensing
office-janitor license --clean-vnext

# Preserve licenses during removal
office-janitor remove --keep-license
```

### Additional Cleanup Options

```powershell
# Clean MSOCache installation files
office-janitor remove --clean-msocache

# Remove Office AppX/MSIX packages
office-janitor remove --clean-appx

# Clean Windows Installer metadata
office-janitor remove --clean-wi-metadata

# Clean Office shortcuts
office-janitor remove --clean-shortcuts

# Clean registry add-ins, COM, shell extensions
office-janitor remove --cleanup-only --clean-addin-registry --clean-com-registry --clean-shell-extensions
```

### Multiple Passes

For stubborn installations:

```powershell
# Run 3 uninstall passes
office-janitor remove --passes 3

# Or use max-passes
office-janitor remove --max-passes 5
```

---
