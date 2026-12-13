---
layout: manual
title: "Safety guide"
permalink: /safety/
searchable: true
---

# Safety guide

## Safety Guidance

### Always Preview First

```powershell
# Preview what will happen
office-janitor remove --dry-run --plan preview.json

# Review the plan file, then execute
office-janitor remove --backup "C:\Backups"
```

### Create Backups

```powershell
# Automatic backup to specified directory
office-janitor remove --backup "C:\Backups\Office"

# System restore points are created by default
# Disable with --no-restore-point if needed
```

### Preserve User Data

```powershell
# Keep everything the user might want
office-janitor remove `
  --keep-templates `
  --keep-user-settings `
  --keep-outlook-data `
  --keep-license
```

### Enterprise Deployment

```powershell
# Silent unattended for SCCM/Intune
office-janitor remove --yes --quiet --no-restore-point

# Log to network share
office-janitor remove --logdir "\\server\logs\$env:COMPUTERNAME"
```

---
