---
layout: manual
title: "Configuration"
permalink: /config/
searchable: true
---

# Configuration files

## Configuration Files

Save common options in JSON:

```json
{
  "dry_run": false,
  "backup": "C:\\Backups\\Office",
  "scrub_level": "standard",
  "keep_license": true,
  "keep_templates": true,
  "passes": 2,
  "timeout": 600
}
```

Use with:
```powershell
office-janitor remove --config settings.json
```

CLI flags override config file values.

---

See the [example configuration](https://github.com/supermarsx/office-janitor/blob/main/config.example.json).
