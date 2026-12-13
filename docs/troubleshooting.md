---
layout: manual
title: "Troubleshooting"
permalink: /troubleshooting/
searchable: true
---

# Logs and troubleshooting

## Logging & Diagnostics

### Log Locations

Default: `%ProgramData%\OfficeJanitor\logs`

- `human.log` – Human-readable log (rotated)
- `events.jsonl` – Machine-readable telemetry

Override with `--logdir` or `OFFICE_JANITOR_LOGDIR` environment variable.

### Diagnostics Mode

```powershell
# Full diagnostic without changes
office-janitor diagnose --plan report.json -vvv

# JSON output to stdout
office-janitor diagnose --json

# Maximum verbosity
office-janitor diagnose -vvv
```

### Troubleshooting

```powershell
# Skip phases to isolate issues
office-janitor remove --skip-processes --skip-services --dry-run

# Force through guardrails (use with caution)
office-janitor remove --force --skip-preflight

# Registry-only cleanup
office-janitor remove --registry-only
```

---

Before sharing diagnostics in a [GitHub issue](https://github.com/supermarsx/office-janitor/issues), redact user names, product keys, internal shares and paths that identify people or machines.
