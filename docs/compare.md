---
layout: manual
title: Compare removal tools
permalink: /compare/
searchable: true
---

# Compare Office removal tools

Start with the least invasive method. Use a standard uninstall for a healthy installation, a troubleshooter for a broken one, and a targeted scrub when you specifically need to remove leftovers.

**Key:** ✅ Yes · ❌ No · 🟨 Partial or version-dependent. “No” means the method does not offer that capability as part of the documented workflow. A tick does not promise that every Office product or installation state is supported.

<div class="compare-scroll" role="region" aria-label="Office removal method comparison" tabindex="0">
<table class="compare-matrix">
  <caption>Removal and cleanup capabilities by method</caption>
  <thead>
    <tr>
      <th scope="col">Capability</th>
      <th scope="col">Windows uninstall<small>Installed apps / Control Panel</small></th>
      <th scope="col">Get Help (UI)<small>Microsoft troubleshooter</small></th>
      <th scope="col">Get Help (CLI)<small>OfficeScrubScenario</small></th>
      <th scope="col">ODT<small>Office Deployment Tool</small></th>
      <th scope="col">Legacy OffScrub<small>Version-specific scripts</small></th>
      <th scope="col">Office Janitor<small>Independent Windows utility</small></th>
    </tr>
  </thead>
  <tbody>
    <tr><th scope="row">Remove Click-to-Run Office</th><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Remove MSI-based Office</th><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Remove Microsoft Store Office packages</th><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Handle a broken uninstall</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Clean leftovers without running uninstallers</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Preview changes without running uninstallers</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Export an inventory or dry-run plan</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Run unattended from a script</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Choose a cleanup intensity</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
  </tbody>
</table>
</div>

## When to use each method

- **Windows uninstall:** Use it first if Office is listed and uninstalls normally. The entry point depends on the installation type. [Microsoft uninstall instructions][uninstall]
- **Get Help (UI):** Use Microsoft’s guided troubleshooter if normal removal fails. Microsoft lists Microsoft 365 and Office 2016, 2019, and 2021; Office 2024 is excluded from this troubleshooter. Don’t treat it as a general MSI cleanup tool. [Microsoft uninstall instructions][uninstall]
- **Get Help (CLI):** Microsoft’s separate command-line tool can run unattended with admin rights. Its `OfficeScrubScenario` lists Office 2024 among the supported version values, even though the graphical troubleshooter excludes it. It selects by Office version, not by cleanup phase or intensity. [Microsoft command-line scenario][gethelpcmd]
- **ODT:** Use XML `Remove` to remove specified Click-to-Run products. `RemoveMSI` removes supported older MSI products as part of a deployment, not as a standalone residue scrub. [Configuration reference][odt] · [MSI migration][msi]
- **Legacy OffScrub:** Keep it for an established procedure tied to a known Office generation. MSI and Click-to-Run use different variants, and switches differ. Office Janitor’s [compatibility entry point](CLI_COMPATIBILITY.md) does not guarantee every variant’s behavior or exit code.
- **Office Janitor:** Use it when you need an inventory, a plan, or control over cleanup scope. Target MSI or Click-to-Run independently, or opt into Office AppX cleanup with `--clean-appx`. Start with [a preview command](command-builder.md), and check the [removal guide](remove.md) and [safety guide](safety.md). A dry run is not an undo button.

[uninstall]: https://support.microsoft.com/en-us/office/lifecycle/officeinstall/uninstall-microsoft-365-or-office-from-a-pc
[gethelpcmd]: https://learn.microsoft.com/en-us/troubleshoot/microsoft-365/admin/miscellaneous/get-help-office-uninstall
[odt]: https://learn.microsoft.com/en-us/microsoft-365-apps/deploy/office-deployment-tool-configuration-options
[msi]: https://learn.microsoft.com/en-us/deployoffice/upgrade-from-msi-version
