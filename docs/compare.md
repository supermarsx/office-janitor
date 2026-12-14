---
layout: manual
title: Compare Office tools
permalink: /compare/
searchable: true
---

# Compare Microsoft Office tools

Pick the method by the job you need to do. Microsoft’s installer is the simplest starting point for reinstalling licensed Office on one PC. Office Deployment Tool (ODT) is built for repeatable deployment. Office Janitor wraps Microsoft’s deployment and repair tools and adds inventory, previews, and targeted cleanup.

[Install and configure](#install-and-configure) · [Repair](#repair) · [Diagnose and troubleshoot](#diagnose-and-troubleshoot) · [Remove and clean up](#remove-and-clean-up)

**Key:** ✅ Yes · ❌ No · 🟨 Partial or version-dependent. “No” means that capability is not part of the documented workflow shown. A tick does not promise support for every Office product or installation state.

## Install and configure

<div class="compare-scroll" role="region" aria-label="Installation and configuration comparison" tabindex="0">
<table class="compare-matrix">
  <caption>Installation and configuration by method</caption>
  <thead>
    <tr><th scope="col">Capability</th><th scope="col">Microsoft installer<small>Account or offline installer</small></th><th scope="col">Get Help<small>Microsoft app</small></th><th scope="col">ODT + OCT<small>Deployment and Customization tools</small></th><th scope="col">Office Janitor</th></tr>
  </thead>
  <tbody>
    <tr><th scope="row">Install or reinstall licensed Office</th><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Choose supported products, languages and excluded apps together</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Configure architecture and update channel in deployment XML</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Download a reusable offline installation source</th><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Deploy unattended using a reusable configuration</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Preview an installation command without running Setup</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
  </tbody>
</table>
</div>

- **Microsoft installer:** Use the [standard download][standard] for a one-PC install. Its offline installer is available for some products and is not the same as staging a customizable ODT source. [Offline installation][offline]
- **Get Help:** Microsoft’s [setup troubleshooter][gethelp] can help install supported versions. It is not a deployment authoring tool.
- **ODT + OCT:** The [Office Customization Tool][deployment] can generate the XML; ODT runs it to download or install Office. Use this route when you want Microsoft’s deployment tooling directly. [XML reference][odt]
- **Office Janitor:** Use the [install presets](install.md), [configuration builders](config.md) or your own XML. Dry run previews the planned command; it does not prove Setup will succeed. Office Janitor does not supply Office licenses.

## Repair

<div class="compare-scroll" role="region" aria-label="Repair and recovery comparison" tabindex="0">
<table class="compare-matrix">
  <caption>Repair and recovery by method</caption>
  <thead>
    <tr><th scope="col">Capability</th><th scope="col">Windows<small>Installed apps / Control Panel</small></th><th scope="col">Get Help<small>Microsoft app</small></th><th scope="col">ODT<small>Office Deployment Tool</small></th><th scope="col">Office Janitor</th></tr>
  </thead>
  <tbody>
    <tr><th scope="row">Run Click-to-Run Quick Repair</th><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Run Click-to-Run Online Repair</th><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Troubleshoot a specific app or setup issue</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td></tr>
    <tr><th scope="row">Reapply a Click-to-Run product configuration from XML</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Preview a repair without starting it</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
  </tbody>
</table>
</div>

- **Windows:** Try [Quick Repair][repair] first for a typical broken Click-to-Run install, then Online Repair when needed. For older MSI editions, Windows exposes a separate Repair option where supported.
- **Get Help:** Pick a Microsoft troubleshooter for [the affected app or scenario][gethelp], rather than using it as a general Quick/Online Repair button.
- **ODT:** Reapply product settings using ODT configuration. That is a reconfiguration, not Microsoft’s dedicated Quick or Online Repair.
- **Office Janitor:** Use [Quick or Online Repair](repair-guide.md) when you need CLI options or a dry run, or [ODT XML](repair-guide.md#custom-repair-configuration) when the goal is to reapply a specific configuration.

## Diagnose and troubleshoot

<div class="compare-scroll" role="region" aria-label="Diagnostics and licensing comparison" tabindex="0">
<table class="compare-matrix">
  <caption>Diagnostics and licensing by method</caption>
  <thead>
    <tr><th scope="col">Capability</th><th scope="col">Windows<small>Installed apps / Control Panel</small></th><th scope="col">Get Help<small>Microsoft app</small></th><th scope="col">Get Help CLI<small>Microsoft scenarios</small></th><th scope="col">Office Janitor</th></tr>
  </thead>
  <tbody>
    <tr><th scope="row">Inspect installed Office products without uninstalling</th><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Run a dedicated Outlook configuration scan</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="No">❌</span></td></tr>
    <tr><th scope="row">Export a JSON plan for Office changes</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
    <tr><th scope="row">Resolve Microsoft 365 sign-in or activation issues</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="No">❌</span></td></tr>
    <tr><th scope="row">Clear local Office activation data when troubleshooting</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td><td><span role="img" aria-label="Partial or version-dependent">🟨</span></td></tr>
    <tr><th scope="row">Back up selected registry entries and files before removal</th><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="No">❌</span></td><td><span role="img" aria-label="Yes">✅</span></td></tr>
  </tbody>
</table>
</div>

Windows lists registered apps, not a full Office inventory. Get Help can produce a Microsoft 365 inventory report. Both Get Help’s [classic Outlook diagnostics][outlook] and its command-line Outlook scan are specific to classic Outlook, not new Outlook for Windows. The listed activation remedies are scenario-specific: Microsoft’s CLI has a reset for Microsoft 365 Apps for enterprise. Office Janitor can clear selected local license tokens, but cannot activate Office or fix a Microsoft account. Use its [diagnose command](cli.md#diagnose-command) before changing anything, and keep a separate backup. [Microsoft Get Help][gethelp] · [Microsoft CLI scenarios][gethelpcli] · [Office Janitor safety guide](safety.md)

## Remove and clean up

Start with the least invasive method. Use a standard uninstall for a healthy installation, a troubleshooter for a broken one, and targeted cleanup when you specifically need to remove leftovers.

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

### Choose a removal method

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
[standard]: https://support.microsoft.com/en-us/office/lifecycle/officeinstall/download-install-or-reinstall-microsoft-365-or-office-2024-on-a-pc-or-mac
[offline]: https://support.microsoft.com/en-us/office/lifecycle/officeinstall/troubleshoot-installing-office
[gethelp]: https://support.microsoft.com/en-us/support/get-help/microsoft-365-troubleshooters
[gethelpcli]: https://learn.microsoft.com/en-us/troubleshoot/microsoft-365/admin/miscellaneous/get-help-command-line-overview
[repair]: https://support.microsoft.com/en-us/office/lifecycle/repair-an-office-application
[deployment]: https://learn.microsoft.com/en-us/microsoft-365-apps/deploy/overview-office-deployment-tool
[outlook]: https://support.microsoft.com/en-us/support/get-help/classic-outlook-troubleshooters
