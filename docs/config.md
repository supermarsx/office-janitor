---
layout: manual
title: Configuration
permalink: /config/
searchable: true
---

# Configuration files

Office Janitor's settings are a JSON object passed to `--config`. Microsoft Office Deployment Tool (ODT) uses a separate XML format. Neither builder runs Office or communicates with your computer. You can copy or download the files locally.

## Office Janitor JSON preview

This builder creates a **preview-only** configuration for scoped Office removal. It uses the hyphenated keys consumed by Office Janitor's planning code and keeps preservation flags enabled. Check the planned scope and maintain a separate backup regardless of these settings.

<div id="oj-config-builder" hidden>
  <form class="oj-command-form" id="oj-json-form">
    <label for="json-passes">Planned uninstall passes
      <select id="json-passes" name="passes"><option value="1">One pass</option><option value="2">Two passes</option></select>
    </label>
    <label for="json-scope">Install type for the preview command
      <select id="json-scope" name="scope"><option value="msi">MSI only</option><option value="c2r">Click-to-Run only</option></select>
    </label>
  </form>
  <label for="json-file">office-janitor-preview.json</label>
  <textarea id="json-file" rows="10" readonly spellcheck="false"></textarea>
  <button type="button" class="theme" data-copy="json">Copy JSON</button>
  <button type="button" class="theme" data-download="json">Download JSON</button>
  <p id="json-status" role="status"></p>
  <p>After downloading, from the directory with the file:</p>
  <pre><code id="json-command"></code></pre>
</div>

Without JavaScript, the [repository example](https://github.com/supermarsx/office-janitor/blob/main/config.example.json) lists settings. Use `--dry-run` and an explicit `--msi-only` or `--c2r-only` when testing a removal configuration.

## Office Deployment Tool XML

This builder writes an **install** configuration for a small set of Microsoft products. It pairs each product with its channel, uses visible Microsoft Setup, does not accept the EULA for you, and includes no removal commands, product keys or activation settings. **Feeding this XML to ODT is a real installation**. Confirm that you are licensed for the product, and verify bitness and compatibility with other Office products before using it.

<div id="oj-odt-builder" hidden>
  <form class="oj-command-form" id="oj-odt-form">
    <label for="odt-product">Product
      <select id="odt-product" name="product">
        <option value="enterprise">Microsoft 365 Apps for enterprise</option>
        <option value="business">Microsoft 365 Apps for business</option>
        <option value="ltsc">Office LTSC 2024 Professional Plus</option>
      </select>
    </label>
    <label for="odt-arch">Architecture
      <select id="odt-arch" name="arch"><option value="64">64-bit</option><option value="32">32-bit</option></select>
    </label>
    <label for="odt-language">Language
      <select id="odt-language" name="language"><option value="en-us">English (United States)</option><option value="en-gb">English (United Kingdom)</option><option value="pt-pt">Portuguese (Portugal)</option><option value="pt-br">Portuguese (Brazil)</option><option value="es-es">Spanish (Spain)</option><option value="fr-fr">French (France)</option><option value="de-de">German (Germany)</option></select>
    </label>
  </form>
  <label for="xml-file">office-deployment.xml</label>
  <textarea id="xml-file" rows="10" readonly spellcheck="false"></textarea>
  <button type="button" class="theme" data-copy="xml">Copy XML</button>
  <button type="button" class="theme" data-download="xml">Download XML</button>
  <p id="xml-status" role="status"></p>
</div>
<noscript><p>JavaScript is required for the builders. The example and Microsoft reference remain available.</p></noscript>
<script type="module" src="{{ '/assets/config-builders.js' | relative_url }}"></script>

Read the [Microsoft ODT XML reference](https://learn.microsoft.com/en-us/microsoft-365-apps/deploy/office-deployment-tool-configuration-options) and the [installation guide](install.md) before deploying. This builder does not create repair or removal XML.
