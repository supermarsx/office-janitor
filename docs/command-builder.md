---
layout: manual
title: Command builder
permalink: /command-builder/
searchable: true
---

# Command builder

Build a PowerShell command to copy. This page never runs a command, scans your machine or sends settings anywhere. Install, repair and removal commands always include `--dry-run`. Report and plan outputs are written locally only if **you** run the command.

<div id="oj-builder" hidden>
  <form class="oj-command-form" id="oj-command-form">
    <label for="operation">Operation
      <select id="operation" name="operation">
        <option value="diagnose">Diagnose (read-only)</option>
        <option value="install">Preview an ODT install</option>
        <option value="repair">Preview a repair</option>
        <option value="remove">Preview a removal</option>
      </select>
    </label>
    <label for="binary">Run from
      <select id="binary" name="binary">
        <option value="installed">Installed command</option>
        <option value="portable">Portable executable in this directory</option>
      </select>
    </label>
    <label id="preset-field" for="preset" hidden>Installation preset
      <select id="preset" name="preset">
        <option value="office2024-x64">Office LTSC 2024 ProPlus · x64</option>
        <option value="office2024-x86">Office LTSC 2024 ProPlus · x86</option>
        <option value="365-proplus-x64">Microsoft 365 Apps for enterprise · x64</option>
        <option value="365-business-x64">Microsoft 365 Apps for business · x64</option>
      </select>
    </label>
    <label id="repair-field" for="repair-type" hidden>Repair type
      <select id="repair-type" name="repair">
        <option value="quick">Quick repair</option>
        <option value="full">Full online repair</option>
      </select>
    </label>
    <label id="scope-field" for="remove-scope" hidden>Removal scope
      <select id="remove-scope" name="scope">
        <option value="msi">MSI only</option>
        <option value="c2r">Click-to-Run only</option>
      </select>
    </label>
    <label id="plan-field" class="oj-command-check" for="export-plan"><input id="export-plan" name="plan" type="checkbox"> Include a local plan file</label>
    <label id="json-field" class="oj-command-check" for="json-output"><input id="json-output" name="json" type="checkbox"> Print JSON to stdout</label>
  </form>
  <p id="command-note"></p>
  <label for="command-output">PowerShell command</label>
  <textarea id="command-output" rows="3" readonly spellcheck="false"></textarea>
  <button type="button" class="theme" id="copy-command">Copy command</button>
  <p id="copy-status" role="status"></p>
</div>

<noscript><p>JavaScript is required for the interactive builder. The task examples below work without it.</p></noscript>
<script type="module" src="{{ '/assets/command-builder.js' | relative_url }}"></script>

For full flags and context, see [task examples](examples.md), the [CLI reference](cli.md) and [safety guidance](safety.md).
