---
layout: manual
title: "Screenshots"
permalink: /screenshots/
searchable: true
---

# Screenshots

## Windows release capture

<figure>
  <img src="https://github.com/user-attachments/assets/37748fbb-f3a6-446b-81ec-1c2780e7137b" width="1017" height="902" alt="Office Janitor on Windows showing detection, preflight checks and scrub progress">
  <figcaption>The original app screenshot shows a scrub already underway. Start with a dry run on your own machine.</figcaption>
</figure>

## Source-build terminal captures

These are real Office Janitor terminal screens rendered from source, with fixture data from a synthetic host named `docs-fixture`. The source build reports `0.0.0`. No Office changes were made. These captures demonstrate the interface, not native installation compatibility.

### Mode picker

<figure>
  <img src="{{ '/assets/screenshots/mode-picker.png' | relative_url }}" width="1032" height="662" alt="Office Janitor mode picker with Install, Remove, Repair, and Diagnose choices" loading="lazy">
  <figcaption>The first interactive screen separates inspection and change workflows.</figcaption>
</figure>

### Install menu

<figure>
  <img src="{{ '/assets/screenshots/install-presets.png' | relative_url }}" width="1032" height="620" alt="Install menu with actions and a list of Office Deployment Tool presets" loading="lazy">
  <figcaption>Choose a preset before selecting architecture and language; review the planned installation before proceeding.</figcaption>
</figure>

### Repair menu

<figure>
  <img src="{{ '/assets/screenshots/repair-menu.png' | relative_url }}" width="1032" height="347" alt="Office Janitor terminal showing the repair menu" loading="lazy">
  <figcaption>Quick and online repair are offered separately for Click-to-Run installations.</figcaption>
</figure>

### Dry-run plan

<figure>
  <img src="{{ '/assets/screenshots/dry-run-plan.png' | relative_url }}" width="1032" height="431" alt="Office Janitor terminal showing a simulated plan on docs-fixture, with no Office changes" loading="lazy">
  <figcaption>Review what the plan would attempt. This example used an inert executor.</figcaption>
</figure>

### Diagnostic inventory

<figure>
  <img src="{{ '/assets/screenshots/diagnose-inventory.png' | relative_url }}" width="1032" height="326" alt="Office Janitor diagnostic summary for the empty docs-fixture inventory" loading="lazy">
  <figcaption>Inspect what the tool detected before choosing a repair or removal path. This fixture has no installed Office products.</figcaption>
</figure>

### ODT preset selection

<figure>
  <img src="{{ '/assets/screenshots/odt-presets.png' | relative_url }}" width="1032" height="620" alt="Office Deployment Tool preset selector with Office editions and language choices" loading="lazy">
  <figcaption>Pick a Microsoft Office product preset and language before running setup.</figcaption>
</figure>
