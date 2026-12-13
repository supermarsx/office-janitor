const odtProducts = new Map([
  ['enterprise', ['O365ProPlusRetail', 'Current']],
  ['business', ['O365BusinessRetail', 'Current']],
  ['ltsc', ['ProPlus2024Volume', 'PerpetualVL2024']],
]);
const languages = new Set(['en-us', 'en-gb', 'pt-pt', 'pt-br', 'es-es', 'fr-fr', 'de-de']);

export function buildConfig({ passes } = {}) {
  return {
    'dry-run': true,
    'scrub-level': 'minimal',
    'keep-user-settings': true,
    'keep-outlook-data': true,
    'keep-templates': true,
    'keep-license': true,
    'passes': passes === '2' ? 2 : 1,
  };
}

export function previewArgv(scope) {
  return ['office-janitor', 'remove', scope === 'c2r' ? '--c2r-only' : '--msi-only', '--dry-run',
    '--scrub-level', 'minimal', '--config', 'office-janitor-preview.json', '--plan', 'removal-plan.json'];
}

export function buildOdt({ product, arch, language } = {}) {
  const [id, channel] = odtProducts.get(product) ?? odtProducts.get('enterprise');
  return [
    '<?xml version="1.0" encoding="utf-8"?>',
    '<Configuration>',
    '  <Add OfficeClientEdition="' + (arch === '32' ? '32' : '64') + '" Channel="' + channel + '">',
    '    <Product ID="' + id + '">',
    '      <Language ID="' + (languages.has(language) ? language : 'en-us') + '" />',
    '    </Product>',
    '  </Add>',
    '  <Updates Enabled="TRUE" />',
    '  <Display Level="Full" AcceptEULA="FALSE" />',
    '</Configuration>',
    '',
  ].join('\n');
}

function wire({ root, output, status, filename, mime, render, kind }) {
  root.hidden = false;
  const form = root.querySelector('form');
  function redraw() {
    output.value = render(Object.fromEntries(new FormData(form)));
    status.textContent = '';
  }
  form.addEventListener('change', redraw);
  form.addEventListener('submit', event => event.preventDefault());
  root.querySelector('[data-copy="' + kind + '"]').addEventListener('click', async () => {
    try {
      await navigator.clipboard.writeText(output.value);
      status.textContent = 'Copied ' + filename + '.';
    } catch {
      output.focus(); output.select();
      status.textContent = 'Text selected. Use Ctrl+C to copy.';
    }
  });
  root.querySelector('[data-download="' + kind + '"]').addEventListener('click', () => {
    const blob = new Blob([output.value], {type:mime});
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url; anchor.download = filename;
    document.body.append(anchor);
    anchor.click();
    anchor.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    status.textContent = 'Download requested: ' + filename + '.';
  });
  redraw();
}

if (typeof document !== 'undefined') {
  const el = (id) => document.getElementById(id);
  const json = el('oj-config-builder');
  if (json) wire({
    root: json, output: el('json-file'), status: el('json-status'), filename: 'office-janitor-preview.json',
    mime: 'application/json;charset=utf-8', kind: 'json',
    render: data => {
      el('json-command').textContent = previewArgv(data.scope).join(' ');
      return JSON.stringify(buildConfig(data), null, 2) + '\n';
    },
  });
  const xml = el('oj-odt-builder');
  if (xml) wire({root: xml, output: el('xml-file'), status: el('xml-status'),
    filename: 'office-deployment.xml', mime: 'application/xml;charset=utf-8', kind: 'xml', render: buildOdt});
}
