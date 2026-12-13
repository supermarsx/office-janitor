const presets = new Set(['office2024-x64', 'office2024-x86', '365-proplus-x64', '365-business-x64']);

// Only fixed tokens can reach the displayed PowerShell command.
export function buildArgv({ operation, binary, preset, repair, scope, plan, json } = {}) {
  const cmd = binary === 'portable' ? '.\\office-janitor.exe' : 'office-janitor';
  switch (operation) {
    case 'install': return [cmd, 'install', '--preset', presets.has(preset) ? preset : 'office2024-x64', '--dry-run'];
    case 'repair': return [cmd, 'repair', repair === 'full' ? '--full' : '--quick', '--dry-run'];
    case 'remove': {
      const flags = [scope === 'c2r' ? '--c2r-only' : '--msi-only'];
      return [cmd, 'remove', ...flags, '--dry-run', ...(plan ? ['--plan', 'removal-plan.json'] : [])];
    }
    default:
      return [cmd, 'diagnose', ...(plan ? ['--plan', 'report.json'] : []), ...(json ? ['--json'] : [])];
  }
}

function initBuilder(root) {
  const form = root.querySelector('form');
  const output = root.querySelector('#command-output');
  const copy = root.querySelector('#copy-command');
  const status = root.querySelector('#copy-status');
  const note = root.querySelector('#command-note');
  function redraw() {
    const data = Object.fromEntries(new FormData(form));
    for (const [field, ops] of Object.entries({
      preset: ['install'], repair: ['repair'], scope: ['remove'], plan: ['diagnose', 'remove'], json: ['diagnose'],
    })) {
      root.querySelector('#' + field + '-field').hidden = !ops.includes(data.operation);
    }
    output.value = buildArgv(data).join(' ');
    note.textContent = data.operation === 'diagnose'
      ? 'Diagnosis inventories Office without changing its installation.'
      : 'This is a preview only. Review your machine scope and any exported plan before making changes.';
    status.textContent = '';
  }
  form.addEventListener('change', redraw);
  form.addEventListener('submit', event => event.preventDefault());
  copy.addEventListener('click', async () => {
    try {
      await navigator.clipboard.writeText(output.value);
      status.textContent = 'Copied PowerShell command.';
    } catch {
      output.focus();
      output.select();
      status.textContent = 'Command selected. Use Ctrl+C to copy.';
    }
  });
  root.hidden = false;
  redraw();
}

const builder = typeof document === 'undefined' ? null : document.querySelector('#oj-builder');
if (builder) initBuilder(builder);
