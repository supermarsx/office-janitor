'use strict';
{
  const theme = document.querySelector('#theme');
  const root = document.documentElement;
  let display = 'dark';
  try { display = localStorage.getItem('oj-doc-theme') === 'light' ? 'light' : 'dark'; } catch {}
  const apply = () => {
    root.dataset.theme = display;
    theme.textContent = display === 'dark' ? 'Light mode' : 'Dark mode';
  };
  apply();
  theme.hidden = false;
  theme.addEventListener('click', () => {
    display = display === 'dark' ? 'light' : 'dark'; apply();
    try { localStorage.setItem('oj-doc-theme', display); } catch {}
  });

  const form = document.querySelector('form.search');
  const field = form.querySelector('input');
  const results = document.querySelector('#results');
  const status = document.querySelector('#search-status');
  let catalog;
  form.hidden = false;
  async function search() {
    const query = field.value.trim().toLowerCase();
    results.replaceChildren();
    if (!query) { status.textContent = ''; return; }
    status.textContent = 'Searching…';
    try {
      catalog ??= fetch(form.dataset.index).then(response => {
        if (!response.ok) throw new Error('Search index unavailable');
        return response.json();
      });
      const entries = await catalog;
      if (field.value.trim().toLowerCase() !== query) return;
      const terms = query.split(/\s+/);
      const matches = entries.map(entry => {
        const name = entry.title.toLowerCase(), body = entry.text.toLowerCase();
        if (!terms.every(term => name.includes(term) || body.includes(term))) return null;
        return {entry, score: terms.reduce((n,term) => n + (name.includes(term) ? 5 : 1), 0)};
      }).filter(Boolean).sort((a,b) => b.score - a.score).slice(0,8);
      status.textContent = matches.length ? (matches.length + (matches.length === 1 ? ' result' : ' results')) : 'No results';
      for (const {entry} of matches) {
        const anchor = document.createElement('a'), row = document.createElement('li');
        const url = new URL(entry.url, location.href);
        if (url.origin !== location.origin) continue;
        anchor.href = url.href; anchor.textContent = entry.title;
        row.append(anchor); results.append(row);
      }
    } catch { catalog = undefined; status.textContent = 'Search is unavailable. Use the section links below.'; }
  }
  field.addEventListener('input', search);
  form.addEventListener('submit', event => { event.preventDefault(); search(); });
  field.addEventListener('keydown', event => {
    if (event.key === 'Escape') { field.value = ''; search(); }
    if (event.key === 'ArrowDown') { const first = results.querySelector('a'); if (first) { event.preventDefault(); first.focus(); } }
  });
}
