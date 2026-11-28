// Admin-Ansicht (nicht verlinkt). Daten kommen nur, wenn die Microsoft-Sitzung zu einem Konto aus ADMIN_ACCOUNTS gehoert.
const app = document.getElementById('app');
const time = new Intl.DateTimeFormat('de-DE', { timeZone: 'Europe/Berlin', dateStyle: 'short', timeStyle: 'medium' });
const euro = new Intl.NumberFormat('de-DE', { style: 'currency', currency: 'EUR' });

function el(tag, props = {}, ...kids) {
  const n = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) (k === 'text' ? (n.textContent = v) : k === 'class' ? (n.className = v) : n.setAttribute(k, v));
  for (const k of kids.flat()) if (k != null) n.append(k);
  return n;
}
const when = (t) => (t > 1e12 || (typeof t === 'string' && t) ? time.format(new Date(t)) : '');
const money = (b) => (typeof b === 'number' ? el('td', { class: `num ${b < 0 ? 'neg' : 'pos'}`, text: euro.format(b) }) : el('td'));

function section(title, cols, rows) {
  const body = rows.length
    ? el('div', { class: 'wrap' }, el('table', {}, el('thead', {}, el('tr', {}, cols.map((c) => el('th', { text: c.h })))),
        el('tbody', {}, rows.map((r) => el('tr', {}, cols.map((c) => c.cell(r)))))))
    : el('p', { class: 'empty', text: '(leer)' });
  return [el('h2', { text: `${title} (${rows.length})` }), body];
}
const text = (k) => ({ h: '', cell: (r) => el('td', { text: r[k] ?? '' }) });
const col = (h, cell) => ({ h, cell });

async function load() {
  let res;
  try {
    res = await fetch('/api/me?admin=1', { cache: 'no-store', credentials: 'same-origin' });
  } catch {
    return app.replaceChildren(el('p', { text: 'Keine Verbindung.' }));
  }
  if (res.status === 401) {
    return app.replaceChildren(el('p', { text: 'Nicht angemeldet. Bitte zuerst in der App anmelden und dann diese Seite neu laden.' }));
  }
  if (!res.ok) return app.replaceChildren(el('p', { text: 'Nicht gefunden.' }));
  const d = await res.json();
  const common = [
    col('Tresor', (r) => el('td', { text: r.vault })),
    col('Ausgabe', (r) => el('td', { text: r.ausgabe })),
    col('Ort', (r) => el('td', { text: r.ort })),
    col('Betrag', (r) => money(r.betrag)),
  ];
  const excel = col('In Excel', (r) => el('td', { text: r.inExcel ? 'ja' : 'nein' }));
  const reload = el('button', { type: 'button', text: 'Neu laden' });
  reload.addEventListener('click', load);
  app.replaceChildren(
    el('h1', { text: 'Admin' }),
    el('p', { class: 'meta', text: `Stand ${time.format(new Date())} (deutsche Zeit). In Excel „ja“ = übertragen, aber Liste noch nicht geleert.` }),
    reload,
    ...section('Aktuell in der App', [...common.slice(0, 1), col('Erfasst', (r) => el('td', { text: when(r.created) })), ...common.slice(1), excel], d.live),
    ...section('Favoriten', common, d.favorites),
    ...section('Archiv (entfernt)', [col('Archiviert', (r) => el('td', { text: when(r.archivedAt) })), col('Grund', (r) => el('td', { text: r.reason })), ...common, col('Erfasst', (r) => el('td', { text: when(r.created) })), excel], d.archive),
  );
}
load();
