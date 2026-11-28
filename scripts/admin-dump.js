// Admin-Auswertung in Klarschrift (nur lokal, nicht Teil der App):
//   npm run admin-dump
// zeigt AKTUELL (Eintraege, die jetzt in der App stehen, mit Uebertragungsstand), FAVORITEN und ARCHIV (entfernte
// Eintraege). Braucht TOKEN_ENC_KEY und fuer die Produktiv-Datenbank DATABASE_URL, z. B. in .env.production.local:
//   node --env-file=.env.production.local scripts/admin-dump.js
import { adminSnapshot } from '../lib/admin.js';

const euro = (n) => (typeof n === 'number' ? n.toFixed(2).replace('.', ',') : '');
// Zeitangaben in deutscher Zeit (Europe/Berlin), z. B. "28.11.2026 10:38:39".
const berlin = new Intl.DateTimeFormat('de-DE', { timeZone: 'Europe/Berlin', dateStyle: 'short', timeStyle: 'medium' });
const day = (t) => {
  const ms = typeof t === 'string' ? Date.parse(t) : t;
  return ms > 1e12 ? berlin.format(new Date(ms)) : '';
};
const table = (rows) => (rows.length ? console.table(rows) : console.log('(leer)'));

const d = await adminSnapshot();

console.log(`
AKTUELL in der App (${d.live.length} Eintraege; inExcel = schon uebertragen, aber Liste noch nicht geleert)`);
table(d.live.map((e) => ({ tresor: e.vault, ausgabe: e.ausgabe, ort: e.ort, betrag: euro(e.betrag), erfasst: day(e.created), inExcel: e.inExcel ? 'ja' : 'nein' })));

console.log(`
FAVORITEN (${d.favorites.length})`);
table(d.favorites.map((f) => ({ tresor: f.vault, ausgabe: f.ausgabe, ort: f.ort, betrag: f.betrag })));

console.log(`
ARCHIV (${d.archive.length} entfernte Eintraege)`);
table(d.archive.map((e) => ({ archiviert: day(e.archivedAt), grund: e.reason, tresor: e.vault, ausgabe: e.ausgabe, ort: e.ort, betrag: euro(e.betrag), erfasst: day(e.created), inExcel: e.inExcel ? 'ja' : 'nein' })));
