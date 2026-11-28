// Admin-Auswertung in Klarschrift (nur lokal, nicht Teil der App):
//   npm run admin-dump
// zeigt AKTUELL (Eintraege, die jetzt in der App stehen, mit Uebertragungsstand), FAVORITEN und ARCHIV (entfernte
// Eintraege). Braucht TOKEN_ENC_KEY und fuer die Produktiv-Datenbank DATABASE_URL, z. B. in .env.production.local:
//   node --env-file=.env.production.local scripts/admin-dump.js
import { decrypt } from '../lib/crypto.js';
import { ARCHIVE, MIRROR } from '../lib/expenses.js';
import { store } from '../lib/store.js';

const euro = (n) => (typeof n === 'number' ? n.toFixed(2).replace('.', ',') : '');
const day = (t) => (t > 1e12 ? new Date(t).toISOString() : '');
const table = (rows) => (rows.length ? console.table(rows) : console.log('(leer)'));
const open = ({ value }) => JSON.parse(decrypt(value.d));

const mirror = (await store.list(MIRROR)).map(open);
const live = mirror.filter((e) => e.id).sort((a, b) => (a.created ?? 0) - (b.created ?? 0));
console.log(`\nAKTUELL in der App (${live.length} Eintraege; inExcel = schon uebertragen, aber Liste noch nicht geleert)`);
table(live.map((e) => ({
  tresor: e.vault, ausgabe: e.ausgabe, ort: e.ort, betrag: euro(e.betrag), erfasst: day(e.created), inExcel: e.syncedHash ? 'ja' : 'nein',
})));

const favs = mirror.filter((e) => e.favorites);
console.log(`\nFAVORITEN (${favs.reduce((n, f) => n + f.favorites.length, 0)})`);
table(favs.flatMap((f) => f.favorites.map((x) => ({ tresor: f.vault, ausgabe: x.ausgabe, ort: x.ort, betrag: x.betrag }))));

const archived = (await store.list(ARCHIVE)).map(open).sort((a, b) => a.archivedAt.localeCompare(b.archivedAt) || (a.created ?? 0) - (b.created ?? 0));
console.log(`\nARCHIV (${archived.length} entfernte Eintraege)`);
table(archived.map((e) => ({
  archiviert: e.archivedAt, grund: e.reason, tresor: e.vault, ausgabe: e.ausgabe, ort: e.ort, betrag: euro(e.betrag), erfasst: day(e.created), inExcel: e.syncedHash ? 'ja' : 'nein',
})));
