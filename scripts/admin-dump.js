// Admin-Auswertung in Klarschrift (nur lokal, nicht Teil der App):
//   npm run admin-dump                         -> Archiv (entfernte Ausgaben)
//   VAULT_PASSWORD=... npm run admin-dump -- --live   -> zusaetzlich die aktuellen Ausgaben dieses Tresors
// Braucht TOKEN_ENC_KEY und (fuer die Produktiv-Datenbank) DATABASE_URL, z. B. per `vercel env pull .env.local`.
import { pbkdf2Sync } from 'node:crypto';
import { decrypt } from '../lib/crypto.js';
import { ARCHIVE, listEntries } from '../lib/expenses.js';
import { store } from '../lib/store.js';
import { vaultFromKey, vaultSalt } from '../lib/vault.js';

const euro = (n) => (typeof n === 'number' ? n.toFixed(2).replace('.', ',') : '');
const table = (rows) => (rows.length ? console.table(rows) : console.log('(leer)'));

const archived = (await store.list(ARCHIVE))
  .map(({ value }) => JSON.parse(decrypt(value.d)))
  .sort((a, b) => a.archivedAt.localeCompare(b.archivedAt) || a.created - b.created);
console.log(`\nARCHIV (${archived.length} Eintraege)`);
table(archived.map((e) => ({
  archiviert: e.archivedAt, grund: e.reason, tresor: e.vault, ausgabe: e.ausgabe, ort: e.ort, betrag: euro(e.betrag),
  erfasst: e.created ? new Date(e.created).toISOString() : '', inExcel: e.syncedHash ? 'ja' : 'nein',
})));

if (process.argv.includes('--live')) {
  if (!process.env.VAULT_PASSWORD) throw new Error('VAULT_PASSWORD fehlt (Passwort des Tresors)');
  const key = pbkdf2Sync(process.env.VAULT_PASSWORD.normalize('NFKC'), `pocket-budget|${vaultSalt()}`, 600_000, 32, 'sha256').toString('base64url');
  const live = await listEntries(vaultFromKey(key));
  console.log(`\nAKTUELL (${live.length} Eintraege)`);
  table(live.map((e) => ({ ausgabe: e.ausgabe, ort: e.ort, betrag: euro(e.betrag), inExcel: e.syncedHash ? 'ja' : 'nein' })));
}
