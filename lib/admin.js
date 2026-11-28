import { config } from './config.js';
import { decrypt } from './crypto.js';
import { ARCHIVE, MIRROR } from './expenses.js';
import { getMe } from './graph.js';
import { HttpError } from './http.js';
import { store } from './store.js';

// Admin-Ansicht: aktuelle Ausgaben, Favoriten und Archiv aller Tresore in Klarschrift. Gelesen werden die mit dem
// Server-Schluessel verschluesselten Kopien (siehe lib/expenses.js: MIRROR, ARCHIVE). Nur fuer Konten aus ADMIN_ACCOUNTS.

// Konto (Mail oder Anmeldename) steht in der Liste? Ohne Liste ist niemand Admin.
export function isAdmin(me, list = config.adminAccounts) {
  if (!list.length) return false;
  return [me?.mail, me?.userPrincipalName].some((a) => a && list.includes(String(a).trim().toLowerCase()));
}

// Wer nicht Admin ist, bekommt 404: Die Ansicht soll auch nicht als vorhanden erkennbar sein.
export async function requireAdmin(userId) {
  if (!isAdmin(await getMe(userId))) throw new HttpError(404, 'not_found', 'Nicht gefunden');
}

const open = ({ value }) => JSON.parse(decrypt(value.d));

export async function adminSnapshot() {
  const [mirror, archive] = await Promise.all([store.list(MIRROR), store.list(ARCHIVE)]);
  const items = mirror.map(open);
  return {
    live: items
      .filter((e) => e.id)
      .sort((a, b) => (a.created ?? 0) - (b.created ?? 0))
      .map((e) => ({ vault: e.vault, ausgabe: e.ausgabe, ort: e.ort, betrag: e.betrag, created: e.created ?? null, inExcel: !!e.syncedHash })),
    favorites: items.filter((e) => e.favorites).flatMap((f) => f.favorites.map((x) => ({ vault: f.vault, ausgabe: x.ausgabe, ort: x.ort, betrag: x.betrag }))),
    archive: archive
      .map(open)
      .sort((a, b) => a.archivedAt.localeCompare(b.archivedAt) || (a.created ?? 0) - (b.created ?? 0))
      .map((e) => ({ archivedAt: e.archivedAt, reason: e.reason, vault: e.vault, ausgabe: e.ausgabe, ort: e.ort, betrag: e.betrag, created: e.created ?? null, inExcel: !!e.syncedHash })),
  };
}
