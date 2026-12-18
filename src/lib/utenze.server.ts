// DR Portal — Finanza → "Utenze telefoniche": storage.
// Un solo JSON nella libreria del sito (`FinanzaData/utenze.json`), stesso
// posto di cassa.json e fatturazione.json: l'elenco dei numeri con chi li
// usa, i costi e le note. Numeri e nomi stanno SOLO qui, mai nel codice.
// Le modifiche arrivano una alla volta e si applicano al file riletto in
// quel momento: due persone sulla scheda non si sovrascrivono le note.
import {
  discoverSharePoint,
  gatewayJson,
  withDiscoveryRetry,
  logSp,
  SpHttpError,
} from "./sharepoint.server";
import {
  applicaModificaUtenze,
  emptyUtenzeDb,
  pulisciRiga,
  type ModificaUtenze,
  type RigaUtenza,
  type UtenzeDb,
} from "./utenze-logic";

const DB_PATH = "FinanzaData/utenze.json";

interface DriveItemMeta {
  id?: string;
  ["@microsoft.graph.downloadUrl"]?: string;
}

export async function loadUtenzeDb(): Promise<UtenzeDb> {
  const cfg = await discoverSharePoint();
  let meta: DriveItemMeta;
  try {
    meta = await withDiscoveryRetry(() =>
      gatewayJson<DriveItemMeta>(`/sites/${cfg.siteId}/drive/root:/${DB_PATH}?$select=id`),
    );
  } catch (err) {
    if (err instanceof SpHttpError && err.status === 404) return emptyUtenzeDb();
    throw err;
  }
  const metaFull = await withDiscoveryRetry(() =>
    gatewayJson<DriveItemMeta>(`/sites/${cfg.siteId}/drive/items/${meta.id}`),
  );
  const url = metaFull["@microsoft.graph.downloadUrl"];
  if (!url) throw new Error("utenze.json: downloadUrl non disponibile da Graph.");
  const res = await fetch(url);
  if (!res.ok) throw new Error(`utenze.json: download fallito (${res.status}).`);
  const raw = (await res.json()) as Partial<UtenzeDb>;
  const totaleFoglio = Number(raw.totaleFoglio);
  return {
    ...emptyUtenzeDb(),
    versione: Number(raw.versione) || 0,
    aggiornatoIl: raw.aggiornatoIl ? String(raw.aggiornatoIl) : undefined,
    aggiornatoDa: raw.aggiornatoDa ? String(raw.aggiornatoDa) : undefined,
    caricatoIl: raw.caricatoIl ? String(raw.caricatoIl) : undefined,
    caricatoDa: raw.caricatoDa ? String(raw.caricatoDa) : undefined,
    periodo: String(raw.periodo ?? ""),
    righe: (Array.isArray(raw.righe) ? raw.righe : [])
      .map(pulisciRiga)
      .filter((r): r is RigaUtenza => r != null),
    totaleFoglio: raw.totaleFoglio != null && Number.isFinite(totaleFoglio) ? totaleFoglio : null,
  };
}

/** Rilegge il file, applica la modifica e lo riscrive. */
export async function modificaUtenzeDb(mod: ModificaUtenze, utente: string): Promise<UtenzeDb> {
  const cfg = await discoverSharePoint();
  const attuale = await loadUtenzeDb();
  const adesso = new Date().toISOString();
  const nuovo: UtenzeDb = {
    ...applicaModificaUtenze(attuale, mod, utente, adesso),
    versione: (attuale.versione ?? 0) + 1,
    aggiornatoIl: adesso,
    aggiornatoDa: utente,
  };
  await withDiscoveryRetry(() =>
    gatewayJson(`/sites/${cfg.siteId}/drive/root:/${DB_PATH}:/content`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(nuovo),
    }),
  );
  // Nel registro solo il conto delle righe: niente numeri e niente nomi.
  logSp(
    "info",
    "utenze.save",
    `Utenze telefoniche: ${mod.tipo} (v${nuovo.versione}, ${nuovo.righe.length} righe)`,
  );
  return nuovo;
}
