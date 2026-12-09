// DR Portal — Finanza → "Attività in fatturazione": storage.
// Un solo JSON nella libreria del sito (`FinanzaData/fatturazione.json`),
// stesso posto di cassa.json e fiscale.json: capo progetto scelto a mano,
// note sulle attività non fatturate, attività concluse. Le attività stesse
// NON si salvano: si ricostruiscono ogni volta dalle fatture attive.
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
  applicaModifica,
  emptyFatturazioneDb,
  type FatturazioneDb,
  type ModificaFatturazione,
} from "./fatturazione-logic";

const DB_PATH = "FinanzaData/fatturazione.json";

interface DriveItemMeta {
  id?: string;
  ["@microsoft.graph.downloadUrl"]?: string;
}

const oggetto = <T>(v: unknown): Record<string, T> =>
  v && typeof v === "object" && !Array.isArray(v) ? (v as Record<string, T>) : {};

export async function loadFatturazioneDb(): Promise<FatturazioneDb> {
  const cfg = await discoverSharePoint();
  let meta: DriveItemMeta;
  try {
    meta = await withDiscoveryRetry(() =>
      gatewayJson<DriveItemMeta>(`/sites/${cfg.siteId}/drive/root:/${DB_PATH}?$select=id`),
    );
  } catch (err) {
    if (err instanceof SpHttpError && err.status === 404) return emptyFatturazioneDb();
    throw err;
  }
  const metaFull = await withDiscoveryRetry(() =>
    gatewayJson<DriveItemMeta>(`/sites/${cfg.siteId}/drive/items/${meta.id}`),
  );
  const url = metaFull["@microsoft.graph.downloadUrl"];
  if (!url) throw new Error("fatturazione.json: downloadUrl non disponibile da Graph.");
  const res = await fetch(url);
  if (!res.ok) throw new Error(`fatturazione.json: download fallito (${res.status}).`);
  const raw = (await res.json()) as Partial<FatturazioneDb>;
  return {
    ...emptyFatturazioneDb(),
    ...raw,
    versione: Number(raw.versione) || 0,
    capi: oggetto<string>(raw.capi),
    capiClienti: oggetto<string>(raw.capiClienti),
    motivi: oggetto(raw.motivi),
    chiuse: oggetto(raw.chiuse),
  };
}

/** Rilegge il file, applica la modifica e lo riscrive. */
export async function modificaFatturazioneDb(
  mod: ModificaFatturazione,
  utente: string,
): Promise<FatturazioneDb> {
  const cfg = await discoverSharePoint();
  const attuale = await loadFatturazioneDb();
  const adesso = new Date().toISOString();
  const nuovo: FatturazioneDb = {
    ...applicaModifica(attuale, mod, utente, adesso),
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
  logSp(
    "info",
    "fatturazione.save",
    `Attività in fatturazione: ${mod.tipo} (v${nuovo.versione}, ${Object.keys(nuovo.motivi).length} note, ${Object.keys(nuovo.chiuse).length} concluse)`,
  );
  return nuovo;
}
