// DR Portal — Finanza → "Utenze telefoniche": server functions.
// Stessa riservatezza del resto di Finanze: amministratore di sistema e
// vista direzione. Quello che arriva dal browser si ricontrolla qui riga per
// riga: l'elenco incollato passa da `pulisciRiga` prima di essere salvato.
import { createServerFn } from "@tanstack/react-start";
import { readSessionUser, type ServerSessionUser } from "./auth.server";
import { haVistaDirezione } from "./richieste-logic";
import { loadUtenzeDb, modificaUtenzeDb } from "./utenze.server";
import {
  MAX_NOTA,
  MAX_PERIODO,
  MAX_RIGHE,
  MAX_SEDE,
  MAX_UTENTE,
  pulisciRiga,
  type ModificaUtenze,
  type RigaUtenza,
  type UtenzeDb,
} from "./utenze-logic";

async function utenteUtenze(): Promise<ServerSessionUser> {
  const me = await readSessionUser();
  if (!me) throw new Error("Sessione assente o scaduta. Effettua di nuovo l'accesso.");
  const ok = me.ruolo === "amministratore_sistema" || haVistaDirezione(me.codice ?? "");
  if (!ok) throw new Error("Sezione riservata alla direzione.");
  return me;
}

const testo = (v: unknown, max: number) =>
  String(v ?? "")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, max);

function valida(input: unknown): ModificaUtenze {
  const o = (input ?? {}) as Record<string, unknown>;
  const tipo = String(o.tipo ?? "");
  if (tipo === "periodo") return { tipo, periodo: testo(o.periodo, MAX_PERIODO) };
  if (tipo === "sede") {
    const id = testo(o.id, 140);
    if (!id) throw new Error("Utenza mancante.");
    return { tipo, id, sede: testo(o.sede, MAX_SEDE) };
  }
  if (tipo === "riga") {
    const id = testo(o.id, 140);
    if (!id) throw new Error("Utenza mancante.");
    return {
      tipo,
      id,
      utente: testo(o.utente, MAX_UTENTE),
      sede: testo(o.sede, MAX_SEDE),
      nota: testo(o.nota, MAX_NOTA),
      nota2: testo(o.nota2, MAX_NOTA),
    };
  }
  if (tipo === "carica") {
    const arrivate = Array.isArray(o.righe) ? o.righe : [];
    if (arrivate.length > MAX_RIGHE)
      throw new Error(`Troppe righe: al massimo ${MAX_RIGHE} utenze per elenco.`);
    const visti = new Set<string>();
    const righe: RigaUtenza[] = [];
    for (const v of arrivate) {
      const r = pulisciRiga(v);
      if (!r || visti.has(r.id)) continue;
      visti.add(r.id);
      righe.push(r);
    }
    if (!righe.length) throw new Error("Nessuna utenza riconosciuta nell'elenco incollato.");
    const tot = Number(o.totaleFoglio);
    return {
      tipo,
      righe,
      periodo: testo(o.periodo, MAX_PERIODO),
      totaleFoglio:
        o.totaleFoglio != null && Number.isFinite(tot) && tot > 0 && tot < 1_000_000
          ? Math.round(tot * 100) / 100
          : null,
    };
  }
  throw new Error("Modifica non riconosciuta.");
}

export const spUtenzeGet = createServerFn({ method: "GET" }).handler(
  async (): Promise<UtenzeDb> => {
    await utenteUtenze();
    return loadUtenzeDb();
  },
);

export const spUtenzeModifica = createServerFn({ method: "POST" })
  .inputValidator((input: { mod: ModificaUtenze }) => ({ mod: valida(input?.mod) }))
  .handler(async ({ data }): Promise<UtenzeDb> => {
    const me = await utenteUtenze();
    return modificaUtenzeDb(data.mod, `${me.nome} ${me.cognome}`.trim() || me.id);
  });
