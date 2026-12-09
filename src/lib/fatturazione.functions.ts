// DR Portal — Finanza → "Attività in fatturazione": server functions.
// Stessa riservatezza del resto di Finanze: amministratore di sistema e
// vista direzione. La nota obbligatoria si controlla anche qui: senza un
// motivo scritto la spunta a mano non si salva.
import { createServerFn } from "@tanstack/react-start";
import { readSessionUser, type ServerSessionUser } from "./auth.server";
import { haVistaDirezione } from "./richieste-logic";
import { loadFatturazioneDb, modificaFatturazioneDb } from "./fatturazione.server";
import type { FatturazioneDb, ModificaFatturazione } from "./fatturazione-logic";

async function utenteFatturazione(): Promise<ServerSessionUser> {
  const me = await readSessionUser();
  if (!me) throw new Error("Sessione assente o scaduta. Effettua di nuovo l'accesso.");
  const ok = me.ruolo === "amministratore_sistema" || haVistaDirezione(me.codice ?? "");
  if (!ok) throw new Error("Sezione riservata alla direzione.");
  return me;
}

const testo = (v: unknown, max: number) =>
  String(v ?? "")
    .trim()
    .slice(0, max);

function valida(input: unknown): ModificaFatturazione {
  const o = (input ?? {}) as Record<string, unknown>;
  const tipo = String(o.tipo ?? "");
  const chiave = testo(o.chiave, 400);
  const mese = testo(o.mese, 7);
  if (tipo === "capoCliente") {
    const clienteKey = testo(o.clienteKey, 200);
    if (!clienteKey) throw new Error("Cliente mancante.");
    return { tipo, clienteKey, capo: testo(o.capo, 60) };
  }
  // La chiave di un'attività è sempre "cliente|firma".
  if (!chiave.includes("|")) throw new Error("Attività mancante.");
  if (tipo === "capo") return { tipo, chiave, capo: testo(o.capo, 60) };
  if (tipo === "riapri") return { tipo, chiave };
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(mese)) throw new Error("Mese non valido.");
  if (tipo === "togli") return { tipo, chiave, mese };
  if (tipo === "motiva")
    return { tipo, chiave, mese, nota: testo(o.nota, 600), conclusa: Boolean(o.conclusa) };
  throw new Error("Modifica non riconosciuta.");
}

export const spFatturazioneGet = createServerFn({ method: "GET" }).handler(
  async (): Promise<FatturazioneDb> => {
    await utenteFatturazione();
    return loadFatturazioneDb();
  },
);

export const spFatturazioneModifica = createServerFn({ method: "POST" })
  .inputValidator((input: { mod: ModificaFatturazione }) => ({ mod: valida(input?.mod) }))
  .handler(async ({ data }): Promise<FatturazioneDb> => {
    const me = await utenteFatturazione();
    return modificaFatturazioneDb(data.mod, `${me.nome} ${me.cognome}`.trim() || me.id);
  });
