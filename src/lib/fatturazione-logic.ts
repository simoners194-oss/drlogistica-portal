// DR Portal — Finanza → "Attività in fatturazione" (Simone 09/12/2026).
// "Una scheda per verificare quali sono le attività da fatturare
// manualmente, divise per capo progetto: su una colonna, quando vengono
// fatturate, si autoflaggano; se non si autoflaggano significa che non le
// abbiamo fatturate e le deve flaggare il capo progetto, inserendo
// obbligatoriamente delle note in cui indica come mai non è ancora presente
// la fattura." Per ora solo le fatture ATTIVE.
//
// Logica pura, senza rete:
//  - l'ATTIVITÀ è una riga di fattura che si ripete: stesso cliente e stessa
//    descrizione una volta tolti il mese, l'anno e le formule di rito
//    ("svolti per vostro ordine e conto", "nel mese di");
//  - il MESE è quello scritto nella riga ("... NEL MESE DI OTTOBRE 2026"), non
//    la data della fattura: Posta Doc fattura febbraio a giugno;
//  - l'attività è ATTESA in un mese quando si ripeteva fino all'ultima volta
//    che è stata fatturata e da allora non sono passati più di sei mesi;
//  - il CAPO PROGETTO parte dal referente scritto nella scheda Fornitori
//    (fornitori dello stesso appalto del cliente) e si cambia dalla scheda.
import {
  collegaNoteCredito,
  fattureEscluse,
  isNotaCredito,
  type FatturaRaw,
} from "./fatture-logic";
import { clienteGroupKey } from "./finanza-logic";
import { parseFornitoreInfo } from "./flussi-logic";

// --- Mesi ---------------------------------------------------------------------

const MESI = [
  "gennaio",
  "febbraio",
  "marzo",
  "aprile",
  "maggio",
  "giugno",
  "luglio",
  "agosto",
  "settembre",
  "ottobre",
  "novembre",
  "dicembre",
] as const;

const senzaAccenti = (s: string) => s.normalize("NFD").replace(/[̀-ͯ]/g, "");

/** Distanza tra due parole, con lo scambio di due lettere vicine che vale 1
 *  ("giungo" per "giugno"). */
function distanza(a: string, b: string): number {
  const n = a.length;
  const m = b.length;
  const d: number[][] = Array.from({ length: n + 1 }, (_, i) => [i, ...Array<number>(m).fill(0)]);
  for (let j = 0; j <= m; j++) d[0][j] = j;
  for (let i = 1; i <= n; i++)
    for (let j = 1; j <= m; j++) {
      const costo = a[i - 1] === b[j - 1] ? 0 : 1;
      d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + costo);
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1])
        d[i][j] = Math.min(d[i][j], d[i - 2][j - 2] + 1);
    }
  return d[n][m];
}

/** Indice del mese (0 = gennaio) se la parola è il nome di un mese, anche con
 *  un refuso; -1 altrimenti. Solo parole intere: "SETTIMO" non è settembre. */
export function meseDiParola(parola: string): number {
  const p = senzaAccenti(parola.toLowerCase());
  if (p.length < 5) return -1;
  const esatto = (MESI as readonly string[]).indexOf(p);
  if (esatto >= 0) return esatto;
  for (let k = 0; k < 12; k++) {
    const m = MESI[k];
    // i refusi solo sui nomi lunghi: "marco" non è marzo.
    if (m.length < 6 || m.slice(0, 2) !== p.slice(0, 2)) continue;
    if (Math.abs(m.length - p.length) > 1) continue;
    if (distanza(p, m) <= 1) return k;
  }
  return -1;
}

/** "2026-10" + n mesi. */
export function meseAdd(ym: string, n: number): string {
  const tot = Number(ym.slice(0, 4)) * 12 + Number(ym.slice(5, 7)) - 1 + n;
  return `${Math.floor(tot / 12)}-${String((tot % 12) + 1).padStart(2, "0")}`;
}

/** Mesi da `a` a `b` (positivo se `b` è dopo). */
export function diffMesi(a: string, b: string): number {
  return (
    Number(b.slice(0, 4)) * 12 +
    Number(b.slice(5, 7)) -
    Number(a.slice(0, 4)) * 12 -
    Number(a.slice(5, 7))
  );
}

/** "2026-10" → "ottobre 2026". */
export function etichettaMese(ym: string): string {
  const i = Number(ym.slice(5, 7)) - 1;
  return i >= 0 && i < 12 ? `${MESI[i]} ${ym.slice(0, 4)}` : ym;
}
/** "2026-10" → "ott". */
export function meseBreve(ym: string): string {
  const i = Number(ym.slice(5, 7)) - 1;
  return i >= 0 && i < 12 ? MESI[i].slice(0, 3) : ym;
}

/** L'anno di un mese scritto senza anno (o con un anno impossibile): quello
 *  che lo mette tra dieci mesi prima e un mese dopo la data della fattura. */
function annoDelMese(mese: number, docYm: string): string {
  const annoDoc = Number(docYm.slice(0, 4));
  for (const a of [annoDoc, annoDoc - 1, annoDoc + 1]) {
    const ym = `${a}-${String(mese + 1).padStart(2, "0")}`;
    const d = diffMesi(docYm, ym);
    if (d >= -10 && d <= 1) return ym;
  }
  return `${annoDoc}-${String(mese + 1).padStart(2, "0")}`;
}

// --- Dalla riga di fattura all'attività --------------------------------------

/** Parole che non distinguono un'attività dall'altra. */
const VUOTE = new Set(
  (
    "A AD AL ALLA ALLE ALLO AI AGLI CON DA DAL DALLA DAI DEL DELLA DELLE DELLO DEI DEGLI DELL DI E ED " +
    "IL LO LA I GLI LE L UN UNA IN NEL NELLA NELLE NELLO NEI O PER SU SUL SULLA TRA FRA " +
    "VOSTRO VS NOSTRO NS NOSTRA ORDINE CONTO SVOLTI SVOLTO SVOLTE SVOLTA MESE MESI PERIODO " +
    "PRESSO SITO SITA CUI NR N RIF ANNO COME ALLEGATO ALLEGATI"
  ).split(" "),
);

const RITO = /\b(?:svolt[ioea]\s+)?per\s+(?:vostro|vs\.?|v\.s\.)\s+ordine\s+e\s+conto\b/gi;
const PRIMA_DEL_MESE =
  /(?:\b(?:nel|nei|del|dei|per\s+il|relativ[oi]\s+al|al)\s+)?\b(?:mese|mesi|periodo)(?:\s+di)?[\s:]*$/i;
/** Un periodo scritto con due date: "01.10.2026 - 31.10.2026", "dal 1/10/26 al 31/10/26". */
const PERIODO =
  /(\d{1,2})[./](\d{1,2})[./](\d{4}|\d{2})\s*(?:-|–|al|a)\s*(\d{1,2})[./](\d{1,2})[./](\d{4}|\d{2})/gi;

export interface VoceFattura {
  /** Chiave della descrizione senza mese: parole che contano, in ordine. */
  firma: string;
  /** Descrizione da mostrare (com'è scritta in fattura, senza mese). */
  etichetta: string;
  /** Mesi di competenza ("2026-10"). */
  mesi: string[];
}

function pulisciEtichetta(s: string): string {
  return s
    .replace(RITO, " ")
    .replace(/\s+/g, " ")
    .replace(/\s+([,.;:])/g, "$1")
    .replace(/^[\s\-–—,.;:·]+|[\s\-–—,;:·]+$/g, "")
    .trim();
}

function firmaDi(etichetta: string): string {
  const parole = senzaAccenti(etichetta)
    .toUpperCase()
    .split(/[^A-Z0-9]+/)
    .filter((p) => p && !/\d/.test(p) && !VUOTE.has(p));
  return [...new Set(parole)].sort().join(" ");
}

/** Una riga di fattura: i mesi che nomina e la descrizione senza i mesi. */
function analizzaRiga(riga: string, docYm: string): VoceFattura {
  const pezzi = [...riga.matchAll(/[A-Za-zÀ-ÿ]+|\d+/g)];
  const tagli: { da: number; a: number }[] = [];
  const mesi: string[] = [];
  for (const p of riga.matchAll(PERIODO)) {
    const ym = (mm: string, aa: string) =>
      `${aa.length === 2 ? `20${aa}` : aa}-${mm.padStart(2, "0")}`;
    const inizio = ym(p[2], p[3]);
    const fine = ym(p[5], p[6]);
    const ok = (x: string) => /^20\d{2}-(0[1-9]|1[0-2])$/.test(x);
    if (!ok(inizio) || !ok(fine) || fine < inizio || diffMesi(inizio, fine) > 11) continue;
    for (let m = inizio; m <= fine; m = meseAdd(m, 1)) mesi.push(m);
    tagli.push({ da: p.index ?? 0, a: (p.index ?? 0) + p[0].length });
  }
  const nelPeriodo = (i: number) => tagli.some((t) => i >= t.da && i < t.a);
  for (let i = 0; i < pezzi.length; i++) {
    if (nelPeriodo(pezzi[i].index ?? 0)) continue;
    const m = meseDiParola(pezzi[i][0]);
    if (m < 0) continue;
    const da = pezzi[i].index ?? 0;
    let a = da + pezzi[i][0].length;
    let ym = "";
    const dopo = pezzi[i + 1];
    if (dopo && /^20\d{2}$/.test(dopo[0]) && /^[\s\-/.,']*$/.test(riga.slice(a, dopo.index ?? a))) {
      a = (dopo.index ?? a) + 4;
      const scritto = `${dopo[0]}-${String(m + 1).padStart(2, "0")}`;
      const d = diffMesi(docYm, scritto);
      // l'anno scritto vale se è credibile (fino a un anno prima, due mesi dopo):
      // "FEBBRAIO 2025" su una fattura di giugno 2026 è un refuso.
      if (d >= -12 && d <= 2) ym = scritto;
    }
    mesi.push(ym || annoDelMese(m, docYm));
    tagli.push({ da, a });
  }
  let testo = riga;
  for (const t of [...tagli].sort((x, y) => y.da - x.da)) {
    const prima = testo
      .slice(0, t.da)
      .replace(/\bdal\s*$/i, "")
      .replace(PRIMA_DEL_MESE, "")
      .replace(/\s+(?:e|ed|di|-|–)\s*$/i, " ");
    testo = `${prima} ${testo.slice(t.a)}`;
  }
  const etichetta = pulisciEtichetta(testo);
  return { firma: firmaDi(etichetta), etichetta, mesi: [...new Set(mesi)].sort() };
}

/** Il mese di una fattura che non lo scrive: quello messo a mano in
 *  classificazione, altrimenti la regola del giorno 15 (fino al 15 = mese prima). */
function meseSenzaTesto(f: Pick<FatturaRaw, "dataDocumento" | "meseCompetenza">): string {
  const docYm = f.dataDocumento.slice(0, 7);
  const dich = (f.meseCompetenza ?? "").trim();
  if (/^\d{4}-(0[1-9]|1[0-2])$/.test(dich)) return dich;
  for (const p of dich.split(/[^A-Za-zÀ-ÿ]+/)) {
    const m = meseDiParola(p);
    if (m >= 0) return annoDelMese(m, docYm);
  }
  return Number(f.dataDocumento.slice(8, 10)) <= 15 ? meseAdd(docYm, -1) : docYm;
}

/** Le voci di una fattura: una per riga che nomina un mese; le righe senza
 *  mese accanto a quelle col mese sono dettagli ("NOTIFICHE", "BONUS") e non
 *  fanno attività. Senza nessun mese scritto vale la prima riga. */
export function vociDiFattura(
  f: Pick<FatturaRaw, "dataDocumento" | "oggetto" | "causaleDoc" | "meseCompetenza">,
): VoceFattura[] {
  const docYm = f.dataDocumento.slice(0, 7);
  const testo = (f.oggetto || f.causaleDoc || "").trim();
  const righe = testo
    .split(/\s+·\s+/)
    .map((r) => r.trim())
    .filter(Boolean);
  const analizzate = righe.map((r) => analizzaRiga(r, docYm));
  const conMese = analizzate.filter((v) => v.mesi.length > 0);
  if (conMese.length === 0) {
    const prima = analizzate[0];
    return [
      {
        firma: prima?.firma || "-",
        etichetta: prima?.etichetta || "",
        mesi: [meseSenzaTesto(f)],
      },
    ];
  }
  const perFirma = new Map<string, VoceFattura>();
  for (const v of conMese) {
    const firma = v.firma || "-";
    const g = perFirma.get(firma);
    if (g) g.mesi = [...new Set([...g.mesi, ...v.mesi])].sort();
    else perFirma.set(firma, { ...v, firma });
  }
  return [...perFirma.values()];
}

// --- Le attività dallo storico ------------------------------------------------

export interface DocAttivita {
  nomeFile: string;
  numero: string;
  data: string;
  imponibile: number;
  nc: boolean;
  /** Fattura stornata per intero da una nota di credito dello stesso mese
   *  (o la nota che la storna): non conta come fatturato. */
  annullata: boolean;
  /** Quante attività e mesi diversi porta la fattura: più di uno =
   *  l'imponibile è di tutta la fattura, non di questa attività. */
  voci: number;
}

export interface Attivita {
  /** `chiave cliente|firma`: è la chiave con cui si salvano capo e note. */
  chiave: string;
  clienteKey: string;
  cliente: string;
  etichetta: string;
  /** Mese di competenza → documenti. */
  mesi: Record<string, DocAttivita[]>;
  /** Mesi con almeno una fattura buona, in ordine. */
  fatturati: string[];
}

/** Due descrizioni uguali a meno di un refuso in una parola ("SERVIZII"). */
function stessaFirma(a: string, b: string): boolean {
  if (a === b) return true;
  const pa = a.split(" ");
  const pb = b.split(" ");
  if (pa.length !== pb.length) return false;
  const soloA = pa.filter((p) => !pb.includes(p));
  const soloB = pb.filter((p) => !pa.includes(p));
  if (soloA.length !== 1 || soloB.length !== 1) return false;
  const [x, y] = [soloA[0], soloB[0]];
  return x.length >= 5 && y.length >= 5 && distanza(x, y) <= 1;
}

/** Chiave del cliente: la stessa di Resoconto e Flussi. */
export function chiaveCliente(nome: string): string {
  return clienteGroupKey(nome) || nome.trim().toLowerCase();
}

/** Tutte le attività fatturate, dalle fatture attive in archivio. */
export function costruisciAttivita(fatture: readonly FatturaRaw[]): Attivita[] {
  const escluse = fattureEscluse(fatture);
  const emesse = fatture
    .filter(
      (f) =>
        f.direzione === "Emessa" &&
        !escluse.has(f.nomeFile) &&
        /^\d{4}-\d{2}-\d{2}/.test(f.dataDocumento),
    )
    .sort(
      (a, b) =>
        a.dataDocumento.localeCompare(b.dataDocumento) || a.nomeFile.localeCompare(b.nomeFile),
    );
  // Storni dichiarati: la nota di credito cita la fattura ("STORNO TOTALE NS
  // FATTURA 277") e ne copre tutto l'importo. La fattura non conta, e la nota
  // è già spesa: non deve stornarne un'altra uguale più sotto.
  const stornate = new Set<string>();
  const noteSpese = new Set<string>();
  const perNome = new Map(emesse.map((f) => [f.nomeFile, f]));
  for (const [nomeFile, nc] of collegaNoteCredito(fatture, escluse)) {
    const f = perNome.get(nomeFile);
    if (!f || nc.importo < Math.abs(f.totale) - 0.01) continue;
    stornate.add(nomeFile);
    for (const numero of nc.numeri)
      noteSpese.add(`${chiaveCliente(f.cliente)}|${numero.trim().toLowerCase()}`);
  }
  const per = new Map<string, Attivita>();
  // per cliente: le firme già viste, in ordine di comparsa (la prima è quella buona)
  const firmeCliente = new Map<string, string[]>();
  for (const f of emesse) {
    const clienteKey = chiaveCliente(f.cliente);
    const eNota = isNotaCredito(f.tipoDocumento) || f.imponibile < 0;
    const giaStornata = eNota
      ? noteSpese.has(`${clienteKey}|${f.numero.trim().toLowerCase()}`)
      : stornate.has(f.nomeFile);
    const voci = vociDiFattura(f);
    const quante = voci.reduce((n, v) => n + v.mesi.length, 0);
    const viste = firmeCliente.get(clienteKey) ?? [];
    firmeCliente.set(clienteKey, viste);
    for (const v of voci) {
      let firma = viste.find((x) => stessaFirma(x, v.firma));
      if (!firma) {
        firma = v.firma;
        viste.push(firma);
      }
      const chiave = `${clienteKey}|${firma}`;
      let a = per.get(chiave);
      if (!a) {
        a = {
          chiave,
          clienteKey,
          cliente: f.cliente,
          etichetta: v.etichetta,
          mesi: {},
          fatturati: [],
        };
        per.set(chiave, a);
      }
      // nome e descrizione: quelli dell'ultima fattura
      a.cliente = f.cliente;
      if (v.etichetta) a.etichetta = v.etichetta;
      for (const m of v.mesi)
        (a.mesi[m] ??= []).push({
          nomeFile: f.nomeFile,
          numero: f.numero,
          data: f.dataDocumento.slice(0, 10),
          imponibile: Math.round(f.imponibile * 100) / 100,
          nc: eNota,
          annullata: giaStornata,
          voci: quante,
        });
    }
  }
  for (const a of per.values()) {
    for (const docs of Object.values(a.mesi)) {
      for (const nc of docs) {
        if (!nc.nc || nc.annullata) continue;
        const stornata = docs.find(
          (d) =>
            !d.nc &&
            !d.annullata &&
            d.data <= nc.data &&
            Math.abs(d.imponibile + nc.imponibile) < 0.005,
        );
        if (stornata) {
          stornata.annullata = true;
          nc.annullata = true;
        }
      }
    }
    a.fatturati = Object.keys(a.mesi)
      .filter((m) => a.mesi[m].some((d) => !d.nc && !d.annullata))
      .sort();
  }
  return [...per.values()];
}

/** Mesi senza fatture dopo i quali un'attività non si aspetta più. */
export const FINESTRA_ATTESA = 6;

/** L'attività era attesa in quel mese? Sì se, all'ultima volta che è stata
 *  fatturata prima di quel mese, si ripeteva (due mesi negli ultimi tre, o tre
 *  negli ultimi sei) e da allora non sono passati più di sei mesi. */
export function attesaNelMese(a: Pick<Attivita, "fatturati">, mese: string): boolean {
  const prima = a.fatturati.filter((m) => m < mese);
  if (prima.length === 0) return false;
  const ultimo = prima[prima.length - 1];
  if (diffMesi(ultimo, mese) > FINESTRA_ATTESA) return false;
  const in3 = prima.filter((m) => diffMesi(m, ultimo) <= 2).length;
  const in6 = prima.filter((m) => diffMesi(m, ultimo) <= 5).length;
  return in3 >= 2 || in6 >= 3;
}

// --- Quello che si salva --------------------------------------------------------

export interface MotivoFatturazione {
  /** La nota obbligatoria: perché la fattura non c'è. */
  n: string;
  /** Chi l'ha scritta e quando. */
  da: string;
  il: string;
}

export interface ChiusuraAttivita {
  /** Primo mese in cui l'attività non si aspetta più ("2026-12"). */
  dal: string;
  da: string;
  il: string;
}

export interface FatturazioneDb {
  versione: number;
  /** Chiave attività → capo progetto scelto a mano. */
  capi: Record<string, string>;
  /** Chiave cliente → capo progetto di tutte le sue attività (vale dove
   *  l'attività non ne ha uno suo). */
  capiClienti: Record<string, string>;
  /** `mese|chiave attività` → nota del capo progetto. */
  motivi: Record<string, MotivoFatturazione>;
  /** Chiave attività → attività conclusa. */
  chiuse: Record<string, ChiusuraAttivita>;
  aggiornatoIl?: string;
  aggiornatoDa?: string;
}

export const emptyFatturazioneDb = (): FatturazioneDb => ({
  versione: 0,
  capi: {},
  capiClienti: {},
  motivi: {},
  chiuse: {},
});

/** Lunghezza minima della nota: "ok" non spiega niente. */
export const NOTA_MIN = 10;
export const NOTA_MAX = 400;

export const chiaveMotivo = (mese: string, chiave: string) => `${mese}|${chiave}`;

/** Le modifiche che la scheda manda al server, una alla volta: così due
 *  persone che lavorano insieme non si sovrascrivono. */
export type ModificaFatturazione =
  | { tipo: "capo"; chiave: string; capo: string }
  | { tipo: "capoCliente"; clienteKey: string; capo: string }
  | { tipo: "motiva"; chiave: string; mese: string; nota: string; conclusa: boolean }
  | { tipo: "togli"; chiave: string; mese: string }
  | { tipo: "riapri"; chiave: string };

/** Applica una modifica al db (pura: il server la usa dopo aver riletto il
 *  file). Lancia un errore con la frase da mostrare se la modifica non va. */
export function applicaModifica(
  db: FatturazioneDb,
  mod: ModificaFatturazione,
  utente: string,
  adesso: string,
): FatturazioneDb {
  const out: FatturazioneDb = {
    ...db,
    capi: { ...db.capi },
    capiClienti: { ...db.capiClienti },
    motivi: { ...db.motivi },
    chiuse: { ...db.chiuse },
  };
  if (mod.tipo === "capo") {
    const capo = mod.capo.trim().slice(0, 60);
    if (capo) out.capi[mod.chiave] = capo;
    else delete out.capi[mod.chiave];
    return out;
  }
  if (mod.tipo === "capoCliente") {
    // tutto il cliente a un capo: le scelte sulle singole attività si tolgono
    const capo = mod.capo.trim().slice(0, 60);
    if (!mod.clienteKey) throw new Error("Cliente mancante.");
    if (capo) out.capiClienti[mod.clienteKey] = capo;
    else delete out.capiClienti[mod.clienteKey];
    for (const k of Object.keys(out.capi))
      if (k.startsWith(`${mod.clienteKey}|`)) delete out.capi[k];
    return out;
  }
  if (mod.tipo === "riapri") {
    delete out.chiuse[mod.chiave];
    return out;
  }
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(mod.mese)) throw new Error("Mese non valido.");
  const k = chiaveMotivo(mod.mese, mod.chiave);
  if (mod.tipo === "togli") {
    delete out.motivi[k];
    // la chiusura fatta insieme a questa nota se ne va con lei
    if (out.chiuse[mod.chiave]?.dal === meseAdd(mod.mese, 1)) delete out.chiuse[mod.chiave];
    return out;
  }
  const nota = mod.nota.trim().replace(/\s+/g, " ").slice(0, NOTA_MAX);
  if (nota.length < NOTA_MIN)
    throw new Error(
      `La nota è obbligatoria: scrivi perché la fattura non c'è (almeno ${NOTA_MIN} caratteri).`,
    );
  out.motivi[k] = { n: nota, da: utente, il: adesso };
  if (mod.conclusa) out.chiuse[mod.chiave] = { dal: meseAdd(mod.mese, 1), da: utente, il: adesso };
  else if (out.chiuse[mod.chiave]?.dal === meseAdd(mod.mese, 1)) delete out.chiuse[mod.chiave];
  return out;
}

// --- Il capo progetto dalla scheda Fornitori -----------------------------------

const RADICI_GENERICHE = /^(ufficio|italia|costi|generale|generali|sede|varie|altro|tutti)$/;
const compatta = (s: string) =>
  senzaAccenti(s)
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "");

/** La parola che lega un appalto a un cliente: la prima del nome dell'appalto
 *  ("Univex Savona" → "univex"; "MS Express Trasporti" → "msexpress"). */
function radiceAppalto(appalto: string): string {
  const parole = senzaAccenti(appalto)
    .toLowerCase()
    .split(/[^a-z0-9]+/)
    .filter(Boolean);
  let r = parole[0] ?? "";
  if (r.length < 3 && parole[1]) r += parole[1];
  return r.length >= 4 && !RADICI_GENERICHE.test(r) ? r : "";
}

/** Dal referente scritto sui fornitori (scheda Fornitori: righe FlussiCassa
 *  genere "fornitore") al capo progetto di un cliente: il referente più
 *  frequente tra i fornitori che lavorano sull'appalto di quel cliente. */
export function capiDaFornitori(
  righe: readonly { genere: string; note?: string | null }[],
): (cliente: string) => string {
  const legami: { radice: string; referente: string }[] = [];
  for (const r of righe) {
    if (r.genere !== "fornitore") continue;
    const info = parseFornitoreInfo(r.note);
    const radice = radiceAppalto(info.appalto ?? "");
    if (radice && info.referente) legami.push({ radice, referente: info.referente });
  }
  const memo = new Map<string, string>();
  return (cliente) => {
    const c = compatta(cliente);
    const gia = memo.get(c);
    if (gia !== undefined) return gia;
    const conta = new Map<string, number>();
    for (const l of legami)
      if (c.includes(l.radice)) conta.set(l.referente, (conta.get(l.referente) ?? 0) + 1);
    let capo = "";
    let n = 0;
    for (const [ref, k] of [...conta].sort((a, b) => a[0].localeCompare(b[0], "it")))
      if (k > n) [capo, n] = [ref, k];
    memo.set(c, capo);
    return capo;
  };
}

// --- Le righe del mese ----------------------------------------------------------

export type StatoRiga = "fatturata" | "motivata" | "da_verificare";
export type StatoStoria = "fatturata" | "motivata" | "mancante" | "nessuna";

export interface RigaFatturazione {
  chiave: string;
  clienteKey: string;
  cliente: string;
  etichetta: string;
  /** Capo progetto che vale: scelto sull'attività, altrimenti sul cliente,
   *  altrimenti quello della scheda Fornitori. */
  capo: string;
  /** Quello della scheda Fornitori ("" se il cliente non ha un appalto lì). */
  capoAuto: string;
  capoAMano: boolean;
  /** Il capo è scelto proprio su questa attività (non su tutto il cliente). */
  capoSuo: boolean;
  stato: StatoRiga;
  /** Era attesa (si ripete): false = fattura occasionale del mese. */
  attesa: boolean;
  /** Documenti del mese: fatture buone, stornate e note di credito. */
  docs: DocAttivita[];
  motivo?: MotivoFatturazione;
  conclusa?: ChiusuraAttivita;
  /** Ultimo mese fatturato prima di questo ("" se mai) e la sua fattura. */
  ultimoMese: string;
  ultimaFattura?: DocAttivita;
  /** Gli ultimi sei mesi, questo compreso. */
  storia: { mese: string; stato: StatoStoria }[];
}

function statoDelMese(a: Attivita, mese: string, db: FatturazioneDb): StatoStoria {
  if (a.fatturati.includes(mese)) return "fatturata";
  if (db.motivi[chiaveMotivo(mese, a.chiave)]) return "motivata";
  const chiusa = db.chiuse[a.chiave];
  if (chiusa && chiusa.dal <= mese) return "nessuna";
  return attesaNelMese(a, mese) ? "mancante" : "nessuna";
}

/** Le righe della scheda per un mese: le attività attese, più quelle
 *  fatturate o motivate in quel mese. In ordine di cliente e descrizione:
 *  una riga non cambia posto quando la si spunta. */
export function righeDelMese(
  attivita: readonly Attivita[],
  mese: string,
  db: FatturazioneDb,
  capoAuto: (cliente: string) => string,
): RigaFatturazione[] {
  const out: RigaFatturazione[] = [];
  for (const a of attivita) {
    const s = statoDelMese(a, mese, db);
    if (s === "nessuna") continue;
    const auto = capoAuto(a.cliente);
    const aMano = db.capi[a.chiave] || db.capiClienti[a.clienteKey] || "";
    const prima = a.fatturati.filter((m) => m < mese);
    const ultimoMese = prima.length ? prima[prima.length - 1] : "";
    const buone = ultimoMese ? a.mesi[ultimoMese].filter((d) => !d.nc && !d.annullata) : [];
    out.push({
      chiave: a.chiave,
      clienteKey: a.clienteKey,
      cliente: a.cliente,
      etichetta: a.etichetta || "(senza descrizione)",
      capo: aMano || auto,
      capoAuto: auto,
      capoAMano: Boolean(aMano),
      capoSuo: Boolean(db.capi[a.chiave]),
      stato: s === "fatturata" ? "fatturata" : s === "motivata" ? "motivata" : "da_verificare",
      attesa: attesaNelMese(a, mese),
      docs: a.mesi[mese] ?? [],
      motivo: db.motivi[chiaveMotivo(mese, a.chiave)],
      conclusa: db.chiuse[a.chiave],
      ultimoMese,
      ultimaFattura: buone[buone.length - 1],
      storia: Array.from({ length: 6 }, (_, i) => {
        const m = meseAdd(mese, i - 5);
        return { mese: m, stato: statoDelMese(a, m, db) };
      }),
    });
  }
  return out.sort(
    (x, y) =>
      x.cliente.localeCompare(y.cliente, "it") || x.etichetta.localeCompare(y.etichetta, "it"),
  );
}

export interface GruppoCapo {
  capo: string;
  righe: RigaFatturazione[];
  fatturate: number;
  motivate: number;
  daVerificare: number;
}

/** Le righe divise per capo progetto, in ordine di nome; chi non ha un capo
 *  finisce in fondo, nel gruppo senza nome (capo = ""). */
export function gruppiPerCapo(righe: readonly RigaFatturazione[]): GruppoCapo[] {
  const per = new Map<string, GruppoCapo>();
  for (const r of righe) {
    let g = per.get(r.capo);
    if (!g) {
      g = { capo: r.capo, righe: [], fatturate: 0, motivate: 0, daVerificare: 0 };
      per.set(r.capo, g);
    }
    g.righe.push(r);
    if (r.stato === "fatturata") g.fatturate++;
    else if (r.stato === "motivata") g.motivate++;
    else g.daVerificare++;
  }
  return [...per.values()].sort((a, b) =>
    !a.capo ? 1 : !b.capo ? -1 : a.capo.localeCompare(b.capo, "it"),
  );
}

// ---------------------------------------------------------------------------
// Le ultime fatture di un cliente, come stanno in archivio (cioè su Aruba)
// ---------------------------------------------------------------------------

/** Un'attività trovata dentro una fattura, col mese a cui si riferisce. */
export interface VoceDiCliente {
  chiave: string;
  etichetta: string;
  mese: string;
}

export interface FatturaDiCliente<T extends FatturaRaw = FatturaRaw> {
  f: T;
  nc: boolean;
  /** Stornata per intero da una nota di credito (o la nota che la storna). */
  annullata: boolean;
  /** Fuori dal conto delle attività: scartata, doppione, senza data. */
  esclusa: boolean;
  voci: VoceDiCliente[];
}

/** Tutte le fatture attive di un cliente presenti in archivio, dalla più
 *  recente (Simone 09/12/2026: "quando clicco sul nome compaiono le ultime
 *  fatture presenti su Aruba"). Ogni fattura porta le attività e i mesi che
 *  il portale ci ha letto dentro. */
export function fattureDelCliente<T extends FatturaRaw>(
  fatture: readonly T[],
  attivita: readonly Attivita[],
  clienteKey: string,
): FatturaDiCliente<T>[] {
  const info = new Map<string, { buone: number; voci: VoceDiCliente[] }>();
  for (const a of attivita) {
    if (a.clienteKey !== clienteKey) continue;
    for (const [mese, docs] of Object.entries(a.mesi))
      for (const d of docs) {
        let i = info.get(d.nomeFile);
        if (!i) {
          i = { buone: 0, voci: [] };
          info.set(d.nomeFile, i);
        }
        if (!d.annullata) i.buone++;
        i.voci.push({ chiave: a.chiave, etichetta: a.etichetta, mese });
      }
  }
  return fatture
    .filter((f) => f.direzione === "Emessa" && chiaveCliente(f.cliente) === clienteKey)
    .map((f) => {
      const i = info.get(f.nomeFile);
      return {
        f,
        nc: isNotaCredito(f.tipoDocumento) || f.imponibile < 0,
        annullata: i ? i.buone === 0 : false,
        esclusa: !i,
        voci: [...(i?.voci ?? [])].sort(
          (x, y) => x.mese.localeCompare(y.mese) || x.etichetta.localeCompare(y.etichetta, "it"),
        ),
      };
    })
    .sort(
      (a, b) =>
        b.f.dataDocumento.localeCompare(a.f.dataDocumento) ||
        b.f.numero.localeCompare(a.f.numero, "it", { numeric: true }) ||
        b.f.nomeFile.localeCompare(a.f.nomeFile),
    );
}
