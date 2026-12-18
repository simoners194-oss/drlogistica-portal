// DR Portal — Finanza → "Utenze telefoniche": logica pura (Simone 18/12/2026:
// "mi prepari una pagina con le utenze telefoniche", da mettere sul portale).
// L'elenco è quello del foglio Excel dell'ufficio: una riga per numero, con
// chi lo usa, le due voci di costo, l'IVA, il totale, le note e la rata. Si
// carica INCOLLANDO la tabella copiata da Excel, così numeri e nomi stanno
// solo nell'archivio del sito e mai nel codice. Quattro blocchi:
//   attiva     linea mobile che paga il canone
//   nonAttiva  numero mobile che paga solo la rata di attivazione
//   apparati   telefoni comprati a rate (la riga non ha un numero)
//   fisso      linea fissa
// Dalla 1.130.1 ogni riga ha anche la SEDE (Simone 18/12/2026: "aggiungi la
// colonna della sede"): nel foglio dell'ufficio non c'e, si sceglie dal
// portale e resta scritta anche quando si incolla un elenco nuovo.
// Niente React e niente rete: le stesse funzioni girano nel browser (lettura
// dell'incolla, totali) e sul server (controllo di quello che arriva).

export type TipoUtenza = "attiva" | "nonAttiva" | "apparati" | "fisso";
export const TIPI_UTENZA: readonly TipoUtenza[] = ["attiva", "nonAttiva", "apparati", "fisso"];

export interface RigaUtenza {
  /** Il numero (solo cifre); per gli apparati una chiave fatta dalla descrizione. */
  id: string;
  tipo: TipoUtenza;
  /** Numero di telefono senza spazi; per gli apparati la descrizione. */
  numero: string;
  /** Chi lo usa. Vuoto = da identificare (nel foglio "???"). */
  utente: string;
  /** A quale ufficio o appalto appartiene. Vuoto = non ancora scritta. */
  sede: string;
  voce: string;
  importo: number;
  voce2: string;
  importo2: number;
  iva: number;
  totale: number;
  nota: string;
  nota2: string;
  /** Com'è scritta nel foglio: "17 di 24". */
  rata: string;
}

export interface UtenzeDb {
  versione: number;
  aggiornatoIl?: string;
  aggiornatoDa?: string;
  /** Scritta libera: a quali fatture si riferisce l'elenco. */
  periodo: string;
  righe: RigaUtenza[];
  /** Il totale scritto in fondo al foglio incollato, se c'era. */
  totaleFoglio: number | null;
  /** Quando e da chi è stato incollato l'elenco. */
  caricatoIl?: string;
  caricatoDa?: string;
}

export type ModificaUtenze =
  | { tipo: "carica"; righe: RigaUtenza[]; periodo: string; totaleFoglio: number | null }
  | { tipo: "riga"; id: string; utente: string; sede: string; nota: string; nota2: string }
  | { tipo: "sede"; id: string; sede: string }
  | { tipo: "periodo"; periodo: string };

export const MAX_RIGHE = 400;
export const MAX_UTENTE = 60;
export const MAX_SEDE = 40;
/** Le sedi proposte nella tendina; le altre si scrivono a mano. */
export const SEDI_UTENZE: readonly string[] = ["Ufficio Fiano Romano", "Ufficio Milano"];
export const MAX_NOTA = 300;
export const MAX_PERIODO = 80;

export function emptyUtenzeDb(): UtenzeDb {
  return { versione: 0, periodo: "", righe: [], totaleFoglio: null };
}

const cent = (n: number) => Math.round(n * 100);
const euro = (c: number) => c / 100;
const pulito = (v: unknown, max: number) =>
  String(v ?? "")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, max);

/** "17,99 €", " -   € ", "1.234,50", "47,85", "17.99" → numero a due decimali. */
export function leggiImporto(v: unknown): number {
  let s = String(v ?? "").replace(/[€\s\u00a0\u202f]/g, "");
  if (!s || /^-+$/.test(s)) return 0;
  const negativo = s.startsWith("-") || /^\(.*\)$/.test(s);
  s = s.replace(/[()+-]/g, "");
  if (s.includes(",")) s = s.replace(/\./g, "").replace(",", ".");
  else if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, "");
  const n = Number(s);
  if (!Number.isFinite(n)) return 0;
  return ((negativo ? -1 : 1) * Math.round(n * 100)) / 100;
}

const soloCifre = (s: string) => s.replace(/[\s./()-]/g, "");
const eNumero = (s: string) => /^\+?\d{6,15}$/.test(soloCifre(s));
/** "???", "?", "-" nel foglio vogliono dire che non si sa chi è. */
const eIgnoto = (s: string) => /^[?\-–—.\s]*$/.test(s);

/** "24 di 24": l'ultima rata, dal mese dopo la voce non c'è più. */
export function rataFinita(rata: string): boolean {
  const m = rata.trim().match(/^(\d+)\s*(?:di|su|\/)\s*(\d+)$/i);
  return !!m && Number(m[2]) > 0 && Number(m[1]) >= Number(m[2]);
}

/** Come si legge a schermo: 335 7573273. Il fisso resta com'è. */
export function numeroLeggibile(r: Pick<RigaUtenza, "tipo" | "numero">): string {
  if (r.tipo === "apparati") return r.numero;
  if (/^3\d{8,9}$/.test(r.numero)) return `${r.numero.slice(0, 3)} ${r.numero.slice(3)}`;
  return r.numero;
}

/** Una riga arrivata da fuori (incolla, server, file): la rende sicura o la scarta. */
export function pulisciRiga(v: unknown): RigaUtenza | null {
  if (!v || typeof v !== "object") return null;
  const o = v as Record<string, unknown>;
  const tipo = TIPI_UTENZA.find((x) => x === o.tipo);
  const numero = pulito(o.numero, 120);
  const id = pulito(o.id, 140);
  if (!tipo || !numero || !id) return null;
  const num = (x: unknown) => {
    const n = typeof x === "number" ? x : leggiImporto(x);
    return Number.isFinite(n) && Math.abs(n) < 1_000_000 ? Math.round(n * 100) / 100 : 0;
  };
  return {
    id,
    tipo,
    numero,
    utente: pulito(o.utente, MAX_UTENTE),
    sede: pulito(o.sede, MAX_SEDE),
    voce: pulito(o.voce, 80),
    importo: num(o.importo),
    voce2: pulito(o.voce2, 80),
    importo2: num(o.importo2),
    iva: num(o.iva),
    totale: num(o.totale),
    nota: pulito(o.nota, MAX_NOTA),
    nota2: pulito(o.nota2, MAX_NOTA),
    rata: pulito(o.rata, 30),
  };
}

// ---------------------------------------------------------------------------
// Lettura della tabella incollata da Excel
// ---------------------------------------------------------------------------

interface Colonne {
  attive: number;
  numero: number;
  utente: number;
  /** Nel foglio dell'ufficio non c'e: -1. Si legge se un giorno la aggiungono. */
  sede: number;
  voce: number;
  importo: number;
  voce2: number;
  importo2: number;
  iva: number;
  totale: number;
  nota: number;
  nota2: number;
  rata: number;
}

/** L'ordine del foglio dell'ufficio, quando la riga dei titoli non è stata copiata. */
const COLONNE_FOGLIO: Colonne = {
  attive: 0,
  numero: 1,
  utente: 2,
  sede: -1,
  voce: 3,
  importo: 4,
  voce2: 5,
  importo2: 6,
  iva: 7,
  totale: 8,
  nota: 9,
  nota2: 10,
  rata: 11,
};

const titolo = (s: string) => s.toLowerCase().replace(/\s+/g, " ").trim();

/** Riconosce la riga dei titoli e dice in quale colonna sta ogni dato. */
function colonneDaTitoli(celle: string[]): Colonne | null {
  const t = celle.map(titolo);
  const numero = t.findIndex((x) => x.startsWith("numero"));
  if (numero < 0) return null;
  const c: Colonne = {
    attive: -1,
    numero,
    utente: -1,
    sede: -1,
    voce: -1,
    importo: -1,
    voce2: -1,
    importo2: -1,
    iva: -1,
    totale: -1,
    nota: -1,
    nota2: -1,
    rata: -1,
  };
  t.forEach((x, i) => {
    if (i === numero) return;
    if (x.startsWith("attiv")) c.attive = i;
    else if (x === "utente" || x === "utilizzatore" || x === "nome") c.utente = i;
    else if (x === "sede" || x === "ufficio") c.sede = i;
    else if (x === "voce" || x === "voce 1") c.voce = i;
    else if (x === "voce 2") c.voce2 = i;
    else if (x.startsWith("importo")) {
      if (c.importo < 0) c.importo = i;
      else if (c.importo2 < 0) c.importo2 = i;
    } else if (x === "iva") c.iva = i;
    else if (x.startsWith("totale")) c.totale = i;
    else if (x === "note" || x === "nota" || x === "note 1") c.nota = i;
    else if (x === "note 2" || x === "nota 2") c.nota2 = i;
    else if (x.startsWith("rata")) c.rata = i;
  });
  return c;
}

export interface LetturaIncolla {
  righe: RigaUtenza[];
  /** Il totale dell'ultima riga del foglio (quella senza numero), se c'era. */
  totaleFoglio: number | null;
  /** Righe con qualcosa scritto ma che non si sono capite. */
  scartate: number;
  /** Numeri che nel foglio comparivano due volte: resta la prima riga. */
  doppioni: string[];
  conTitoli: boolean;
}

/** Legge quello che arriva dagli appunti dopo un "copia" da Excel: una riga
 *  per riga del foglio, le celle separate da tabulazioni. */
export function leggiIncolla(testo: string): LetturaIncolla {
  const linee = String(testo ?? "")
    .split(/\r?\n/)
    .map((l) => l.split("\t").map((c) => c.replace(/\u00a0/g, " ").trim()))
    .filter((celle) => celle.some((c) => c !== ""));
  const esito: LetturaIncolla = {
    righe: [],
    totaleFoglio: null,
    scartate: 0,
    doppioni: [],
    conTitoli: false,
  };
  if (!linee.length) return esito;

  let col = COLONNE_FOGLIO;
  let inizio = 0;
  const iTitoli = linee.findIndex((celle) => colonneDaTitoli(celle) != null);
  if (iTitoli >= 0 && iTitoli <= 3) {
    col = colonneDaTitoli(linee[iTitoli]) as Colonne;
    inizio = iTitoli + 1;
    esito.conTitoli = true;
  } else {
    // Senza titoli: se il numero sta quasi sempre nella prima cella, è stata
    // copiata la tabella senza la colonna "Attive" e tutto scala di un posto.
    const inPrima = linee.filter((c) => eNumero(c[0] ?? "")).length;
    const inSeconda = linee.filter((c) => eNumero(c[1] ?? "")).length;
    if (inPrima > inSeconda) {
      col = Object.fromEntries(
        Object.entries(COLONNE_FOGLIO).map(([k, i]) => [k, i < 0 ? -1 : i - 1]),
      ) as unknown as Colonne;
    }
  }

  const visti = new Set<string>();
  for (const celle of linee.slice(inizio)) {
    const cella = (i: number) => (i >= 0 ? (celle[i] ?? "") : "");
    const grezzo = cella(col.numero);
    const utenteGrezzo = cella(col.utente);
    if (!grezzo) {
      // La riga dei totali in fondo: niente numero e niente nome, solo cifre.
      const totale = leggiImporto(cella(col.totale));
      if (!utenteGrezzo && totale > 0) esito.totaleFoglio = totale;
      else if (utenteGrezzo) esito.scartate++;
      continue;
    }
    const importo = leggiImporto(cella(col.importo));
    const importo2 = leggiImporto(cella(col.importo2));
    const iva = leggiImporto(cella(col.iva));
    const totaleLetto = leggiImporto(cella(col.totale));
    const voce = cella(col.voce);
    let tipo: TipoUtenza;
    let numero: string;
    let id: string;
    if (eNumero(grezzo)) {
      numero = soloCifre(grezzo).replace(/^\+39(?=3)/, "");
      id = numero;
      const contata = cella(col.attive) !== "" && !/^(no|0)$/i.test(cella(col.attive));
      if (!numero.startsWith("3")) tipo = "fisso";
      else tipo = contata || (col.attive < 0 && importo > 0) ? "attiva" : "nonAttiva";
    } else {
      tipo = "apparati";
      numero = pulito(grezzo, 120);
      id = `apparati:${numero.toLowerCase().replace(/[^a-z0-9]+/g, "-")}`;
    }
    if (visti.has(id)) {
      esito.doppioni.push(numero);
      continue;
    }
    visti.add(id);
    const riga = pulisciRiga({
      id,
      tipo,
      numero,
      utente: eIgnoto(utenteGrezzo) ? "" : utenteGrezzo,
      sede: cella(col.sede),
      voce,
      importo,
      voce2: cella(col.voce2),
      importo2,
      iva,
      totale: totaleLetto || euro(cent(importo) + cent(importo2) + cent(iva)),
      nota: cella(col.nota),
      nota2: cella(col.nota2),
      rata: cella(col.rata),
    });
    if (riga) esito.righe.push(riga);
    else esito.scartate++;
  }
  return esito;
}

// ---------------------------------------------------------------------------
// Modifiche e totali
// ---------------------------------------------------------------------------

/** Un elenco nuovo prende il posto del vecchio. Dove nel foglio il nome, la
 *  sede o una nota sono vuoti resta quello che era stato scritto sul portale:
 *  un numero identificato qui non torna "da identificare" al prossimo
 *  incolla, e la sede scelta dalla tendina non si perde. */
function conQuelloDiPrima(nuove: RigaUtenza[], vecchie: RigaUtenza[]): RigaUtenza[] {
  const prima = new Map(vecchie.map((r) => [r.id, r]));
  return nuove.map((r) => {
    const v = prima.get(r.id);
    if (!v) return r;
    return {
      ...r,
      utente: r.utente || v.utente,
      sede: r.sede || v.sede,
      nota: r.nota || v.nota,
      nota2: r.nota2 || v.nota2,
    };
  });
}

export function applicaModificaUtenze(
  db: UtenzeDb,
  mod: ModificaUtenze,
  utente: string,
  adesso: string,
): UtenzeDb {
  if (mod.tipo === "carica")
    return {
      ...db,
      righe: conQuelloDiPrima(mod.righe, db.righe),
      periodo: mod.periodo,
      totaleFoglio: mod.totaleFoglio,
      caricatoIl: adesso,
      caricatoDa: utente,
    };
  if (mod.tipo === "periodo") return { ...db, periodo: mod.periodo };
  if (!db.righe.some((r) => r.id === mod.id))
    throw new Error("Utenza non trovata: ricarica la pagina.");
  if (mod.tipo === "sede")
    return { ...db, righe: db.righe.map((r) => (r.id === mod.id ? { ...r, sede: mod.sede } : r)) };
  return {
    ...db,
    righe: db.righe.map((r) =>
      r.id === mod.id
        ? { ...r, utente: mod.utente, sede: mod.sede, nota: mod.nota, nota2: mod.nota2 }
        : r,
    ),
  };
}

export interface TotaliBlocco {
  n: number;
  importo: number;
  importo2: number;
  /** Senza IVA: le due voci insieme. */
  imponibile: number;
  iva: number;
  totale: number;
}

export interface TotaliUtenze {
  perTipo: Record<TipoUtenza, TotaliBlocco>;
  tutto: TotaliBlocco;
  /** Linee attive senza un nome. */
  daIdentificare: number;
  /** Quanto costano al mese, senza IVA, le linee attive senza un nome. */
  daIdentificareImponibile: number;
  /** Numeri non attivi arrivati all'ultima rata. */
  nonAttiveUltimaRata: number;
}

export function totaliUtenze(righe: readonly RigaUtenza[]): TotaliUtenze {
  const vuoto = () => ({ n: 0, a: 0, b: 0, iva: 0, tot: 0 });
  const acc: Record<TipoUtenza | "tutto", ReturnType<typeof vuoto>> = {
    attiva: vuoto(),
    nonAttiva: vuoto(),
    apparati: vuoto(),
    fisso: vuoto(),
    tutto: vuoto(),
  };
  let daIdentificare = 0;
  let daIdentificareCent = 0;
  let nonAttiveUltimaRata = 0;
  for (const r of righe) {
    for (const k of [r.tipo, "tutto"] as const) {
      acc[k].n++;
      acc[k].a += cent(r.importo);
      acc[k].b += cent(r.importo2);
      acc[k].iva += cent(r.iva);
      acc[k].tot += cent(r.totale);
    }
    if (r.tipo === "attiva" && !r.utente) {
      daIdentificare++;
      daIdentificareCent += cent(r.importo) + cent(r.importo2);
    }
    if (r.tipo === "nonAttiva" && rataFinita(r.rata)) nonAttiveUltimaRata++;
  }
  const chiudi = (x: ReturnType<typeof vuoto>): TotaliBlocco => ({
    n: x.n,
    importo: euro(x.a),
    importo2: euro(x.b),
    imponibile: euro(x.a + x.b),
    iva: euro(x.iva),
    totale: euro(x.tot),
  });
  return {
    perTipo: {
      attiva: chiudi(acc.attiva),
      nonAttiva: chiudi(acc.nonAttiva),
      apparati: chiudi(acc.apparati),
      fisso: chiudi(acc.fisso),
    },
    tutto: chiudi(acc.tutto),
    daIdentificare,
    daIdentificareImponibile: euro(daIdentificareCent),
    nonAttiveUltimaRata,
  };
}
