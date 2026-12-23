// DR Portal — "CASSA PROPRIETÀ": seconda vista dei Flussi di cassa, logica pura.
//
// Richiesta Simone 19/10/2026, sul modello del file del commercialista
// ("nuovo schema flusso di cassa_071026.xlsx"): non una previsione ma una
// FOTOGRAFIA della cassa a una data, nello STESSO foglio che la proprietà
// legge — colonne Entrate | Note | Saldo | Uscite | 1-5 del mese dopo |
// Standby | Note | Note2 e i totali in fondo con le sue etichette.
//
// Semantica del foglio (ricavata dai fogli "1210" e "1510"):
// - ENTRATE = gli incassi arrivati in banca dal primo del mese (già dentro
//   il saldo) più quelli attesi dai clienti; "standby incasso" (B55) = solo
//   gli attesi, non ancora in banca. Le entrate NON si sommano al saldo.
// - USCITE in tre colonne: da pagare ORA (scadenze del mese, scadute
//   comprese), PROSSIMI giorni (fino alla data limite, di solito il 5 del
//   mese dopo), STANDBY (parcheggiate apposta).
// - saldo dopo incassi e pagamenti = saldo − da pagare; la cella accanto =
//   quello − prossimi; "totale da pagare" = da pagare + standby;
//   "cassa+standby incassi−standby da pagare" = (saldo − ora − prossimi)
//   + standby incasso − standby da pagare.
// Una riga per FORNITORE/CLIENTE (come fa lui), non per fattura: i gruppi
// riproducono i suoi numeri al centesimo (MG Autoparts 6.527,01,
// l'autorimessa 30.599, N.A.B 4.625,20, Califano 2.975,11…).
// Niente medie e niente stime: entra solo quello che ha un documento o un
// importo noto (fatture aperte, stipendi netti dal file paghe, scadenze
// fiscali non "previsionali", costi fissi) più le righe manuali della
// proprietà (divisione utili, compensazioni) e le spese passate da altri
// conti (carta Amex = "CDC" nel suo foglio).
import {
  isNotaCredito,
  residuoAperto,
  terminePerCliente,
  type FatturaConStato,
  type TerminePagamento,
} from "./fatture-logic";
import { competenzaDi } from "./estratto-logic";
import {
  chiaveFornitore,
  esclusaDaFlussi,
  fissoAttivo,
  matchFisso,
  modalitaFattura,
  quoteFornitore,
  type CostoFisso,
  type FornitoreInfo,
  type ParcoPerRipartizione,
  type QuotaAppalto,
} from "./flussi-logic";
import type { ScadenzaFiscale } from "./fiscale-logic";
import {
  agganciaPagamenti,
  incassiInBanca,
  stessaControparte,
  type IncassoInBanca,
} from "./pagamenti-banca";
import {
  chiaveNome,
  pagatiDelMese,
  tfrDaVersare,
  tfrNelSaldo,
  type StipendiDb,
} from "./stipendi-logic";

/** Colonne delle uscite: da pagare ora, primi giorni del mese dopo, standby,
 *  standby prolungato ("Standby 2", Simone 02/11/2026: parcheggiate a lungo,
 *  fuori da "totale da pagare" e dalla cassa). */
export type SecchioCassa = "ora" | "prossimi" | "standby" | "standby2";
/** Priorità delle cose da fare (agenda): bassa / media / alta. */
export type PrioritaCassa = "l" | "m" | "h";
export type TipoRigaCassa =
  | "incasso"
  | "attiva"
  | "passiva"
  | "stipendi"
  | "fiscale"
  | "fisso"
  | "manuale"
  | "amex"
  /** Fatture di un fornitore che PAGA IN COMPENSAZIONE: riga negativa tra
   *  gli entranti (Simone 04/11/2026), mai tra le uscite. */
  | "compensazione"
  /** "Altre spese" della vista classica (Simone 12/11/2026): le spese che non
   *  passano dalle fatture, stimate sulla media degli ultimi due mesi. */
  | "altre";

/** Una scadenza dentro una riga del foglio (righe fiscali): per il popup. */
export interface VoceDettaglioCassa {
  nome: string;
  importo: number;
  data: string;
  extra?: string;
  /** Chiave della singola scadenza fiscale (1.129.0): con una decisione sua
   *  la scadenza esce dalla riga del gruppo e sta su una riga a parte. */
  chiave?: string;
}

/** Stato salvato per riga (chiave stabile): colonna scelta, nota, flag. */
export interface StatoRigaCassa {
  /** Colonna forzata a mano (ora / prossimi / standby). */
  b?: SecchioCassa;
  /** Nota libera ("contestare", "compensazione", "sentire Marelli"). */
  n?: string;
  /** Contestata (non più usato dalla vista, conservato). */
  c?: boolean;
  /** Entrata attesa messa in STANDBY (parcheggiata, Simone 02/11/2026): resta
   *  nel foglio nel blocco "Standby" ma non conta tra le entranti né nella cassa. */
  s?: boolean;
  /** Entrata attesa DA SOLLECITARE (Simone 10/11/2026): conta tra le entranti
   *  come le altre, ma sta nel blocco "Da sollecitare" per vedere chi chiamare. */
  r?: boolean;
  /** Importo corretto a mano (stipendi, fiscale, costi fissi, attesi). */
  i?: number;
  /** Tolta dal foglio. */
  x?: boolean;
  /** Data scelta a mano (entrate attese: quando il cliente ha detto che paga). */
  d?: string;
  /** Priorità della nota (agenda cose da fare). */
  p?: PrioritaCassa;
  /** DIVISIONE A MANO TRA LE COLONNE DELLE USCITE (1.132.0, Simone 21/12/2026:
   *  "dammi la possibilità nella stessa riga di mettere importi da pagare
   *  subito, dal 1 al 15, stand by e stand by2, così posso suddividerli").
   *  Quanto dell'importo sta in ogni colonna: la somma è il totale della riga
   *  nel momento in cui è stata divisa. */
  q?: QuoteColonneCassa;
  /** Il mese (YYYY-MM) in cui la divisione è stata scritta: passato il mese,
   *  la parte "1-N del mese dopo" è diventata "Uscite". */
  qm?: string;
}

/** Quanto di una riga sta in ogni colonna delle uscite. */
export type QuoteColonneCassa = Partial<Record<SecchioCassa, number>>;

/** Una riga divisa a mano tra le colonne: sta nel foglio come una parte per
 *  colonna, così totali, fotografie e raggruppamenti la contano da soli. Ogni
 *  parte porta la chiave della riga intera (lì stanno nota, priorità e
 *  divisione), il totale, la colonna dove la riga starebbe da sola e come è
 *  divisa. */
export interface DivisioneRigaCassa {
  base: string;
  totale: number;
  casa: SecchioCassa;
  quote: QuoteColonneCassa;
  /** Il totale di quando è stata scritta, se da allora è cambiato: la
   *  divisione si è adattata da sola ed è da rivedere. */
  eraTotale?: number;
}

const COLONNE_DIVISIONE: readonly SecchioCassa[] = ["ora", "prossimi", "standby", "standby2"];

/** La divisione scritta a mano, messa in ordine: solo importi positivi, al
 *  centesimo, nelle quattro colonne. Senza importi non c'è divisione. */
export function quoteColonneValide(q: unknown): QuoteColonneCassa | undefined {
  if (!q || typeof q !== "object") return undefined;
  const out: QuoteColonneCassa = {};
  for (const col of COLONNE_DIVISIONE) {
    const n = Number((q as Record<string, unknown>)[col]);
    if (Number.isFinite(n) && n > 0.005 && n < 1e10) out[col] = Math.round(n * 100) / 100;
  }
  return Object.keys(out).length ? out : undefined;
}

/** Come si divide OGGI una riga tra le colonne, partendo da quello che è stato
 *  scritto a mano.
 *   - Se il totale è quello di allora, vale la divisione scritta.
 *   - Se il totale è SALITO (è arrivata un'altra fattura), la differenza va
 *     nella colonna dove la riga starebbe da sola (`casa`).
 *   - Se è SCESO (una parte è stata pagata), si toglie dalla colonna più
 *     vicina: prima Uscite, poi 1-N, Standby, Standby 2. Chi divide "8.000
 *     subito e il resto a gennaio" e paga gli 8.000 ritrova il resto a gennaio.
 *   - Passato il mese in cui è stata scritta, la parte "1-N del mese dopo" è
 *     diventata "Uscite".
 *  Se alla fine tutto sta nella colonna di casa non c'è più niente da dividere
 *  (torna `undefined`). `eraTotale` dice che il totale è cambiato. */
export function dividiTraColonne(
  q: QuoteColonneCassa | undefined,
  totale: number,
  casa: SecchioCassa,
  opz: { passatoIlMese?: boolean } = {},
): { quote: QuoteColonneCassa; eraTotale?: number } | undefined {
  const scritte = quoteColonneValide(q);
  if (!scritte || !(totale > 0.005)) return undefined;
  const cent = (n: number) => Math.round(n * 100);
  const v: Record<SecchioCassa, number> = { ora: 0, prossimi: 0, standby: 0, standby2: 0 };
  for (const col of COLONNE_DIVISIONE) v[col] = cent(scritte[col] ?? 0);
  if (opz.passatoIlMese) {
    v.ora += v.prossimi;
    v.prossimi = 0;
  }
  const scritto = v.ora + v.prossimi + v.standby + v.standby2;
  const diff = cent(totale) - scritto;
  if (diff > 0) v[casa] += diff;
  else if (diff < 0) {
    let daTogliere = -diff;
    for (const col of COLONNE_DIVISIONE) {
      const tolto = Math.min(v[col], daTogliere);
      v[col] -= tolto;
      daTogliere -= tolto;
      if (!daTogliere) break;
    }
  }
  const quote: QuoteColonneCassa = {};
  for (const col of COLONNE_DIVISIONE) if (v[col] > 0) quote[col] = v[col] / 100;
  const colonne = Object.keys(quote);
  if (!colonne.length || (colonne.length === 1 && colonne[0] === casa)) return undefined;
  return diff !== 0 ? { quote, eraTotale: scritto / 100 } : { quote };
}

/** La divisione scritta in una riga sola, per il registro delle modifiche:
 *  "ora:8000|prossimi:10029.26". Vuota = riga intera. */
export function testoQuoteCassa(q: QuoteColonneCassa | undefined): string {
  const v = quoteColonneValide(q);
  if (!v) return "";
  return COLONNE_DIVISIONE.filter((col) => v[col] != null)
    .map((col) => `${col}:${v[col]}`)
    .join("|");
}

/** Quello che c'era su una riga prima di uno spostamento di colonna: basta
 *  per rimetterla dov'era (1.133.1). */
export interface PrimaDelloSpostamentoCassa {
  /** Chiave della riga intera (per una riga divisa, non della parte). */
  chiave: string;
  /** Colonna forzata a mano che c'era (niente = stava nella sua colonna). */
  b?: SecchioCassa;
  /** Divisione tra le colonne che c'era, col suo mese. */
  q?: QuoteColonneCassa;
  qm?: string;
  /** Riga a mano: la colonna sta scritta sulla riga, non negli stati. */
  manuale?: { id: string; secchio: SecchioCassa };
}

/** ANNULLARE UNO SPOSTAMENTO (1.133.1, Simone 21/12/2026: una riga era uscita
 *  da Standby 2 con un clic solo sulla freccia). Rimette sul foglio di ADESSO
 *  la colonna e la divisione di prima, e nient'altro: nota, priorità, importo
 *  e tutte le altre righe restano come sono, anche se nel frattempo sono
 *  cambiate. Una riga a mano che non c'è più non si rimette. */
export function annullaSpostamentoCassa(db: CassaDb, prima: PrimaDelloSpostamentoCassa): CassaDb {
  const aMano = prima.manuale;
  if (aMano && !db.manuali.some((m) => m.id === aMano.id)) return db;
  const st: StatoRigaCassa = { ...(db.stati[prima.chiave] ?? {}) };
  // La colonna di una riga a mano non sta negli stati: lì `b` non si tocca.
  if (!aMano) {
    if (prima.b) st.b = prima.b;
    else delete st.b;
  }
  const q = quoteColonneValide(prima.q);
  if (q) st.q = q;
  else delete st.q;
  if (q && prima.qm) st.qm = prima.qm;
  else delete st.qm;
  const stati = { ...db.stati };
  if (Object.keys(st).length) stati[prima.chiave] = st;
  else delete stati[prima.chiave];
  return {
    ...db,
    stati,
    manuali: aMano
      ? db.manuali.map((m) => (m.id === aMano.id ? { ...m, secchio: aMano.secchio } : m))
      : db.manuali,
  };
}

export interface RigaManualeCassa {
  id: string;
  tipo: "manuale" | "amex";
  descrizione: string;
  importo: number;
  data: string; // YYYY-MM-DD (scadenza / addebito)
  secchio: SecchioCassa;
  nota?: string;
  /** true = entrata attesa (es. "Univex 110.000"); default uscita. */
  entrata?: boolean;
  /** Priorità della nota (agenda). */
  p?: PrioritaCassa;
  /** Si ripresenta ogni mese, stesso giorno (stipendi iMile, buoni pasto,
   *  commercialista…): le righe che non hanno una fattura nel portale. */
  ricorrente?: boolean;
}

/** Voce libera dell'agenda (cose da fare non legate a una riga). */
export interface VoceAgenda {
  id: string;
  testo: string;
  p: PrioritaCassa;
  /** Scadenza (YYYY-MM-DD), facoltativa. */
  scad?: string;
  fatta?: boolean;
  creata: string;
}

export interface RigaFotografia {
  k: string;
  t: TipoRigaCassa;
  c: string;
  d: string;
  i: number;
  s: string;
  b: SecchioCassa;
  e: boolean;
  n?: string;
  si?: boolean;
  /** Parte di una riga divisa tra le colonne: la chiave della riga intera. */
  dv?: string;
  /** Entrata attesa parcheggiata (standby entrate). */
  sp?: boolean;
  /** Parcheggiata dall'accordo: la incasseremo più avanti (blocco "Standby"
   *  delle entrate, dalla 1.115.0). Senza, la parcheggiata è "Standby 2". */
  sa?: boolean;
  /** Entrata attesa da sollecitare. */
  sr?: boolean;
  /** Entrata attesa nel periodo dopo la fine del mese ("Incassi 1-N"). */
  np?: boolean;
  /** Documenti raggruppati nella riga. */
  nd?: number;
  /** Priorità della nota. */
  p?: PrioritaCassa;
}

export interface TotaliCassa {
  saldo: number;
  /** B2: somma di tutte le entrate elencate (arrivate + attese). */
  entrate: number;
  /** Incassi già in banca dal primo del mese (informativo). */
  entrateRicevute: number;
  /** B55 "standby incasso": entrate attese, non ancora in banca (senza le
   *  parcheggiate), al lordo degli acconti. */
  entrateStandby: number;
  /** "Standby 2" delle entrate: attese messe in standby a mano, quelle che
   *  non incasseremo. Fuori da tutto. */
  entrateParcheggiate: number;
  /** "Standby" delle entrate (1.115.0, Simone 12/11/2026): il resto degli
   *  accordi, cioè quello che incasseremo più avanti. Fuori dal conto del
   *  mese. Nelle fotografie più vecchie manca. */
  entrateFuture: number;
  /** Entrate attese da sollecitare: dentro entrateStandby, mostrate a parte. */
  entrateDaSollecitare: number;
  /** Entrate attese con la data nel periodo dopo la fine del mese (blocco
   *  "Incassi 1-N"): sono dentro entrateStandby. Nelle fotografie più
   *  vecchie manca. */
  entratePeriodo?: number;
  /** Acconti già arrivati in banca sugli entranti del mese (scritti a mano
   *  nella colonna Reale): si tolgono dal totale entrante. */
  acconti: number;
  /** Entranti al netto degli acconti = quello che deve ancora arrivare. */
  entrantiNette: number;
  /** Fatture di chi paga in compensazione: negative, già dentro entrateStandby. */
  compensazioni: number;
  /** E55 "da pagare". */
  usciteOra: number;
  /** F55 "da pagare 1-5/11". */
  usciteProssimi: number;
  /** G55 "standby da pagare". */
  usciteStandby: number;
  /** "Standby 2": standby prolungato, fuori da "totale da pagare" e dalla cassa. */
  usciteStandby2: number;
  /** H55 "totale da pagare" = da pagare + standby. */
  totaleDaPagare: number;
  /** E58 "saldo dopo incassi e pagamenti" = saldo − da pagare. */
  saldoDopoOra: number;
  /** F58 = saldo dopo − prossimi. */
  saldoDopoProssimi: number;
  /** I55 "cassa+standby incassi-standby da pagare". */
  cassaConStandby: number;
  /** Colonna "Reale" accanto al saldo (Simone 02/11/2026): saldo + entranti
   *  del mese (netti degli acconti) − da pagare − prossimi giorni. */
  reale: number;
  /** RID/RiBa con scadenza già passata: la banca li ha già addebitati, non
   *  stanno più tra le uscite (informativi). */
  usciteAddebitate: number;
  nAddebitate: number;
  /** Fatture passive aperte su Aruba ma già pagate in banca: fuori dalle
   *  uscite (il saldo le ha già dentro), solo informative. */
  usciteGiaPagate: number;
  nGiaPagate: number;
  /** Entrate attese tolte dal foglio perché già arrivate in banca e non
   *  ancora registrate su Aruba (1.121.0). Nelle fotografie più vecchie manca. */
  entrateInBanca?: number;
  nEntrateInBanca?: number;
  /** Fatture attese oltre il periodo (blocco "Fatture future"): fuori dal
   *  conto. Nelle fotografie non c'è: fotografano il conto. */
  entrateOltre?: number;
  nEntrateOltre?: number;
  /** Righe fuori orizzonte (scadenza oltre il limite), solo informative. */
  nOltre: number;
  usciteOltre: number;
}

export interface FotografiaCassa {
  id: string;
  data: string;
  limite: string;
  creataIl: string;
  da: string;
  saldo: number;
  totali: TotaliCassa;
  righe: RigaFotografia[];
  nota?: string;
}

export interface CassaDb {
  versione: number;
  /** Giorno del mese dopo fino a cui guardare ("1-5 novembre" → 5). */
  giornoLimite: number;
  stati: Record<string, StatoRigaCassa>;
  manuali: RigaManualeCassa[];
  fotografie: FotografiaCassa[];
  /** Saldo scritto a mano quando la banca non risponde (con la sua data). */
  saldoManuale?: { importo: number; data: string };
  /** Agenda: cose da fare libere, con priorità. */
  agenda?: VoceAgenda[];
  /** Appalti chiusi: ultimo mese di competenza con stipendi (YYYY-MM), per
   *  prefisso del nome appalto. Sovrascrive/aggiunge a CHIUSURE_APPALTI. */
  chiusure?: Record<string, string>;
  /** Acconti già incassati sugli entranti, per mese (YYYY-MM → importo):
   *  si scrivono nella colonna Reale e si tolgono dal totale entrante. */
  acconti?: Record<string, number>;
  /** Entrate unite per gruppo di controparti (Resoconto → Gruppi) invece che
   *  per singola società — Simone 10/11/2026 ("unire i clienti"). */
  unisciClienti?: boolean;
  /** ACCORDI SUGLI ENTRANTI (Simone 12/11/2026: "abbiamo accordi per avere
   *  solo acconti, o pagamenti futuri"): per controparte (chiave del cliente
   *  o "g:gruppo"), quanto ENTRA nel periodo. Il resto delle sue fatture
   *  attese va in standby da solo. 0 = non entra nulla, tutto in standby.
   *  Vale ogni mese, finché non si toglie. */
  accordi?: Record<string, number>;
  /** Da quando vale ogni accordo (YYYY-MM-DD: il giorno in cui è stato
   *  scritto). Gli accrediti di quella controparte arrivati in banca da quel
   *  giorno lo scalano (1.121.0). Un accordo senza data non si scala. */
  accordiDal?: Record<string, string>;
  /** Registro delle modifiche (1.131.0): lo scrive il server a ogni
   *  salvataggio, le più recenti in cima. La pagina non lo manda mai. */
  registro?: VoceRegistroCassa[];
  aggiornatoIl?: string;
  aggiornatoDa?: string;
}

/** STANDBY FATTURA PER FATTURA (1.122.0, Simone 19/11/2026: "devo poter
 *  selezionare per cliente quali fatture mettere in stand by e quali lasciare
 *  come entranti … solo alcune fatture per cliente"). La scelta sta negli
 *  stati, su una chiave per fattura ("attf|" + nomeFile), nel campo `b`:
 *  "standby" (da incassare più avanti) o "standby2" (non la incasseremo).
 *  Senza scelta la fattura resta dov'è: tra le entranti, o dove la porta lo
 *  standby della sua riga. */
export type SceltaFattura = "standby" | "standby2";
export const chiaveSceltaFattura = (nomeFile: string) => `attf|${nomeFile}`;
export function sceltaFatturaDi(
  stati: Readonly<Record<string, StatoRigaCassa>>,
  nomeFile: string,
): SceltaFattura | undefined {
  const b = stati[chiaveSceltaFattura(nomeFile)]?.b;
  return b === "standby" || b === "standby2" ? b : undefined;
}

/** LE DECISIONI SEGUONO LA RIGA QUANDO CAMBIA IL MESE (1.127.1, Simone
 *  04/12/2026: "mi dà SG Logistics e Innovative in entranti ma non è vero,
 *  c'è un miscuglio tra standby e standby 2"). La chiave delle entrate attese
 *  porta il mese ("attc|2026-11|cliente|scadenza"): il 1° dicembre le
 *  decisioni prese a novembre non si trovavano più. Caso vero: 14 clienti
 *  messi nello Standby 2 tornati tra gli entranti (SG Logistics 500.283,45,
 *  Innovative 55.340,85 …) e le date scritte a mano perse (Ceva 5/12).
 *  Qui gli stati si leggono per il mese che si guarda: la riga senza una
 *  decisione di quel mese prende quella del mese più vicino (l'ultimo
 *  passato, altrimenti il primo futuro) e la chiave dell'altro mese NON resta
 *  in giro: una sola decisione per riga, così togliere uno standby non lo fa
 *  rinascere dal mese prima. Passando a un mese nuovo restano standby, nota,
 *  data e priorità; NON l'importo corretto a mano (era quello annunciato per
 *  quel mese) e NON il "nascondi". Se non c'è nulla da riportare torna lo
 *  stesso oggetto. */
export function riportaStatiCassa(
  stati: Readonly<Record<string, StatoRigaCassa>>,
  mese: string,
  meseVero: string = mese,
): Record<string, StatoRigaCassa> {
  const perResto = new Map<string, { mese: string; k: string }[]>();
  for (const k of Object.keys(stati)) {
    if (!k.startsWith("attc|") || k.charAt(12) !== "|") continue;
    const m = k.slice(5, 12);
    if (!/^\d{4}-\d{2}$/.test(m)) continue;
    const resto = k.slice(13);
    const lista = perResto.get(resto) ?? [];
    lista.push({ mese: m, k });
    perResto.set(resto, lista);
  }
  let out: Record<string, StatoRigaCassa> | null = null;
  for (const [resto, lista] of perResto) {
    const giusta = `attc|${mese}|${resto}`;
    if (lista.length === 1 && lista[0].k === giusta) continue;
    out ??= { ...stati };
    const fonte =
      lista.find((x) => x.mese === mese) ??
      lista.filter((x) => x.mese < mese).sort((a, b) => b.mese.localeCompare(a.mese))[0] ??
      lista.filter((x) => x.mese > mese).sort((a, b) => a.mese.localeCompare(b.mese))[0];
    for (const x of lista) delete out[x.k];
    if (!fonte) continue;
    const v: StatoRigaCassa = { ...stati[fonte.k] };
    if (fonte.mese !== mese && fonte.mese < meseVero) {
      delete v.i;
      delete v.x;
    }
    if (Object.keys(v).length) out[giusta] = v;
  }
  return out ?? (stati as Record<string, StatoRigaCassa>);
}

export function emptyCassaDb(): CassaDb {
  return { versione: 0, giornoLimite: 5, stati: {}, manuali: [], fotografie: [] };
}

export interface RigaCassa {
  chiave: string;
  tipo: TipoRigaCassa;
  controparte: string;
  descrizione: string;
  importo: number;
  /** Importo prima della correzione a mano (uguale se non corretto). */
  importoOrigine: number;
  scadenza: string; // YYYY-MM-DD (per gli incassi: data in banca)
  /** Addebito automatico (RID/RiBa), stipendi, fisco: esce senza decidere. */
  certa: boolean;
  entrata: boolean;
  secchio: SecchioCassa;
  /** Colonna che avrebbe senza interventi a mano. */
  secchioAuto: SecchioCassa | "oltre";
  /** Entrata attesa (non in banca): conta in "standby incasso". */
  standbyIncasso: boolean;
  /** Entrata attesa parcheggiata: non conta tra gli entranti. Messa a mano
   *  sta nel blocco "Standby 2" (non la incasseremo); messa dall'accordo
   *  (`daAccordo`) sta nel blocco "Standby" (la incasseremo più avanti). */
  parcheggiata: boolean;
  /** Entrata attesa da sollecitare (blocco "Da sollecitare"): conta come entrante. */
  daSollecitare: boolean;
  nota: string;
  contestata: boolean;
  appalto?: string;
  /** Documenti raggruppati nella riga (fatture, scadenze). */
  documenti: number;
  /** L'importo si può correggere a mano. */
  editabile: boolean;
  /** Priorità della nota (agenda). */
  priorita?: PrioritaCassa;
  /** La data è stata scelta a mano. */
  dataScelta: boolean;
  /** Modalità di pagamento delle passive quando è un addebito automatico
   *  ("RID", "RIBA"): esce da sola, non si può parcheggiare. */
  modalita?: string;
  /** Stipendi STIMATI (mesi senza ancora i netti di Lucrezia). */
  stima?: boolean;
  /** Stima di una fattura ricorrente ad addebito automatico (1.131.0): il
   *  giorno in cui è previsto l'addebito e l'ultimo già preso dalla banca,
   *  per non scambiare la stima col RID appena passato. `attesaDal` (1.133.3):
   *  il giorno in cui la fattura era attesa, quando è già passato e la
   *  fattura non è arrivata. */
  addebito?: {
    previsto: string;
    ultimo?: { data: string; importo: number };
    attesaDal?: string;
  };
  /** Per raggruppare le uscite (Simone 02/11/2026): tipologia di costo
   *  (dalle fatture, poi dalla macrovoce del fornitore) e cliente/appalto di
   *  riferimento (ClienteRif, poi l'appalto del fornitore, gli stipendi per
   *  appalto). Vuoti = "senza". */
  tipologia?: string;
  cliente?: string;
  /** Promemoria scritto sulla scheda del fornitore (cosa fa davvero, regole
   *  da ricordare): si legge col mouse sull'icona accanto al nome. */
  promemoria?: string;
  /** Scadenze dentro la riga (Fiscale/IVA/Banca): si aprono con un clic. */
  voci?: VoceDettaglioCassa[];
  /** Quote per appalto del fornitore (scheda o mezzi): "Uscite per cliente"
   *  divide la riga secondo queste percentuali — Simone 09/11/2026. */
  quote?: QuotaAppalto[];
  /** Entrate unite per gruppo: le società dentro la riga (per la scheda). */
  membriClienti?: string[];
  /** Entrate attese: la chiave della controparte (cliente o "g:gruppo"), con
   *  cui si salva l'accordo sugli entranti. */
  chiaveControparte?: string;
  /** Riga dell'ACCORDO: quanto entra di questo cliente; `totale` = quanto
   *  avrebbe dovuto entrare (il resto è in standby). */
  accordo?: { totale: number };
  /** Quanto è stato tolto da questa riga per compensazione (1.116.0): la riga
   *  mostra già il netto. */
  compensato?: number;
  /** Fattura attesa messa in standby DALL'ACCORDO (non a mano), col residuo
   *  che l'accordo non copre: è quello che incasseremo più avanti, e sta nel
   *  blocco "Standby" delle entrate, separato dallo "Standby 2". */
  daAccordo?: boolean;
  /** Riga fatta dalle fatture che l'utente ha mandato in standby UNA PER UNA
   *  dalla scheda del cliente (1.122.0): "standby" = da incassare più avanti,
   *  "standby2" = non le incasseremo. Stanno fuori da accordi e compensazioni,
   *  come le attese messe in standby a mano. */
  sceltaFattura?: SceltaFattura;
  /** Le fatture attive dentro la riga (nomeFile): servono a riportarle tra le
   *  entranti con un clic. */
  fatture?: string[];
  /** Entrata attesa con la data DOPO la fine del mese, cioè nel periodo di
   *  riferimento (dal 1° al giorno limite del mese dopo): lo stesso della
   *  colonna "1-N" delle uscite. Sta nel blocco "Incassi 1-N" (1.124.0). */
  nelPeriodo?: boolean;
  /** Fattura attesa con la data DOPO il periodo di riferimento (oltre il
   *  limite): sta nel blocco "Fatture future", fuori dal conto. */
  oltrePeriodo?: boolean;
  /** Uscita senza decisioni proprie che le ha RIPORTATE da un'altra colonna
   *  dello stesso fornitore (1.127.1): lo stato che ne risulta e le chiavi da
   *  cui viene. Alla prima modifica la riga lo fa suo e quelle chiavi si
   *  cancellano, altrimenti la decisione tolta tornerebbe da sola. */
  statoRiportato?: StatoRigaCassa;
  statoDa?: string[];
  /** Parte di una riga divisa a mano tra le colonne (1.132.0). */
  divisa?: DivisioneRigaCassa;
}

const r2 = (n: number) => Math.round(n * 100) / 100;
const ddmm = (iso: string) => `${iso.slice(8, 10)}/${iso.slice(5, 7)}`;
export const chiaveCliente = (s: string) => s.trim().toLowerCase().replace(/\s+/g, " ");
const FORME_SOCIETARIE = new Set([
  "srl",
  "srls",
  "spa",
  "snc",
  "sas",
  "sa",
  "scarl",
  "scpa",
  "unipersonale",
]);
/** Il nome ridotto all'osso, per riconoscere la stessa società scritta in
 *  due modi tra fatture emesse e ricevute ("NUMBER1 LOGISTICS GROUP SPA" e
 *  "Number 1 Logistics Group S.p.A."): senza accenti, punti, forma
 *  societaria e spazi. Due società diverse restano diverse ("Univex" non è
 *  "Univex Freight"). */
export const nomeStretto = (s: string) =>
  s
    .toLowerCase()
    .normalize("NFD")
    .replace(/[̀-ͯ]/g, "")
    .replace(/\./g, "")
    .replace(/[^a-z0-9]+/g, " ")
    .replace(/\bitaly\b/g, "italia")
    .split(" ")
    .filter((w) => w && !FORME_SOCIETARIE.has(w))
    .join("");

export function fineMese(iso: string): string {
  const [y, m] = iso.slice(0, 7).split("-").map(Number);
  const last = new Date(Date.UTC(y, m, 0)).getUTCDate();
  return `${iso.slice(0, 7)}-${String(last).padStart(2, "0")}`;
}

export function meseDopo(yyyymm: string): string {
  const [y, m] = yyyymm.split("-").map(Number);
  return new Date(Date.UTC(y, m, 1)).toISOString().slice(0, 7);
}
/** REGOLA (Simone 02/11/2026): una fattura che scade l'ultimo giorno del
 *  mese si paga/incassa il primo del mese dopo. */
export function scadenzaEffettiva(iso: string): string {
  const d = iso.slice(0, 10);
  return d && d === fineMese(d) ? `${meseDopo(d.slice(0, 7))}-01` : d;
}

export function mesePrima(yyyymm: string): string {
  const [y, m] = yyyymm.split("-").map(Number);
  return new Date(Date.UTC(y, m - 2, 1)).toISOString().slice(0, 7);
}

/** Limite di default: il giorno `giorno` del mese dopo. */
export function limiteDefault(oggi: string, giorno: number): string {
  const g = Math.min(Math.max(1, Math.round(giorno || 5)), 28);
  return `${meseDopo(oggi.slice(0, 7))}-${String(g).padStart(2, "0")}`;
}

export interface StipendiCassaRiga {
  appalto: string;
  meseCompetenza: string;
  mesePagamento: string;
  importo: number;
  dipendenti: number;
  /** Stima sugli ultimi netti disponibili (mese non ancora caricato). */
  stima?: boolean;
  /** TFR da liquidare (colonna TFR di "Stipendi Dr"): riga a parte, in più
   *  rispetto al saldo dello stipendio. */
  tfr?: boolean;
  /** Stima per chi nel foglio del mese non ha ancora l'importo (appalto
   *  compilato a metà): riga a parte, accanto a quella vera dell'appalto. */
  inAttesa?: boolean;
  /** Stima a mese pieno di un appalto nuovo, il cui unico mese caricato è
   *  parziale (vedi MESI_PARZIALI_APPALTI). */
  pieno?: boolean;
}

/** Appalti chiusi (Simone 20/10/2026): ultimo mese di competenza con
 *  stipendi. Postadoc chiuso il 30/09/2026, Ceva il 30/09/2026, Univex
 *  Savona il 31/10/2026. Prefisso del nome appalto, maiuscolo. */
export const CHIUSURE_APPALTI: Record<string, string> = {
  "POSTA DOC": "2026-09",
  POSTADOC: "2026-09",
  CEVA: "2026-09",
  "UNIVEX - SAVONA": "2026-10",
  "UNIVEX SAVONA": "2026-10",
  // Widem (Valsamoggia) chiuso il 30/09/2026 — Simone 04/11/2026.
  WIDEM: "2026-09",
  // MS Express: da novembre 2026 niente più stipendi — Simone 11/12/2026.
  "MS EXPRESS": "2026-10",
  // Posta Doc Magazzino: l'appalto è chiuso ma tre persone restano "per ora
  // fino al 31/12" — Simone 11/12/2026. Il prefisso più lungo vince su
  // "POSTA DOC": dicembre 2026 è ancora da stimare, gennaio no.
  "POSTA DOC MAGAZZINO": "2026-12",
  "POSTADOC MAGAZZINO": "2026-12",
};
/** Vale il prefisso PIÙ LUNGO che combacia (1.129.1): così un appalto può
 *  restare aperto più a lungo del suo gruppo ("POSTA DOC MAGAZZINO" fino a
 *  dicembre, il resto di "POSTA DOC" fino a settembre). A pari lunghezza
 *  vince la chiusura scritta nel foglio su quella fissa. */
export function appaltoChiuso(
  appalto: string,
  meseCompetenza: string,
  chiusure: Record<string, string> = CHIUSURE_APPALTI,
): boolean {
  const a = appalto.trim().toUpperCase();
  let lungo = -1;
  let ultimoMese = "";
  for (const [prefisso, ultimo] of Object.entries({ ...CHIUSURE_APPALTI, ...chiusure })) {
    const p = prefisso.trim().toUpperCase();
    if (p && a.startsWith(p) && p.length >= lungo) {
      lungo = p.length;
      ultimoMese = ultimo;
    }
  }
  return lungo >= 0 && meseCompetenza > ultimoMese;
}

/** IL PRIMO MESE DI UN APPALTO NUOVO È PARZIALE (1.129.1, Simone 11/12/2026:
 *  "è un mese parziale, quello di novembre. Per la stima calcola…"). iMile è
 *  partito a novembre 2026 e nel foglio di novembre vale 9.715,00: la stima
 *  di dicembre, fatta sulla media, usciva uguale. Un mese parziale non è una
 *  base per stimare: finché è l'ultimo caricato, l'appalto si stima col suo
 *  MESE PIENO; quando è il penultimo, si stima sull'ultimo mese da solo,
 *  senza fare la media col parziale. Dal mese dopo la regola non pesa più.
 *  Mese pieno di iMile: 20.320,00 su 16 persone, conto dato da Simone
 *  l'11/12/2026 (ore del mese per la paga oraria, più gli straordinari
 *  previsti). Se il conto cambia, si cambia qui. */
export const MESI_PARZIALI_APPALTI: Record<
  string,
  { mese: string; importo: number; dipendenti: number }
> = {
  IMILE: { mese: "2026-11", importo: 20320, dipendenti: 16 },
};
export function meseParzialeAppalto(
  appalto: string,
): { mese: string; importo: number; dipendenti: number } | undefined {
  const a = appalto.trim().toUpperCase();
  for (const [prefisso, regola] of Object.entries(MESI_PARZIALI_APPALTI))
    if (a.startsWith(prefisso)) return regola;
  return undefined;
}

/** IL FOGLIO DEL MESE A METÀ (1.129.0, Simone 11/12/2026: "aggiungi la
 *  protezione"). Il foglio dell'ultimo mese si compila un po' alla volta,
 *  appalto per appalto: letto a metà, la Cassa prendeva per buone solo le
 *  righe compilate e perdeva tutto il resto. Caso vero dell'11/12/2026: il
 *  foglio di novembre con 4 righe compilate su 94 avrebbe portato gli
 *  stipendi di novembre da 74.521,74 a 7.600,00 e la stima di dicembre a
 *  8.234,50. Qui escono le persone dell'ULTIMO mese caricato che vanno ancora
 *  stimate: cella dello stipendio vuota, pagate il mese prima, appalto non
 *  chiuso, e solo negli appalti dove le righe vuote sono PIÙ di quelle
 *  compilate. Sui fogli completi qualche riga resta vuota ogni mese (chi quel
 *  mese non prende niente: fino a 6 su 110 tra giugno e ottobre 2026) e non
 *  deve gonfiare le uscite. La stima è quella di sempre, per persona: la
 *  media dei suoi ultimi due netti. */
export function stipendiInAttesa(
  db: StipendiDb,
  chiusure: Record<string, string> = {},
): { mese: string; persone: { chiave: string; appalto: string; stima: number }[] } | null {
  const netti = db.netti ?? [];
  const ultimo = netti
    .map((n) => n.mese)
    .sort()
    .pop();
  const foglio = ultimo ? netti.find((n) => n.mese === ultimo) : undefined;
  if (!ultimo || !foglio?.senzaImporto?.length) return null;
  const nettiDi = (mese: string) =>
    new Map(
      (netti.find((n) => n.mese === mese)?.dipendenti ?? []).map((d) => [
        chiaveNome(d.nome),
        Number(d.stipendio) || 0,
      ]),
    );
  const m1 = nettiDi(mesePrima(ultimo));
  const m2 = nettiDi(mesePrima(mesePrima(ultimo)));
  const appaltoDi = (a?: string) => (a ?? "").trim() || "Altri";
  const compilate = new Map<string, number>();
  const gia = new Set<string>();
  for (const d of foglio.dipendenti) {
    gia.add(chiaveNome(d.nome));
    if ((Number(d.stipendio) || 0) > 0.005)
      compilate.set(appaltoDi(d.appalto), (compilate.get(appaltoDi(d.appalto)) ?? 0) + 1);
  }
  const vuote = new Map<string, { chiave: string; appalto: string; stima: number }[]>();
  for (const r of foglio.senzaImporto) {
    const chiave = chiaveNome(r.nome);
    const appalto = appaltoDi(r.appalto);
    const prima = m1.get(chiave) ?? 0;
    if (gia.has(chiave) || prima <= 0.005 || appaltoChiuso(appalto, ultimo, chiusure)) continue;
    gia.add(chiave);
    const due = m2.get(chiave) ?? 0;
    const l = vuote.get(appalto) ?? [];
    // Il mese prima era il mese parziale dell'appalto (1.129.1): non è una
    // base, a ognuno va la sua parte del mese pieno.
    const parz = meseParzialeAppalto(appalto);
    const stima =
      parz && parz.mese === mesePrima(ultimo)
        ? parz.importo / Math.max(1, parz.dipendenti)
        : due > 0.005
          ? (prima + due) / 2
          : prima;
    l.push({ chiave, appalto, stima });
    vuote.set(appalto, l);
  }
  const persone = [...vuote.entries()]
    .filter(([appalto, l]) => l.length > (compilate.get(appalto) ?? 0))
    .flatMap(([, l]) => l);
  return persone.length ? { mese: ultimo, persone } : null;
}

/** Stipendi ancora da pagare, per appalto e mese: dal file "Stipendi Dr"
 *  (netti), tolte le spunte Pagato della tab Stipendi. Mese di pagamento =
 *  mese dopo la competenza; entrano i mesi con pagamento fino a `fino`
 *  (YYYY-MM) compreso, così si vedono anche gli arretrati (settembre non
 *  pagato a ottobre). Gli arretrati si guardano solo fino al mese di
 *  pagamento PRECEDENTE a quello corrente, e solo se quel mese ha almeno
 *  una spunta Pagato: più indietro le spunte non si usavano o sono parziali
 *  (cessati, liquidazioni) e gennaio-agosto 2026 risorgevano come arretrati
 *  nel foglio della proprietà — visto live il 19/10. */
export function stipendiDaPagare(
  db: StipendiDb,
  fino: string,
  meseCorrente: string = fino,
  chiusure: Record<string, string> = {},
): StipendiCassaRiga[] {
  const out: StipendiCassaRiga[] = [];
  for (const n of db.netti ?? []) {
    const mesePag = meseDopo(n.mese);
    if (mesePag > fino) continue;
    const flag = db.pagatiPerMese?.[n.mese] ?? [];
    if (mesePag < mesePrima(meseCorrente)) continue;
    if (mesePag < meseCorrente && flag.length === 0) continue;
    // Le spunte seguono l'abbinamento dei nomi della scheda Stipendi (1.127.2).
    const pagati = pagatiDelMese(db, n.mese);
    const perAppalto = new Map<string, { importo: number; dipendenti: number }>();
    // TFR DA LIQUIDARE (1.127.0, Simone 30/11/2026): la colonna TFR del
    // foglio. Una riga a parte per appalto, con le stesse spunte Pagato degli
    // stipendi. Caso vero: ottobre 2026, 5.167,33 per 18 persone di Posta Doc
    // che il portale non vedeva.
    const tfrPerAppalto = new Map<string, { importo: number; dipendenti: number }>();
    for (const d of n.dipendenti) {
      if (pagati.has(chiaveNome(d.nome))) continue;
      const k = (d.appalto ?? "").trim() || "Altri";
      // Il saldo può comprendere già il TFR (1.129.0, vedi tfrNelSaldo):
      // allora il TFR ancora da versare è la parte del saldo che lo copre e
      // lo stipendio è il resto. Altrimenti il TFR è in più, come prima.
      const saldo = Math.max(0, d.saldo);
      const quotaTfr = tfrDaVersare(d);
      const quotaStip = tfrNelSaldo(d) ? r2(saldo - quotaTfr) : saldo;
      if (quotaTfr > 0.005) {
        const t = tfrPerAppalto.get(k) ?? { importo: 0, dipendenti: 0 };
        t.importo = r2(t.importo + quotaTfr);
        t.dipendenti++;
        tfrPerAppalto.set(k, t);
      }
      if (!(quotaStip > 0.005)) continue;
      const a = perAppalto.get(k) ?? { importo: 0, dipendenti: 0 };
      a.importo = r2(a.importo + quotaStip);
      a.dipendenti++;
      perAppalto.set(k, a);
    }
    for (const [appalto, a] of perAppalto)
      out.push({
        appalto,
        meseCompetenza: n.mese,
        mesePagamento: mesePag,
        importo: a.importo,
        dipendenti: a.dipendenti,
      });
    for (const [appalto, a] of tfrPerAppalto)
      out.push({
        appalto,
        meseCompetenza: n.mese,
        mesePagamento: mesePag,
        importo: a.importo,
        dipendenti: a.dipendenti,
        tfr: true,
      });
  }
  // STIMA per i mesi di competenza dopo l'ultimo caricato (Simone 20/10:
  // "per i mesi futuri devi fare una stima"): media del netto in busta
  // (stipendio) per appalto sugli ultimi due mesi disponibili, senza gli
  // appalti chiusi. Si corregge a mano come le altre righe.
  const mesi = [...new Set((db.netti ?? []).map((n) => n.mese))].sort();
  const ultimo = mesi[mesi.length - 1];
  if (ultimo) {
    // Simone 04/11/2026 ("come hai fatto a fare sto conto"): la stima è PER
    // PERSONA, non per etichetta di appalto. Contano solo i dipendenti
    // presenti nell'ULTIMO mese caricato, ognuno con la media del suo netto
    // sugli ultimi due mesi (se c'era anche nel mese prima) e con l'appalto
    // dell'ultimo mese: chi non c'è più non pesa, chi cambia etichetta
    // ("UFFICIO FIANO" → "UFFICIO FIANO ROMANO") non viene contato due volte
    // e un mese anomalo di una persona pesa la metà.
    const ultimoNetti = (db.netti ?? []).find((n) => n.mese === ultimo);
    const precNetti = (db.netti ?? []).find((n) => n.mese === mesePrima(ultimo));
    const prec = new Map(
      (precNetti?.dipendenti ?? []).map((d) => [chiaveNome(d.nome), Number(d.stipendio) || 0]),
    );
    // Foglio dell'ultimo mese a metà (1.129.0): chi non ha ancora l'importo
    // resta stimato, su una riga a parte accanto a quella vera dell'appalto,
    // con le stesse finestre delle righe vere. E pesa anche nei mesi dopo.
    const attesa = stipendiInAttesa(db, chiusure);
    const pagUltimo = meseDopo(ultimo);
    if (attesa && pagUltimo <= fino && pagUltimo >= mesePrima(meseCorrente)) {
      const perAppalto = new Map<string, { tot: number; dip: number }>();
      for (const p of attesa.persone) {
        const a = perAppalto.get(p.appalto) ?? { tot: 0, dip: 0 };
        a.tot += p.stima;
        a.dip++;
        perAppalto.set(p.appalto, a);
      }
      for (const [appalto, a] of perAppalto)
        out.push({
          appalto,
          meseCompetenza: ultimo,
          mesePagamento: pagUltimo,
          importo: r2(a.tot),
          dipendenti: a.dip,
          stima: true,
          inAttesa: true,
        });
    }
    for (let mese = meseDopo(ultimo); meseDopo(mese) <= fino; mese = meseDopo(mese)) {
      const perAppalto = new Map<string, { tot: number; dip: number }>();
      for (const p of attesa?.persone ?? []) {
        if (appaltoChiuso(p.appalto, mese, chiusure)) continue;
        const a = perAppalto.get(p.appalto) ?? { tot: 0, dip: 0 };
        a.tot += p.stima;
        a.dip++;
        perAppalto.set(p.appalto, a);
      }
      // Appalti il cui ultimo mese caricato è il loro mese parziale (1.129.1):
      // la stima è il mese pieno, non la somma delle persone.
      const pieni = new Map<string, { importo: number; dipendenti: number }>();
      for (const d of ultimoNetti?.dipendenti ?? []) {
        const k = (d.appalto ?? "").trim() || "Altri";
        if (appaltoChiuso(k, mese, chiusure)) continue;
        const imp = Number(d.stipendio) || 0;
        if (imp <= 0.005) continue;
        const parz = meseParzialeAppalto(k);
        if (parz && parz.mese === ultimo) {
          pieni.set(k, parz);
          continue;
        }
        // Il mese prima era il parziale: vale l'ultimo mese da solo.
        const p = parz && parz.mese === mesePrima(ultimo) ? 0 : (prec.get(chiaveNome(d.nome)) ?? 0);
        const stima = p > 0.005 ? (imp + p) / 2 : imp;
        const a = perAppalto.get(k) ?? { tot: 0, dip: 0 };
        a.tot += stima;
        a.dip++;
        perAppalto.set(k, a);
      }
      for (const [k, parz] of pieni) perAppalto.set(k, { tot: parz.importo, dip: parz.dipendenti });
      for (const [appalto, a] of perAppalto)
        out.push({
          appalto,
          meseCompetenza: mese,
          mesePagamento: meseDopo(mese),
          importo: r2(a.tot),
          dipendenti: a.dip,
          stima: true,
          ...(pieni.has(appalto) ? { pieno: true } : {}),
        });
    }
  }
  return out.sort(
    (a, b) =>
      a.mesePagamento.localeCompare(b.mesePagamento) || a.appalto.localeCompare(b.appalto, "it"),
  );
}

/** Un gruppo di controparti ridotto ai suoi pezzi di nome (chiavi canoniche). */
export interface GruppoClientiCassa {
  nome: string;
  token: string[];
}

/** Dai gruppi di controparti del Resoconto (membri: elenco separato da
 *  virgole/righe, oppure la vista salvata JSON {"c":[chiavi]}) ai token con
 *  cui riconoscere le società: una società sta nel gruppo se la sua chiave
 *  canonica CONTIENE uno dei token (stessa regola del Resoconto). */
export function tokenGruppi(
  gruppi: readonly { nome: string; membri: string }[],
): GruppoClientiCassa[] {
  const out: GruppoClientiCassa[] = [];
  for (const g of gruppi) {
    const m = (g.membri ?? "").trim();
    let token: string[] = [];
    if (m.startsWith("{")) {
      try {
        const j = JSON.parse(m) as { c?: unknown };
        if (Array.isArray(j.c)) token = j.c.map((x) => String(x).trim().toLowerCase());
      } catch {
        token = [];
      }
    } else {
      token = m
        .split(/[,;|\n]/)
        .map((x) => chiaveFornitore(x) || x.trim().toLowerCase())
        .filter(Boolean);
    }
    token = token.filter((tk) => tk && tk !== "__nessuno__");
    if (token.length) out.push({ nome: g.nome.trim(), token });
  }
  return out;
}

/** Il gruppo di una società (per nome contenuto), o undefined. A parità vince
 *  il token più lungo, così "healthcare univex" batte "univex". */
export function gruppoDiCliente(
  nome: string,
  gruppi: readonly GruppoClientiCassa[],
): GruppoClientiCassa | undefined {
  const k = chiaveFornitore(nome);
  if (!k) return undefined;
  let best: { g: GruppoClientiCassa; len: number } | undefined;
  for (const g of gruppi)
    for (const tk of g.token)
      if (k.includes(tk) && (!best || tk.length > best.len)) best = { g, len: tk.length };
  return best?.g;
}

/** Le "Altre spese" VARIABILI dei Flussi classici, tipologia per tipologia
 *  (già senza salari, consulenze, fisco e senza i costi fissi, che nel foglio
 *  hanno le loro righe). */
export interface AltreSpeseCassa {
  /** I due mesi pieni della media (YYYY-MM). */
  mesi: readonly string[];
  voci: readonly {
    tip: string;
    /** Media mensile dei due mesi. */
    media: number;
    /** Già uscito nel mese in corso (è già dentro il saldo). */
    corrente: number;
  }[];
}

export interface InputCassa {
  /** Altre spese stimate (facoltative): una riga per i giorni che restano
   *  del mese e una per i primi giorni del mese dopo, fino al limite. */
  altreSpese?: AltreSpeseCassa;
  /** Parco mezzi (modulo Mezzi) per la ripartizione automatica dei fornitori. */
  mezzi?: ParcoPerRipartizione;
  /** Gruppi di controparti (Resoconto → Gruppi) e scelta di unire le entrate
   *  per gruppo invece che per società (Simone 10/11/2026). */
  gruppiClienti?: readonly GruppoClientiCassa[];
  unisciClienti?: boolean;
  /** Data della fotografia (YYYY-MM-DD). */
  oggi: string;
  /** Fino a quando guardare (YYYY-MM-DD), oltre la fine del mese. */
  limite: string;
  saldo: number;
  attive: readonly FatturaConStato[];
  passive: readonly FatturaConStato[];
  esclusioni: readonly { nome: string; mese?: string; meseFine?: string }[];
  infoFornitori: ReadonlyMap<string, FornitoreInfo>;
  fiscale: readonly ScadenzaFiscale[];
  fissi: readonly CostoFisso[];
  /** Movimenti bancari: gli accrediti dal primo del mese sono le ENTRATE;
   *  un costo fisso già uscito nel mese non si ripropone. */
  movimenti: readonly {
    id?: string;
    cliente?: string;
    descrizione?: string;
    importo: number;
    dataContabile: string;
  }[];
  stipendi: readonly StipendiCassaRiga[];
  /** Termini di pagamento (facoltativi): servono solo a sapere il mese di
   *  competenza di una fattura quando il bonifico dice "competenza agosto". */
  termini?: readonly TerminePagamento[];
  db: CassaDb;
}

/** Fattura passiva ancora aperta su Aruba ma con il pagamento già in banca. */
export interface PagataInBanca {
  nomeFile: string;
  fornitore: string;
  numero: string;
  importo: number;
  /** Data del pagamento in banca (YYYY-MM-DD). */
  data: string;
  modo: "singolo" | "somma" | "rate";
}

/** Un fornitore che paga in compensazione (1.116.0): quello che gli dobbiamo
 *  non è un'uscita e non è più una riga negativa tra gli entranti: si toglie
 *  dalle fatture attese dello stesso cliente. */
export interface CompensazioneCassa {
  /** "comp|mese|fornitore": lo stato `x` su questa chiave la esclude. */
  chiave: string;
  fornitore: string;
  /** Quanto gli dobbiamo (positivo): le sue fatture aperte entro il limite. */
  importo: number;
  /** Quanto è stato tolto dalle fatture attese del cliente. */
  scalato: number;
  /** Il cliente a cui appartiene (quello delle fatture da cui si scala). */
  cliente?: string;
  /** La chiave di quel cliente (o gruppo): il suo conto in `posizioni`. */
  chiaveCliente?: string;
  /** Esclusa a mano: non si scala. */
  esclusa: boolean;
  documenti: number;
  numeri: string;
}

/** IL CONTO DI UNA SOCIETÀ nel foglio (1.119.0, Simone 16/11/2026: "quando
 *  metto un accordo deve ragionare sul movimento delle compensazioni e del
 *  debito residuo"). Per ogni società che ha un accordo o una compensazione,
 *  la catena completa dei numeri, nell'ordine in cui il foglio li lavora:
 *  fatture attese − compensazione = debito residuo; di quello, quanto entra
 *  ora (l'accordo) e quanto resta da incassare più avanti (Standby). */
export interface PosizioneCassa {
  /** Chiave della controparte (cliente o "g:gruppo"): la stessa con cui si
   *  salva l'accordo. Per una compensazione che non trova il suo cliente tra
   *  le entrate: "comp:" + fornitore. */
  chiave: string;
  nome: string;
  /** Fatture attese entro il limite, al lordo: prima della compensazione.
   *  Senza quelle messe a mano nello Standby 2. */
  fatture: number;
  documenti: number;
  /** Tolto dalle fatture per compensazione (quello che le dobbiamo noi). */
  compensazione: number;
  /** Debito residuo della società = fatture − compensazione. */
  residuo: number;
  /** L'importo scritto in "Entra ora" (assente = nessun accordo: entra tutto). */
  accordo?: number;
  /** Quanto di quell'accordo è già arrivato in banca da quando è stato
   *  scritto: si toglie da quello che deve ancora entrare (1.121.0). */
  accordoArrivato: number;
  /** Tolto dalle fatture attese perché già arrivato in banca e non ancora
   *  registrato su Aruba (1.121.0). `fatture` è già al netto di questo. */
  giaInBanca: number;
  /** Quanto entra nel conto del mese. */
  entra: number;
  /** Quanto resta da incassare più avanti (blocco "Standby" delle entrate). */
  resta: number;
  /** Compensazione che non ha trovato fatture da cui scalarsi: è quello che
   *  dobbiamo ancora noi a questa società, e sta fuori dal foglio. */
  daDare: number;
  /** Le compensazioni che la riguardano (con la × che le esclude). */
  compensazioni: CompensazioneCassa[];
}

export interface EsitoCassa {
  /** Compensazioni del mese, fornitore per fornitore. */
  compensazioni: CompensazioneCassa[];
  /** Il conto delle società con un accordo o una compensazione: per il
   *  riquadro "Accordi e compensazioni" sotto il foglio. */
  posizioni: PosizioneCassa[];
  /** Già pagate in banca, da chiudere su Aruba (Simone 12/11/2026): non
   *  stanno tra le uscite, altrimenti conterebbero due volte. */
  pagateInBanca: PagataInBanca[];
  /** Accrediti arrivati in banca che Aruba non conosce ancora, con le fatture
   *  attese da cui sono stati scalati (1.121.0). */
  incassateInBanca: IncassoInBanca[];
  /** Fatture attese con la data dopo il limite: nel foglio, fuori dal conto. */
  future: RigaCassa[];
  righe: RigaCassa[];
  /** Fuori orizzonte: scadenza oltre il limite e nessuna scelta a mano. */
  oltre: RigaCassa[];
  /** RID/RiBa già scaduti: la banca li ha già presi, stanno fuori dal foglio
   *  (Simone 02/11/2026: "come mai non sono stati scalati i RID"). */
  addebitate: RigaCassa[];
  totali: TotaliCassa;
}

const MESI_IT = [
  "gen",
  "feb",
  "mar",
  "apr",
  "mag",
  "giu",
  "lug",
  "ago",
  "set",
  "ott",
  "nov",
  "dic",
];
export function etichettaMeseCassa(yyyymm: string): string {
  const [y, m] = yyyymm.split("-");
  return `${MESI_IT[Number(m) - 1] ?? m} ${y}`;
}

const MESI_LUNGHI = [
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
];
/** Intestazione della colonna dei prossimi giorni come nel foglio: "1-5 novembre". */
export function etichettaProssimi(limite: string): string {
  const g = Number(limite.slice(8, 10));
  const m = MESI_LUNGHI[Number(limite.slice(5, 7)) - 1] ?? limite.slice(5, 7);
  return `1-${g} ${m}`;
}
/** Etichetta corta del totale: "da pagare 1-5/11". */
export function etichettaProssimiBreve(limite: string): string {
  return `1-${Number(limite.slice(8, 10))}/${limite.slice(5, 7)}`;
}

/** Scadenze fiscali "previsionali" (stime del consulente): non entrano. */
export function scadenzaPrevisionale(sc: ScadenzaFiscale): boolean {
  return /previsional/i.test([sc.voce, sc.periodo, sc.modalita, sc.note].join(" "));
}

/** Le tre righe fiscali del foglio (Simone 02/11/2026). */
export type GruppoFiscale = "fiscale" | "iva" | "banca";
export const NOME_GRUPPO_FISCALE: Record<GruppoFiscale, string> = {
  fiscale: "Fiscale",
  iva: "IVA",
  banca: "Banca",
};
/** "Banca" = rate di finanziamento; "IVA" = solo l'IVA DA PAGARE, cioè la
 *  liquidazione alla sua scadenza naturale (Simone 04/11/2026); le
 *  rateizzazioni dell'IVA ("IVA APRILE" pagata a novembre, e le "rate")
 *  stanno nel Fiscale insieme agli F24. */
export function gruppoFiscale(
  sc: Pick<ScadenzaFiscale, "voce" | "categoria"> &
    Partial<Pick<ScadenzaFiscale, "periodo" | "anno" | "dataPagamento">>,
): GruppoFiscale {
  if (sc.categoria === "finanziamento") return "banca";
  if (sc.categoria === "corrente" && /\biva\b/i.test(sc.voce) && ivaDaPagare(sc)) return "iva";
  return "fiscale";
}

/** Chiave della SINGOLA scadenza fiscale nel foglio (1.129.0, Simone
 *  11/12/2026: "rendimele anche separabili manualmente"). Voce, anno, periodo
 *  e data di pagamento, senza l'importo: se nel file cambia la cifra la
 *  decisione resta, se cambia la data è un'altra scadenza. Due scadenze con
 *  la stessa chiave (caso vero: due "IVA II TRIMESTRE" al 31/12/2026) si
 *  distinguono col numero d'ordine nel file, dalla seconda in poi. */
export function chiaveScadenzaCassa(
  sc: Pick<ScadenzaFiscale, "voce" | "anno" | "periodo" | "dataPagamento">,
  ordine = 1,
): string {
  const base = `fiscv|${sc.voce.trim()}|${sc.anno ?? ""}|${(sc.periodo ?? "").trim()}|${sc.dataPagamento.slice(0, 10)}`;
  return ordine > 1 ? `${base}|${ordine}` : base;
}

/** Scadenza naturale dell'IVA del periodo: mensile = 16 del mese dopo;
 *  trimestrale = 16/05, 20/08, 16/11 e 16/03 dell'anno dopo; annuale = 16/03
 *  dell'anno dopo; acconto = 27/12. null se il periodo non si capisce. */
export function scadenzaNaturaleIva(
  periodo: string,
  anno: number | undefined,
  data: string,
): string | null {
  const p = periodo.trim().toLowerCase();
  const a = anno ?? Number(data.slice(0, 4));
  if (!Number.isFinite(a)) return null;
  const pad = (n: number) => String(n).padStart(2, "0");
  const m = MESI_LUNGHI.indexOf(p) + 1;
  if (m > 0) return m === 12 ? `${a + 1}-01-16` : `${a}-${pad(m + 1)}-16`;
  const tri = /^(iv|iii|ii|i)\b/.exec(p);
  if (tri && /trim/.test(p)) {
    const t = tri[1];
    if (t === "i") return `${a}-05-16`;
    if (t === "ii") return `${a}-08-20`;
    if (t === "iii") return `${a}-11-16`;
    return `${a + 1}-03-16`;
  }
  if (/annual/.test(p)) return `${a + 1}-03-16`;
  if (/acconto/.test(p)) return `${a}-12-27`;
  return null;
}

/** IVA "da pagare" = pagata entro 45 giorni dalla sua scadenza naturale;
 *  più in là è una rateizzazione. Periodo non riconosciuto = da pagare. */
function ivaDaPagare(
  sc: Partial<Pick<ScadenzaFiscale, "periodo" | "anno" | "dataPagamento">>,
): boolean {
  if (!sc.dataPagamento) return true;
  const nat = scadenzaNaturaleIva(sc.periodo ?? "", sc.anno, sc.dataPagamento);
  if (!nat) return true;
  const utc = (iso: string) =>
    Date.UTC(Number(iso.slice(0, 4)), Number(iso.slice(5, 7)) - 1, Number(iso.slice(8, 10)));
  return Math.abs((utc(sc.dataPagamento) - utc(nat)) / 86400000) <= 45;
}

type Grezza = Omit<
  RigaCassa,
  | "secchio"
  | "secchioAuto"
  | "nota"
  | "contestata"
  | "standbyIncasso"
  | "parcheggiata"
  | "daSollecitare"
  | "importoOrigine"
  | "priorita"
  | "dataScelta"
> & {
  /** Chiave con cui la riga era salvata prima (entranti per cliente, fino
   *  alla 1.97.x): le decisioni prese allora valgono ancora. */
  chiaveVecchia?: string;
};

function elencoNumeri(numeri: readonly string[]): string {
  const n = numeri.length;
  const testa = numeri.slice(0, 3).join(", ");
  return n > 3 ? `${testa} +${n - 3}` : testa;
}

const giorniTra = (a: string, b: string) =>
  Math.round(
    (Date.UTC(Number(b.slice(0, 4)), Number(b.slice(5, 7)) - 1, Number(b.slice(8, 10))) -
      Date.UTC(Number(a.slice(0, 4)), Number(a.slice(5, 7)) - 1, Number(a.slice(8, 10)))) /
      86400000,
  );
const piuGiorni = (iso: string, n: number): string => {
  const d = new Date(`${iso}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
};
const euroIt = (n: number): string =>
  n.toLocaleString("it-IT", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

/** Fatture ricorrenti STIMATE (Simone 04/11/2026: "i carburanti arrivano
 *  ogni 15 giorni, guarda l'andamento e replicalo"): per i fornitori con
 *  `stimaGiorni` sulla scheda (ENI e Kuwait = 15), dopo l'ultima fattura
 *  vera si aggiunge una riga per ogni fattura attesa entro il limite.
 *  Importo = media delle ultime sei fatture; date = con la cadenza di 15
 *  giorni il 15 e l'ultimo del mese (come fanno ENI e Kuwait), altrimenti
 *  ogni N giorni; scadenza = data + ritardo tipico delle ultime (mediana),
 *  con la regola di fine mese. Quando la fattura vera arriva, la stima di
 *  quella data sparisce da sola: si riparte sempre dall'ultima fattura vera.
 *
 *  1.131.0 (Simone 18 e 21/12/2026). Il 17/12 le due righe di stima dei
 *  carburanti sono state azzerate a mano: dicevano solo "fattura attesa il
 *  15/12 · RID" e sono state prese per il RID del 15/12, appena passato.
 *  Tre cose:
 *  - la riga dice QUANDO è previsto l'addebito e mostra l'ultimo che la banca
 *    ha già preso da quel fornitore (dai movimenti, col nome del movimento);
 *  - (regola della 1.131.0, tolta con la 1.133.3: "passato il giorno della
 *    stima, la stima non c'è più", cioè via dal giorno dopo quello in cui la
 *    fattura era attesa);
 *  - RID e RiBa escono il giorno della scadenza: la regola di fine mese
 *    ("scade l'ultimo, si paga il primo") vale per i bonifici, non per loro.
 *
 *  1.133.3 (Simone 22 e 23/12/2026: "ma i 15000 enilive che passano il
 *  30/12"). LA STIMA RESTA FINO AL GIORNO DELL'ADDEBITO. Con la regola della
 *  1.131.0 la stima usciva il giorno dopo quello in cui la fattura era attesa:
 *  la fattura Enilive di metà dicembre non era ancora arrivata, la stima era
 *  uscita il 16/12 e l'addebito del 30/12 non stava più da nessuna parte nel
 *  foglio. Un costo esce dal foglio per un fatto, non per una data: o arriva
 *  la fattura vera (e si riparte da lei), o arriva il giorno dell'addebito
 *  (e da lì si vede in banca). Passato il giorno atteso senza fattura, la
 *  riga lo dice: "non ancora arrivata" (`addebito.attesaDal`). */
export function stimeFattureRicorrenti(
  passive: readonly FatturaConStato[],
  info: ReadonlyMap<string, FornitoreInfo>,
  oggi: string,
  limite: string,
  esclusioni: readonly { nome: string; mese?: string; meseFine?: string }[] = [],
  mezzi?: ParcoPerRipartizione,
  movimenti: readonly { cliente?: string; importo: number; dataContabile: string }[] = [],
): Grezza[] {
  const out: Grezza[] = [];
  // L'ultimo addebito che la banca ha già preso da un fornitore: l'uscita più
  // recente il cui NOME combacia (anche un nome corto, se è tutto il nome).
  const ultimoAddebito = (fornitore: string): { data: string; importo: number } | undefined => {
    const suo = new Map<string, boolean>();
    let u: { data: string; importo: number } | undefined;
    for (const m of movimenti) {
      if (!(m.importo < -0.005)) continue;
      const d = (m.dataContabile ?? "").slice(0, 10);
      if (!d || d > oggi || (u && d <= u.data)) continue;
      const nome = m.cliente ?? "";
      let v = suo.get(nome);
      if (v == null) {
        v = stessaControparte(nome, fornitore, true);
        suo.set(nome, v);
      }
      if (v) u = { data: d, importo: r2(Math.abs(m.importo)) };
    }
    return u;
  };
  const perForn = new Map<string, FatturaConStato[]>();
  for (const x of passive) {
    if (isNotaCredito(x.f.tipoDocumento) || /stornat/i.test(x.f.incassoAruba ?? "")) continue;
    const k = chiaveFornitore(x.f.cliente);
    if (!((info.get(k)?.stimaGiorni ?? 0) > 0)) continue;
    const lista = perForn.get(k) ?? [];
    lista.push(x);
    perForn.set(k, lista);
  }
  for (const [k, fatt] of perForn) {
    fatt.sort((a, b) => a.f.dataDocumento.localeCompare(b.f.dataDocumento));
    const ultime = fatt.slice(-6);
    const ultima = ultime[ultime.length - 1];
    const cadenza = info.get(k)?.stimaGiorni ?? 15;
    const media = r2(ultime.reduce((s, x) => s + Math.abs(x.f.totale), 0) / ultime.length);
    if (media <= 0.005) continue;
    const mod = modalitaFattura(ultima.f, info);
    const certa = mod !== "altro";
    const scadDi = (iso: string) => (certa ? iso.slice(0, 10) : scadenzaEffettiva(iso));
    const ritardi = ultime
      .filter((x) => x.s.scadenza)
      .map((x) => giorniTra(x.f.dataDocumento, scadDi(x.s.scadenza)))
      .filter((n) => n >= 0 && n <= 120)
      .sort((a, b) => a - b);
    const ritardo = ritardi.length ? ritardi[Math.floor(ritardi.length / 2)] : cadenza;
    const ultimo = certa ? ultimoAddebito(ultima.f.cliente) : undefined;
    const tip = (ultima.f.tipologiaCosto ?? info.get(k)?.macrovoce ?? "").trim();
    const cli = (ultima.f.clienteRif ?? info.get(k)?.appalto ?? "").trim();
    let data = ultima.f.dataDocumento;
    for (let i = 0; i < 24; i++) {
      if (cadenza === 15) {
        // il 15 e l'ultimo del mese: dopo una fattura di metà mese (fino al
        // 20) viene quella di fine mese, dopo una di fine mese il 15 del mese dopo
        data =
          Number(data.slice(8, 10)) <= 20 ? fineMese(data) : `${meseDopo(data.slice(0, 7))}-15`;
      } else data = piuGiorni(data, cadenza);
      const scad = scadDi(piuGiorni(data, ritardo));
      if (scad > limite) break;
      // La stima resta fino al giorno dell'addebito (1.133.3): quel giorno
      // esce come ogni RID. Non esce più quando passa il giorno della fattura.
      if (scad <= oggi) continue;
      // La fattura era attesa in un giorno già passato e non è arrivata.
      const attesaDal = data < oggi ? data : undefined;
      if (esclusaDaFlussi(esclusioni, ultima.f.cliente, scad.slice(0, 7))) continue;
      out.push({
        chiave: `pstima|${k}|${data}`,
        tipo: "passiva",
        controparte: ultima.f.cliente,
        descrizione: `stima · fattura attesa il ${ddmm(data)}${attesaDal ? ", non ancora arrivata" : ""}${certa ? ` · addebito previsto il ${ddmm(scad)}` : ""} · media delle ultime ${ultime.length}${certa ? ` · ${mod.toUpperCase()}` : ""}${ultimo ? ` · ultimo addebito in banca il ${ddmm(ultimo.data)}: ${euroIt(ultimo.importo)}` : ""}`,
        addebito: certa
          ? { previsto: scad, ultimo, ...(attesaDal ? { attesaDal } : {}) }
          : undefined,
        importo: media,
        scadenza: scad,
        certa,
        entrata: false,
        documenti: 1,
        editabile: true,
        modalita: certa ? mod.toUpperCase() : undefined,
        stima: true,
        tipologia: tip || undefined,
        cliente: cli || undefined,
        quote: quoteFornitore(info.get(k), ultima.f.cliente, mezzi),
        promemoria: info.get(k)?.promemoria || undefined,
      });
    }
  }
  return out;
}

export function costruisciCassa(input: InputCassa): EsitoCassa {
  const { oggi, limite } = input;
  const fm = fineMese(oggi);
  const meseCorr = oggi.slice(0, 7);
  // Le decisioni salvate in un altro mese valgono anche in questo (1.127.1):
  // vedi `riportaStatiCassa`. Se il foglio le ha già riportate non cambia nulla.
  const statiMese = riportaStatiCassa(input.db.stati, meseCorr);
  const db: CassaDb = statiMese === input.db.stati ? input.db : { ...input.db, stati: statiMese };
  const inizioMese = `${meseCorr}-01`;
  const stato = (k: string): StatoRigaCassa => db.stati[k] ?? {};
  const secchioAuto = (scadenza: string): SecchioCassa | "oltre" =>
    scadenza <= fm ? "ora" : scadenza <= limite ? "prossimi" : "oltre";

  const grezze: Grezza[] = [];

  // ENTRATE arrivate: accrediti in banca dal primo del mese alla data.
  const incassi = input.movimenti
    .filter((m) => m.importo > 0.005)
    .map((m) => ({ ...m, d: m.dataContabile.slice(0, 10) }))
    .filter((m) => m.d >= inizioMese && m.d <= oggi)
    .sort((a, b) => a.d.localeCompare(b.d));
  // Entrate unite per gruppo (Simone 10/11/2026): le società dello stesso
  // gruppo di controparti stanno su una riga sola col nome del gruppo.
  const grpDi = (nome: string) =>
    input.unisciClienti ? gruppoDiCliente(nome, input.gruppiClienti ?? []) : undefined;
  for (const m of incassi) {
    const nome = (m.cliente || m.descrizione || "").trim();
    const grp = grpDi(nome);
    grezze.push({
      chiave: `inc|${m.id ?? `${m.d}|${m.importo}|${chiaveCliente(nome)}`}`,
      tipo: "incasso",
      controparte: grp?.nome ?? nome,
      membriClienti: grp ? [nome] : undefined,
      descrizione: ddmm(m.d),
      importo: r2(m.importo),
      scadenza: m.d,
      certa: true,
      entrata: true,
      documenti: 1,
      editabile: false,
    });
  }
  // GIÀ INCASSATE IN BANCA (1.121.0, Simone 17-18/11/2026: "occhio che
  // Number 1 è entrato", "prova a vedere se lo riconosce dai movimenti di
  // banca"). Tra il bonifico del cliente e la registrazione su Aruba la
  // fattura restava tra gli entranti e il saldo era già salito: contava due
  // volte. Ora gli accrediti degli ultimi 45 giorni che Aruba non conosce si
  // scalano dalle fatture attese di quel cliente (vedi `incassiInBanca`).
  // Lo stato `x` sulla chiave "incb|accredito" rifiuta l'aggancio.
  const rifiutati = new Set(
    Object.entries(db.stati)
      .filter(([k, v]) => k.startsWith("incb|") && v.x)
      .map(([k]) => k.slice(5)),
  );
  const inBanca = incassiInBanca(input.attive, input.movimenti, oggi, {
    rifiutati,
    competenza: (x) =>
      competenzaDi(
        x.f,
        Boolean(
          terminePerCliente(x.f.cliente, input.termini ?? [], "Emessa")?.competenzaPrecedente,
        ),
      ),
  });
  const inBancaPerChiave = new Map<string, number>();
  // ENTRATE attese: fatture attive aperte con scadenza entro il limite,
  // una riga per cliente (l'importo si corregge a mano con quello che il
  // cliente annuncia). Esclusioni dei Flussi rispettate.
  // Simone 04/11/2026 ("una riga per fattura entrante se ha date diverse"):
  // una riga per cliente E scadenza — le fatture dello stesso cliente con
  // la stessa scadenza stanno insieme, quelle con date diverse su righe
  // diverse.
  const gruppiAtt = new Map<
    string,
    {
      nome: string;
      k: string;
      importo: number;
      n: number;
      scad: string;
      numeri: string[];
      membri: Set<string>;
      unito: boolean;
      /** Standby scelto fattura per fattura (1.122.0); vuoto = nessuna scelta. */
      dove?: SceltaFattura;
      file: string[];
    }
  >();
  for (const x of input.attive) {
    const lordo = residuoAperto(x);
    if (lordo <= 1 || !x.s.scadenza) continue;
    const scad = scadenzaEffettiva(x.s.scadenza);
    // Dalla 1.125.0 le fatture che scadono DOPO il limite non si saltano più:
    // fanno le loro righe, che finiscono in `future` (fuori dal conto).
    if (esclusaDaFlussi(input.esclusioni, x.f.cliente, scad.slice(0, 7))) continue;
    const grp = grpDi(x.f.cliente);
    const k = grp ? `g:${chiaveCliente(grp.nome)}` : chiaveCliente(x.f.cliente);
    // Quello che è già arrivato in banca non è più da incassare.
    const arrivato = r2(Math.min(lordo, inBanca.perFattura.get(x.f.nomeFile) ?? 0));
    if (arrivato > 0.005) inBancaPerChiave.set(k, r2((inBancaPerChiave.get(k) ?? 0) + arrivato));
    const res = r2(lordo - arrivato);
    if (res <= 1) continue;
    // Le fatture mandate in standby una per una stanno su una riga loro
    // (stesso cliente e scadenza, ma nel blocco scelto).
    const dove = sceltaFatturaDi(db.stati, x.f.nomeFile);
    const kd = `${k}|${scad}${dove ? `|${dove}` : ""}`;
    const g = gruppiAtt.get(kd) ?? {
      nome: grp?.nome ?? x.f.cliente,
      k,
      importo: 0,
      n: 0,
      scad,
      numeri: [],
      membri: new Set<string>(),
      unito: Boolean(grp),
      dove,
      file: [],
    };
    g.importo = r2(g.importo + res);
    g.n++;
    g.numeri.push(x.f.numero);
    g.membri.add(x.f.cliente);
    g.file.push(x.f.nomeFile);
    gruppiAtt.set(kd, g);
  }
  for (const g of gruppiAtt.values())
    grezze.push({
      chiave: `attc|${meseCorr}|${g.k}|${g.scad}${g.dove === "standby" ? "|s1" : g.dove === "standby2" ? "|s2" : ""}`,
      // Fino alla 1.97.x la riga era una per cliente: le decisioni prese
      // allora (standby, nota, data) si ereditano se la riga nuova non ne ha.
      // Il "nascondi" no (1.125.0): vedi dove si leggono gli stati.
      chiaveVecchia: g.unito ? undefined : `attc|${meseCorr}|${g.k}`,
      sceltaFattura: g.dove,
      fatture: g.file,
      tipo: "attiva",
      controparte: g.nome,
      membriClienti: g.unito ? [...g.membri] : undefined,
      chiaveControparte: g.k,
      descrizione: `${g.unito ? `${[...g.membri].join(", ")} · ` : ""}${g.n} fatt. ${elencoNumeri(g.numeri)} · scad. ${ddmm(g.scad)}`,
      importo: g.importo,
      scadenza: g.scad,
      certa: false,
      entrata: true,
      documenti: g.n,
      editabile: true,
    });
  // USCITE: fatture passive aperte, una riga per fornitore e colonna
  // automatica (RID/RiBa = certe). Le decisioni (standby, nota) restano
  // sul fornitore anche quando arrivano fatture nuove.
  const gruppiPas = new Map<
    string,
    {
      nome: string;
      auto: SecchioCassa | "oltre";
      importo: number;
      n: number;
      scad: string;
      mods: Set<string>;
      numeri: string[];
      /** "numero: causale" delle fatture (Simone 04/11/2026). */
      causali: string[];
      tip: Map<string, number>;
      cli: Map<string, number>;
    }
  >();
  // RID/RiBa già SCADUTI: la banca li ha già addebitati (il saldo li ha già
  // dentro), quindi non sono più "da pagare": vanno in una lista a parte,
  // solo informativa — Simone 02/11/2026 ("come mai non sono stati scalati").
  const addebitate: RigaCassa[] = [];
  // Fornitori che PAGANO IN COMPENSAZIONE (spunta sulla scheda fornitore —
  // Simone 04/11/2026: Ceva, Number1, Univex…): le loro fatture non sono
  // uscite, si scalano dagli entranti con una riga negativa per fornitore.
  const gruppiComp = new Map<
    string,
    { nome: string; importo: number; n: number; scad: string; numeri: string[] }
  >();
  // GIÀ PAGATE IN BANCA (Simone 12/11/2026: "Bin Consulenze è stato pagato,
  // perché lo trovo ancora in cassa?"). Una passiva aperta su Aruba ma con il
  // bonifico già uscito (stesso fornitore, stesso importo, dopo la data
  // fattura) non è più un'uscita: il saldo è già sceso. Esce dal foglio e va
  // nell'elenco "già pagate in banca", finché Aruba non la chiude. Lo stato
  // "pagb|file" con la × rifiuta l'aggancio (non era quel pagamento).
  const agganci = agganciaPagamenti(input.passive, input.movimenti, "Ricevuta");
  const pagateInBanca: PagataInBanca[] = [];
  for (const x of input.passive) {
    const res = residuoAperto(x);
    if (res <= 1 || !x.s.scadenza) continue;
    // RID E RIBA ESCONO IL GIORNO DELLA SCADENZA (1.131.0, Simone 21/12/2026:
    // "Califano Carrelli perché la riba me le dà dal 1 al 15 gennaio quando
    // la riba scade il 31/12?", "Kion anche scade il 31/12"). La regola di
    // fine mese ("scade l'ultimo, si paga il primo del mese dopo") è dei
    // bonifici: un addebito automatico la banca lo prende il giorno scritto.
    const mod = modalitaFattura(x.f, input.infoFornitori);
    const scad = mod !== "altro" ? x.s.scadenza.slice(0, 10) : scadenzaEffettiva(x.s.scadenza);
    if (esclusaDaFlussi(input.esclusioni, x.f.cliente, scad.slice(0, 7))) continue;
    const aggancio = agganci.get(x.f.nomeFile);
    if (aggancio && !db.stati[`pagb|${x.f.nomeFile}`]?.x) {
      pagateInBanca.push({
        nomeFile: x.f.nomeFile,
        fornitore: x.f.cliente,
        numero: x.f.numero,
        importo: r2(res),
        data: aggancio.data,
        modo: aggancio.modo,
      });
      continue;
    }
    const info = input.infoFornitori.get(chiaveFornitore(x.f.cliente));
    if (info?.compensa) {
      if (scad > limite) continue;
      const kc = chiaveFornitore(x.f.cliente);
      const c = gruppiComp.get(kc) ?? { nome: x.f.cliente, importo: 0, n: 0, scad, numeri: [] };
      c.importo = r2(c.importo + res);
      c.n++;
      if (scad < c.scad) c.scad = scad;
      c.numeri.push(x.f.numero);
      gruppiComp.set(kc, c);
      continue;
    }
    const auto = secchioAuto(scad);
    const addebitata = mod !== "altro" && scad <= oggi;
    const k = `${chiaveCliente(x.f.cliente)}|${auto}${addebitata ? "|add" : ""}`;
    const g = gruppiPas.get(k) ?? {
      nome: x.f.cliente,
      auto,
      importo: 0,
      n: 0,
      scad,
      mods: new Set<string>(),
      numeri: [],
      causali: [],
      tip: new Map<string, number>(),
      cli: new Map<string, number>(),
    };
    g.importo = r2(g.importo + res);
    g.n++;
    if (scad < g.scad) g.scad = scad;
    g.mods.add(mod);
    g.numeri.push(x.f.numero);
    // Causale scritta in fattura ("segnare per ogni fattura da pagare anche
    // la causale", Simone 04/11/2026): nel dettaglio della riga.
    const causale = (x.f.oggetto ?? "").replace(/\s+/g, " ").trim();
    if (causale) g.causali.push(`${x.f.numero}: ${causale.slice(0, 80)}`);
    // Tipologia e cliente della fattura (poi macrovoce/appalto del fornitore).
    const tip = (x.f.tipologiaCosto ?? info?.macrovoce ?? "").trim();
    const cli = (x.f.clienteRif ?? info?.appalto ?? "").trim();
    if (tip) g.tip.set(tip, (g.tip.get(tip) ?? 0) + 1);
    if (cli) g.cli.set(cli, (g.cli.get(cli) ?? 0) + 1);
    gruppiPas.set(k, g);
  }
  const piuFrequente = (m: Map<string, number>): string | undefined =>
    [...m.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))[0]?.[0];
  for (const [k, g] of gruppiPas) {
    const certa = g.mods.size > 0 && ![...g.mods].includes("altro");
    const mod = certa ? [...g.mods][0].toUpperCase() : "";
    const riga: Grezza = {
      chiave: `pasg|${k}`,
      tipo: "passiva",
      controparte: g.nome,
      promemoria: input.infoFornitori.get(chiaveFornitore(g.nome))?.promemoria || undefined,
      descrizione: `${g.n} fatt. ${elencoNumeri(g.numeri)} · scad. ${ddmm(g.scad)}${mod ? ` · ${mod}` : ""}${
        g.causali.length
          ? ` · ${g.causali.slice(0, 4).join(" · ")}${g.causali.length > 4 ? " …" : ""}`
          : ""
      }`,
      importo: g.importo,
      scadenza: g.scad,
      certa,
      entrata: false,
      documenti: g.n,
      editabile: false,
      modalita: mod || undefined,
      tipologia: piuFrequente(g.tip),
      cliente: piuFrequente(g.cli),
      quote: quoteFornitore(input.infoFornitori.get(chiaveFornitore(g.nome)), g.nome, input.mezzi),
    };
    if (k.endsWith("|add") && certa) {
      addebitate.push({
        ...riga,
        importoOrigine: riga.importo,
        secchio: "ora",
        secchioAuto: "ora",
        standbyIncasso: false,
        parcheggiata: false,
        daSollecitare: false,
        nota: "",
        contestata: false,
        dataScelta: false,
      });
      continue;
    }
    grezze.push(riga);
  }
  // Stipendi: netti non pagati per appalto, il 10 del mese di pagamento.
  for (const s of input.stipendi) {
    grezze.push({
      // "stipa" = stima per chi nel foglio del mese non ha ancora l'importo:
      // chiave sua, perché lo stesso appalto può avere anche la riga vera.
      chiave: `${s.tfr ? "tfr" : s.inAttesa ? "stipa" : "stip"}|${s.meseCompetenza}|${s.appalto}`,
      tipo: "stipendi",
      controparte: `${s.tfr ? "TFR" : "Stipendi"} ${s.appalto}`,
      descrizione: `${s.stima ? "stima · " : ""}${etichettaMeseCassa(s.meseCompetenza)} · ${s.dipendenti} dip.${s.inAttesa ? " senza importo nel foglio" : ""}${s.pieno ? " · mese pieno" : ""}`,
      importo: s.importo,
      scadenza: `${s.mesePagamento}-10`,
      certa: true,
      entrata: false,
      appalto: s.appalto,
      documenti: s.dipendenti,
      editabile: true,
      stima: s.stima,
      tipologia: "Stipendi",
      cliente: s.appalto,
    });
  }
  // Fiscale: scadenze non pagate (anche scadute), senza le "previsionali",
  // in TRE righe per colonna (Simone 02/11/2026): "Fiscale" = F24 e
  // rateizzazioni (di F24 e di IVA, categoria "rate"), "IVA" = l'IVA
  // corrente (si parcheggia o si paga), "Banca" = rate di finanziamento.
  const gruppiFis = new Map<
    string,
    {
      gruppo: GruppoFiscale;
      auto: SecchioCassa | "oltre";
      importo: number;
      n: number;
      scad: string;
      voci: string[];
      dett: VoceDettaglioCassa[];
    }
  >();
  // SCADENZE SEPARATE A MANO (1.129.0, Simone 11/12/2026: "metti in stand by
  // del fiscale per questo mese irap, redditi e tassazione sugli utili",
  // "rendimele anche separabili manualmente"). La riga Fiscale si spostava
  // solo tutta insieme. Ogni scadenza ha la sua chiave: con una decisione
  // sua (colonna, nota, importo) esce dal gruppo e sta su una riga a parte,
  // che si sposta come le altre; tolta la decisione torna con le altre.
  // L'ordine tra scadenze uguali conta anche quelle già pagate, così la
  // chiave non cambia quando la prima viene saldata.
  const ordineFis = new Map<string, number>();
  for (const sc of input.fiscale) {
    if (!sc.dataPagamento) continue;
    const base = chiaveScadenzaCassa(sc);
    const ordine = (ordineFis.get(base) ?? 0) + 1;
    ordineFis.set(base, ordine);
    if (sc.pagato || scadenzaPrevisionale(sc)) continue;
    const scad = sc.dataPagamento.slice(0, 10);
    const auto = secchioAuto(scad);
    const gruppo = gruppoFiscale(sc);
    // Rata di finanziamento ad ADDEBITO automatico già scaduta: come i RID,
    // la banca l'ha già presa (sta nel saldo), non è più da pagare.
    if (scad <= oggi && /addebit|\brid\b|riba/i.test(sc.modalita ?? "")) {
      addebitate.push({
        chiave: `fisc|${sc.id ?? `${sc.voce}|${scad}`}`,
        tipo: "fiscale",
        controparte: `${NOME_GRUPPO_FISCALE[gruppo]} · ${sc.voce}`,
        descrizione: [sc.periodo, sc.modalita].filter(Boolean).join(" · "),
        importo: r2(Math.abs(sc.importo)),
        importoOrigine: r2(Math.abs(sc.importo)),
        scadenza: scad,
        certa: true,
        entrata: false,
        secchio: "ora",
        secchioAuto: "ora",
        standbyIncasso: false,
        parcheggiata: false,
        daSollecitare: false,
        nota: "",
        contestata: false,
        documenti: 1,
        editabile: false,
        dataScelta: false,
        tipologia: NOME_GRUPPO_FISCALE[gruppo],
      });
      continue;
    }
    const chiaveVoce = chiaveScadenzaCassa(sc, ordine);
    const voce: VoceDettaglioCassa = {
      nome: [sc.voce, sc.periodo].filter(Boolean).join(" "),
      importo: r2(Math.abs(sc.importo)),
      data: scad,
      extra: sc.modalita,
      chiave: chiaveVoce,
    };
    if (db.stati[chiaveVoce]) {
      grezze.push({
        chiave: chiaveVoce,
        tipo: "fiscale",
        controparte: `${NOME_GRUPPO_FISCALE[gruppo]} · ${voce.nome}`,
        descrizione: sc.modalita ?? "",
        importo: voce.importo,
        scadenza: scad,
        certa: true,
        entrata: false,
        documenti: 1,
        editabile: true,
        tipologia: NOME_GRUPPO_FISCALE[gruppo],
        voci: [voce],
      });
      continue;
    }
    const k = `${gruppo}|${auto}`;
    const g = gruppiFis.get(k) ?? { gruppo, auto, importo: 0, n: 0, scad, voci: [], dett: [] };
    g.importo = r2(g.importo + voce.importo);
    g.n++;
    if (scad < g.scad) g.scad = scad;
    g.voci.push(voce.nome);
    g.dett.push(voce);
    gruppiFis.set(k, g);
  }
  for (const [k, g] of gruppiFis)
    grezze.push({
      chiave: `fiscg|${meseCorr}|${k}`,
      tipo: "fiscale",
      controparte: NOME_GRUPPO_FISCALE[g.gruppo],
      descrizione: elencoNumeri(g.voci),
      importo: g.importo,
      scadenza: g.scad,
      certa: true,
      entrata: false,
      documenti: g.n,
      editabile: true,
      tipologia: NOME_GRUPPO_FISCALE[g.gruppo],
      voci: g.dett,
    });
  // Costi fissi del mese: se è già uscito un movimento che li somiglia, no.
  const moviMese = input.movimenti.filter((m) => m.dataContabile.slice(0, 7) === meseCorr);
  for (const f of input.fissi) {
    if (!fissoAttivo(f, meseCorr)) continue;
    if (moviMese.some((m) => matchFisso(f, m))) continue;
    grezze.push({
      chiave: `fisso|${f.id}|${meseCorr}`,
      tipo: "fisso",
      controparte: f.nome,
      descrizione: `costo fisso ${etichettaMeseCassa(meseCorr)}`,
      importo: f.importo,
      scadenza: fm,
      certa: false,
      entrata: false,
      documenti: 1,
      editabile: true,
      tipologia: "Costi fissi",
    });
  }
  // ALTRE SPESE (Simone 12/11/2026: "sposta altre spese anche su cassa
  // proprietà, con il + per vedere da cosa è composto"). È la stessa stima
  // della vista classica (media degli ultimi due mesi delle spese senza
  // fattura), ma solo per quello che deve ANCORA uscire: quanto è già uscito
  // nel mese è già dentro il saldo. Due righe: i giorni che restano del mese
  // (colonna Uscite) e i primi giorni del mese dopo, fino al limite (seconda
  // colonna). Ogni riga porta le sue voci, una per tipologia, per il "+".
  if (input.altreSpese?.voci.length) {
    const altre = input.altreSpese;
    const eur = (n: number) =>
      n.toLocaleString("it-IT", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    const giorno = (iso: string) => Number(iso.slice(8, 10)) || 1;
    const giorniMese = giorno(fm);
    const restanti = Math.max(0, giorniMese - Math.min(giorniMese, giorno(oggi)));
    const giorniTra = (a: string, b: string) =>
      Math.round((Date.parse(`${b}T00:00:00Z`) - Date.parse(`${a}T00:00:00Z`)) / 86400000);
    const dopo = limite > fm ? giorniTra(fm, limite) : 0;
    const giorniMeseDopo = giorno(fineMese(limite));
    const mesiMedia = altre.mesi.map(etichettaMeseCassa).join(" + ");
    const riga = (
      chiave: string,
      frazione: number,
      scadenza: string,
      periodo: string,
      conCorrente: boolean,
    ) => {
      const voci: VoceDettaglioCassa[] = altre.voci
        .map((v) => ({
          nome: v.tip,
          importo: r2(v.media * frazione),
          data: scadenza,
          extra: `media ${eur(v.media)} al mese${
            conCorrente && v.corrente > 0.005 ? ` · già usciti ${eur(v.corrente)}` : ""
          }`,
        }))
        .filter((v) => v.importo > 0.005)
        .sort((a, b) => b.importo - a.importo || a.nome.localeCompare(b.nome, "it"));
      const importo = r2(voci.reduce((s, v) => s + v.importo, 0));
      if (importo <= 0.005) return;
      grezze.push({
        chiave,
        tipo: "altre",
        controparte: "Altre spese",
        descrizione: `stima · ${periodo} · media ${mesiMedia}`,
        importo,
        scadenza,
        certa: false,
        entrata: false,
        documenti: voci.length,
        editabile: true,
        stima: true,
        tipologia: "Altre spese",
        voci,
      });
    };
    if (restanti > 0)
      riga(
        `altre|${meseCorr}|mese`,
        restanti / giorniMese,
        fm,
        `${restanti} giorni che restano di ${etichettaMeseCassa(meseCorr)}`,
        true,
      );
    if (dopo > 0)
      riga(
        `altre|${meseCorr}|dopo`,
        dopo / giorniMeseDopo,
        limite,
        `primi ${dopo} giorni di ${etichettaMeseCassa(limite.slice(0, 7))}`,
        false,
      );
  }
  // Righe manuali (proprietà) e carta Amex ("CDC"). Una riga RICORRENTE
  // si ripresenta ogni mese allo stesso giorno (dal mese della sua data in
  // poi), finché non la si elimina.
  for (const m of db.manuali) {
    let data = m.data || oggi;
    if (m.ricorrente && data.slice(0, 7) < meseCorr) {
      const giorno = Math.min(Number(data.slice(8, 10)) || 1, Number(fm.slice(8, 10)));
      data = `${meseCorr}-${String(giorno).padStart(2, "0")}`;
    }
    grezze.push({
      chiave: `man|${m.id}`,
      tipo: m.tipo,
      controparte: m.descrizione,
      descrizione: m.tipo === "amex" ? "CDC" : m.ricorrente ? "ogni mese" : "",
      importo: r2(Math.abs(m.importo)),
      scadenza: data,
      certa: m.tipo === "amex",
      entrata: Boolean(m.entrata),
      documenti: 1,
      editabile: true,
      tipologia: m.tipo === "amex" ? "CDC" : "Manuale",
    });
  }

  // Fatture RICORRENTI stimate (carburanti ogni 15 giorni): dopo l'ultima
  // fattura vera, una riga per ogni fattura attesa entro il limite.
  for (const g of stimeFattureRicorrenti(
    input.passive,
    input.infoFornitori,
    oggi,
    limite,
    input.esclusioni,
    input.mezzi,
    input.movimenti,
  ))
    grezze.push(g);
  // Le compensazioni NON sono più righe del foglio (dalla 1.116.0): si
  // scalano dalle fatture attese del cliente, più sotto.

  // LE DECISIONI SEGUONO IL FORNITORE DA UNA COLONNA ALL'ALTRA (1.127.1,
  // Simone 04/12/2026). La chiave di un'uscita porta la colonna automatica
  // ("pasg|fornitore|oltre"): col passare dei giorni la fattura scivola da
  // "oltre" a "1-N" a "Uscite", la chiave cambia e standby e nota restavano
  // sulla chiave vecchia. Caso vero al 04/12/2026: F.lli Chadid 28.029,26,
  // Jungheinrich 2.976,80 e Modyf 1.844,88 tornati tra le uscite senza la
  // loro nota. Una riga senza decisioni proprie prende quelle rimaste sulle
  // colonne più lontane dello stesso fornitore, se lì non c'è più nessuna
  // riga. La colonna la decide la più vicina che ne ha scelta una: si riporta
  // solo se è Standby o Standby 2 ("Uscite" e "1-N" dipendono dal calendario,
  // e chi l'aveva rimessa tra le uscite la ritrova tra le uscite).
  const chiaviVive = new Set(grezze.map((g) => g.chiave));
  const COLONNE_AUTO = ["ora", "prossimi", "oltre"];
  const riportoPassiva = (chiave: string): { st: StatoRigaCassa; da: string[] } | undefined => {
    const taglio = chiave.lastIndexOf("|");
    const pos = COLONNE_AUTO.indexOf(chiave.slice(taglio + 1));
    if (!chiave.startsWith("pasg|") || pos < 0) return undefined;
    const base = chiave.slice(0, taglio);
    const st: StatoRigaCassa = {};
    const da: string[] = [];
    let colonnaDecisa = false;
    for (const col of COLONNE_AUTO.slice(pos + 1)) {
      const k = `${base}|${col}`;
      const v = db.stati[k];
      if (!v || chiaviVive.has(k)) continue;
      da.push(k);
      if (v.b && !colonnaDecisa) {
        colonnaDecisa = true;
        if (v.b === "standby" || v.b === "standby2") st.b = v.b;
      }
      if (v.n && !st.n) st.n = v.n;
      if (v.p && !st.p) st.p = v.p;
      if (v.c) st.c = true;
      // Anche la divisione tra le colonne segue il fornitore (1.132.0).
      if (v.q && !st.q) {
        st.q = v.q;
        if (v.qm) st.qm = v.qm;
      }
    }
    return Object.keys(st).length ? { st, da } : undefined;
  };

  const righe: RigaCassa[] = [];
  const oltre: RigaCassa[] = [];
  const future: RigaCassa[] = [];
  for (const g of grezze) {
    // Riga senza decisioni proprie: valgono quelle della chiave vecchia,
    // tranne l'importo corretto a mano (era dell'intero cliente).
    const delCliente =
      !db.stati[g.chiave] && g.chiaveVecchia && db.stati[g.chiaveVecchia]
        ? stato(g.chiaveVecchia)
        : undefined;
    const riportata =
      g.tipo === "passiva" && !db.stati[g.chiave] ? riportoPassiva(g.chiave) : undefined;
    const st: StatoRigaCassa = db.stati[g.chiave]
      ? stato(g.chiave)
      : delCliente
        ? // Dalla chiave del cliente si ereditano standby, nota e data, NON
          // l'importo (era dell'intero cliente) e NON il "nascondi" (1.125.0):
          // una × messa sul cliente nascondeva anche le sue fatture nuove.
          // Caso vero: Number 1, FPR 319/26 da 27.249,46 in scadenza il
          // 15/12/2026, sparita dal foglio quando il periodo è passato da
          // 1-5 a 1-15 dicembre.
          // LA DATA DEL CLIENTE NON ANTICIPA (1.126.1, Simone 20/11/2026: "il
          // totale è 8776, le altre scadono dopo il 15/12"). "Ceva ci paga il
          // 5/12" sposta al 5/12 le fatture già scadute o che scadono prima;
          // quelle che scadono DOPO tengono la loro scadenza. Prima le tirava
          // tutte al 5/12: la FPR 272/26 (scade il 18/12) e la FPR 320/26
          // (scade il 09/01/2027) finivano negli incassi 1-15 dicembre, 449,30
          // in più. La data scritta sulla singola riga resta com'è scritta.
          {
            ...delCliente,
            i: undefined,
            x: undefined,
            d: delCliente.d && g.scadenza <= delCliente.d ? delCliente.d : undefined,
          }
        : (riportata?.st ?? {});
    if (st.x) continue;
    const manuale = db.manuali.find((m) => `man|${m.id}` === g.chiave);
    const auto: SecchioCassa | "oltre" =
      g.tipo === "incasso" || g.tipo === "attiva" ? "ora" : secchioAuto(g.scadenza);
    const secchio: SecchioCassa =
      st.b ?? manuale?.secchio ?? (auto === "oltre" ? "prossimi" : auto);
    const importo = g.editabile && st.i != null && st.i >= 0 ? r2(st.i) : g.importo;
    // Data scelta a mano: solo per le entrate attese (quando il cliente ha
    // detto che paga) — alimenta il calendario entrate.
    const dataScelta = Boolean(g.entrata && g.tipo !== "incasso" && st.d);
    const attesa = g.entrata && g.tipo !== "incasso";
    // Entrata attesa in STANDBY (flag `s`): resta nel foglio ma non conta.
    // Lo stesso per le fatture mandate in standby una per una (1.122.0).
    const parcheggiata = attesa && (Boolean(st.s) || Boolean(g.sceltaFattura));
    const riga: RigaCassa = {
      ...g,
      importoOrigine: g.importo,
      importo,
      scadenza: dataScelta ? st.d! : g.scadenza,
      secchio,
      secchioAuto: auto,
      standbyIncasso: attesa && !parcheggiata,
      parcheggiata,
      // "Da sollecitare" TOLTO (1.123.0, Simone 19/11/2026: "non l'ho mai
      // chiesto"): il segno `r` salvato negli stati non conta più, la riga
      // resta una entrante come le altre.
      daSollecitare: false,
      nota: st.n ?? manuale?.nota ?? "",
      contestata: Boolean(st.c),
      priorita: st.p ?? manuale?.p,
      dataScelta,
      ...(riportata ? { statoRiportato: riportata.st, statoDa: riportata.da } : {}),
    };
    // Scelta "standby" = blocco Standby (da incassare più avanti), lo stesso
    // del resto degli accordi; "standby2", o lo standby a mano della riga,
    // = blocco Standby 2.
    if (attesa && g.sceltaFattura === "standby" && !st.s) riga.daAccordo = true;
    // INCASSI NEL PERIODO (1.124.0, Simone 19/11/2026: "ci deve essere una
    // voce con incassi nel periodo che viene preso come riferimento anche
    // dalle uscite, attualmente ho impostato ad esempio 1-15 dicembre"):
    // l'entrata attesa con la data dopo la fine del mese.
    if (attesa && !parcheggiata && riga.scadenza > fm) riga.nelPeriodo = true;
    // FATTURE FUTURE (1.125.0, Simone 19/11/2026: "mi deve comparire un
    // riquadro con le fatture future da incassare oltre data e oltre periodo
    // aggiuntivo, quindi dal 15/12 in poi"). Una fattura attesa, non in
    // standby, con la data dopo il limite: sta nel foglio in un blocco suo,
    // ma fuori dal conto, dagli acconti e dalle compensazioni. Conta la data
    // della riga: scrivendone una dentro il periodo la fattura ci rientra.
    // Vale anche per l'ENTRATA SCRITTA A MANO (1.131.1, Simone 21/12/2026:
    // "entrante da Galileo al 27 Febbraio"): fino alla 1.131.0 una riga a
    // mano con la data oltre il periodo finiva tra gli "Incassi 1-N" e
    // gonfiava il Reale con soldi che arrivano dopo.
    if (
      (g.tipo === "attiva" || g.tipo === "manuale") &&
      attesa &&
      !parcheggiata &&
      riga.scadenza > limite
    ) {
      riga.oltrePeriodo = true;
      riga.nelPeriodo = undefined;
      future.push(riga);
      continue;
    }
    if (auto === "oltre" && !st.b && !manuale) {
      oltre.push(riga);
      continue;
    }
    // DIVISA A MANO TRA LE COLONNE (1.132.0, Simone 21/12/2026: "nella stessa
    // riga mettere importi da pagare subito, dal 1 al 15, stand by e stand
    // by2, così posso suddividerli"). La riga entra nel foglio come una parte
    // per colonna: ogni parte è una riga vera con la sua colonna e il suo
    // importo, così totali, Reale, fotografie, filtri e raggruppamenti la
    // contano giusta senza saperne niente. Il foglio le ridisegna su una riga
    // sola. Non vale per le entrate né per RID e RiBa (escono da sole).
    const divisione =
      !g.entrata && !(g.tipo === "passiva" && g.certa)
        ? dividiTraColonne(st.q, importo, secchio, {
            passatoIlMese: Boolean(st.qm && st.qm < meseCorr),
          })
        : undefined;
    if (!divisione) {
      righe.push(riga);
      continue;
    }
    const colonne = COLONNE_DIVISIONE.filter((col) => (divisione.quote[col] ?? 0) > 0);
    const principale = colonne.includes(secchio) ? secchio : colonne[0];
    for (const col of colonne) {
      const parte = divisione.quote[col] ?? 0;
      righe.push({
        ...riga,
        // La parte nella colonna di casa tiene la chiave della riga: è lì che
        // stanno nota, priorità e divisione.
        chiave: col === principale ? riga.chiave : `${riga.chiave}#${col}`,
        secchio: col,
        importo: parte,
        importoOrigine: parte,
        editabile: false,
        divisa: {
          base: riga.chiave,
          totale: importo,
          casa: secchio,
          quote: divisione.quote,
          ...(divisione.eraTotale != null ? { eraTotale: divisione.eraTotale } : {}),
        },
      });
    }
  }
  future.sort(
    (a, b) =>
      a.scadenza.localeCompare(b.scadenza) || a.controparte.localeCompare(b.controparte, "it"),
  );
  // COMPENSAZIONI DENTRO LE FATTURE DEL CLIENTE (1.116.0, Simone 13/11/2026:
  // "le compensazioni devono sparire dalla parte degli incassi, non ci devono
  // essere numeri negativi"). Fino alla 1.115.0 ogni fornitore che paga in
  // compensazione era una riga NEGATIVA tra gli entranti. Ora quello che gli
  // dobbiamo si toglie direttamente dalle fatture attese dello stesso cliente
  // (stessa società, o stesso gruppo con "Entrate per gruppo"), dalla più
  // vecchia: tra le entrate si legge già il netto. Viene PRIMA degli accordi,
  // così "Entra ora" e il resto nello Standby ragionano sul netto.
  //  - una fattura coperta per intero esce dal foglio (è compensata: non
  //    porterà soldi); quella coperta in parte resta col netto;
  //  - non si toccano gli importi corretti a mano (sono già quello che ha
  //    detto il cliente) né le attese messe nello Standby 2;
  //  - quello che non trova fatture attese da cui scalarsi resta fuori dal
  //    foglio: non diventa mai un numero negativo. L'elenco completo esce in
  //    `compensazioni`, per la riga informativa sotto il foglio;
  //  - lo stato `x` sulla chiave "comp|mese|fornitore" (la × di prima) la
  //    esclude: non si scala.
  // IL CONTO SOCIETÀ PER SOCIETÀ (1.119.0): prima di toccare le righe si
  // fotografa quanto ogni società deve al lordo; poi si segna quanto le si
  // compensa e quanto entra con l'accordo. Esce in `posizioni`.
  const lordi = new Map<string, { nome: string; fatture: number; documenti: number }>();
  for (const r of righe) {
    if (r.tipo !== "attiva" || !r.standbyIncasso || !r.chiaveControparte) continue;
    const l = lordi.get(r.chiaveControparte) ?? { nome: r.controparte, fatture: 0, documenti: 0 };
    l.fatture = r2(l.fatture + r.importo);
    l.documenti += r.documenti;
    lordi.set(r.chiaveControparte, l);
  }
  const scalatoPerChiave = new Map<string, number>();
  const compensazioni: CompensazioneCassa[] = [];
  for (const [kc, c] of gruppiComp) {
    const chiave = `comp|${meseCorr}|${kc}`;
    const esclusa = Boolean(db.stati[chiave]?.x);
    const stretto = nomeStretto(c.nome);
    const grp = grpDi(c.nome);
    const kGruppo = grp ? `g:${chiaveCliente(grp.nome)}` : "";
    let daScalare = esclusa ? 0 : c.importo;
    let scalato = 0;
    // Le fatture attese della stessa società (o dello stesso gruppo): servono
    // anche quando la compensazione è esclusa o non trova da scalarsi, per
    // sapere di chi è e metterla nel suo conto.
    const delCliente = righe.filter(
      (r) =>
        r.tipo === "attiva" &&
        ((kGruppo !== "" && r.chiaveControparte === kGruppo) ||
          (r.membriClienti ?? [r.controparte]).some((n) => nomeStretto(n) === stretto)),
    );
    const attese = delCliente
      .filter((r) => r.standbyIncasso && r.importo === r.importoOrigine)
      .sort((a, b) => a.scadenza.localeCompare(b.scadenza) || a.chiave.localeCompare(b.chiave));
    const rif = attese[0] ?? delCliente.find((r) => r.standbyIncasso) ?? delCliente[0];
    for (const r of attese) {
      if (daScalare <= 0.005) break;
      const tolto = r2(Math.min(r.importo, daScalare));
      if (tolto <= 0.005) continue;
      daScalare = r2(daScalare - tolto);
      scalato = r2(scalato + tolto);
      if (r.chiaveControparte)
        scalatoPerChiave.set(
          r.chiaveControparte,
          r2((scalatoPerChiave.get(r.chiaveControparte) ?? 0) + tolto),
        );
      if (tolto >= r.importo - 0.005) {
        righe.splice(righe.indexOf(r), 1);
        continue;
      }
      r.importo = r2(r.importo - tolto);
      // Il netto è il nuovo importo "di partenza" della riga: non è una
      // correzione a mano.
      r.importoOrigine = r.importo;
      r.compensato = r2((r.compensato ?? 0) + tolto);
    }
    compensazioni.push({
      chiave,
      fornitore: c.nome,
      importo: c.importo,
      scalato,
      cliente: rif?.controparte,
      chiaveCliente: rif?.chiaveControparte,
      esclusa,
      documenti: c.n,
      numeri: elencoNumeri(c.numeri),
    });
  }
  compensazioni.sort(
    (a, b) => b.importo - a.importo || a.fornitore.localeCompare(b.fornitore, "it"),
  );
  // ACCORDI SUGLI ENTRANTI (Simone 12/11/2026). Con Posta Doc che deve
  // 500.000 ma ne dà 20.000 al mese, tra gli entranti contano i 20.000: il
  // resto è in standby. Per ogni controparte con un accordo: una riga
  // "accordo" tra gli entranti con l'importo concordato; le sue fatture
  // attese vanno in standby col residuo (l'accordo si scala dalle più
  // vecchie: quelle coperte per intero spariscono, sono dentro la riga
  // dell'accordo). Le fatture già messe in standby a mano non c'entrano.
  // Se l'accordo copre tutto, non cambia nulla.
  // Dalla 1.115.0 il resto NON finisce con le parcheggiate a mano: quelle
  // sono lo "Standby 2" (non le incasseremo), il resto degli accordi è lo
  // "Standby" (lo incasseremo più avanti). Le distingue `daAccordo`.
  const soldi = (n: number) =>
    n.toLocaleString("it-IT", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const esitiAccordo = new Map<string, { entra: number; resta: number }>();
  // L'ACCORDO GIÀ ARRIVATO (1.121.0). Un accordo è "da questa società entrano
  // X": quello che la società ha mandato in banca dal giorno in cui l'accordo
  // è stato scritto lo consuma. Si riparte dal primo di ogni mese, perché
  // l'accordo vale ogni mese. Conta l'accredito in banca, che Aruba lo
  // conosca o no: così il numero non cambia quando l'incasso viene registrato.
  // Solo gli accrediti il cui nome combacia per intero con la controparte.
  // Gli accordi scritti prima della 1.121.0 non hanno la data: non si scalano.
  const arrivatoAccordo = new Map<string, number>();
  for (const [k, valore] of Object.entries(db.accordi ?? {})) {
    const giorno = db.accordiDal?.[k] ?? "";
    if (!/^\d{4}-\d{2}-\d{2}$/.test(giorno)) continue;
    const da = giorno > inizioMese ? giorno : inizioMese;
    const scritto = Math.max(0, Number(valore) || 0);
    let arrivati = 0;
    for (const a of inBanca.accrediti) {
      if (a.data < da || !a.nomeCerto) continue;
      const grp = grpDi(a.cliente);
      const ka = grp ? `g:${chiaveCliente(grp.nome)}` : chiaveCliente(a.cliente);
      if (ka === k) arrivati += a.importo;
    }
    if (arrivati > 0.005) arrivatoAccordo.set(k, r2(Math.min(scritto, arrivati)));
  }
  for (const [k, valore] of Object.entries(db.accordi ?? {})) {
    const concordato = r2(Math.max(0, (Number(valore) || 0) - (arrivatoAccordo.get(k) ?? 0)));
    const attese = righe
      .filter((r) => r.tipo === "attiva" && r.standbyIncasso && r.chiaveControparte === k)
      .sort((a, b) => a.scadenza.localeCompare(b.scadenza) || a.chiave.localeCompare(b.chiave));
    if (!attese.length) continue;
    const totale = r2(attese.reduce((s, r) => s + r.importo, 0));
    if (concordato >= totale - 0.005) continue;
    esitiAccordo.set(k, { entra: concordato, resta: r2(totale - concordato) });
    let resto = concordato;
    for (const r of attese) {
      if (resto >= r.importo - 0.005) {
        resto = r2(resto - r.importo);
        righe.splice(righe.indexOf(r), 1);
        continue;
      }
      r.importo = r2(r.importo - resto);
      resto = 0;
      r.standbyIncasso = false;
      r.parcheggiata = true;
      r.daSollecitare = false;
      r.daAccordo = true;
      r.nelPeriodo = undefined;
    }
    // "Entra ora" è già al netto delle compensazioni (Simone 12/11/2026): le
    // fatture attese arrivano qui già scalate (vedi sopra), quindi l'importo
    // scritto e il resto nello Standby sono entrambi al netto.
    if (concordato <= 0.005) continue;
    const chiave = `acc|${meseCorr}|${k}`;
    const st = stato(chiave);
    righe.push({
      chiave,
      tipo: "attiva",
      controparte: attese[0].controparte,
      membriClienti: attese[0].membriClienti,
      chiaveControparte: k,
      // La catena del conto, da leggere col mouse sulla pillola "accordo".
      descrizione:
        ((scalatoPerChiave.get(k) ?? 0) > 0.005
          ? `acconto: fatture ${soldi(r2(totale + (scalatoPerChiave.get(k) ?? 0)))} − compensazione ${soldi(scalatoPerChiave.get(k) ?? 0)} = ${soldi(totale)} · entrano ${soldi(concordato)} · restano ${soldi(r2(totale - concordato))} in standby`
          : `acconto: entrano ${soldi(concordato)} su ${soldi(totale)} · restano ${soldi(r2(totale - concordato))} in standby`) +
        ((arrivatoAccordo.get(k) ?? 0) > 0.005
          ? ` · acconto scritto ${soldi(r2(Math.max(0, Number(valore) || 0)))}, già arrivati in banca ${soldi(arrivatoAccordo.get(k) ?? 0)}`
          : ""),
      importo: concordato,
      importoOrigine: concordato,
      scadenza: st.d ?? fm,
      certa: false,
      entrata: true,
      documenti: attese.reduce((s, r) => s + r.documenti, 0),
      editabile: false,
      secchio: "ora",
      secchioAuto: "ora",
      standbyIncasso: true,
      parcheggiata: false,
      daSollecitare: false,
      nota: st.n ?? "",
      contestata: false,
      priorita: st.p,
      dataScelta: Boolean(st.d),
      nelPeriodo: (st.d ?? fm) > fm || undefined,
      accordo: { totale },
    });
  }
  // Il conto di ogni società con un accordo o una compensazione. Un accordo
  // scritto per l'altra vista delle entrate (per gruppo quando si guarda per
  // società, o il contrario) qui non lavora e non si elenca.
  const compDi = new Map<string, CompensazioneCassa[]>();
  for (const c of compensazioni) {
    const k = c.chiaveCliente ?? `comp:${chiaveFornitore(c.fornitore)}`;
    compDi.set(k, [...(compDi.get(k) ?? []), c]);
  }
  const haAccordo = (k: string) => Object.prototype.hasOwnProperty.call(db.accordi ?? {}, k);
  const posizioni: PosizioneCassa[] = [];
  for (const k of new Set([
    ...Object.keys(db.accordi ?? {}),
    ...compDi.keys(),
    ...scalatoPerChiave.keys(),
  ])) {
    const l = lordi.get(k);
    const comps = compDi.get(k) ?? [];
    if (!l && !comps.length) {
      // Accordo senza fatture attese: si elenca (per vederlo e toglierlo)
      // solo se è della vista che si sta guardando.
      const diGruppo = k.startsWith("g:");
      if (diGruppo !== Boolean(input.unisciClienti)) continue;
      if (!diGruppo && grpDi(k)) continue;
    }
    const fatture = l?.fatture ?? 0;
    const compensazione = scalatoPerChiave.get(k) ?? 0;
    const residuo = r2(fatture - compensazione);
    const acc = esitiAccordo.get(k);
    posizioni.push({
      chiave: k,
      nome:
        l?.nome ?? comps[0]?.cliente ?? comps[0]?.fornitore ?? k.replace(/^g:/, "").toUpperCase(),
      fatture,
      documenti: l?.documenti ?? 0,
      compensazione,
      residuo,
      accordo: haAccordo(k) ? r2(Math.max(0, Number(db.accordi?.[k]) || 0)) : undefined,
      accordoArrivato: arrivatoAccordo.get(k) ?? 0,
      giaInBanca: inBancaPerChiave.get(k) ?? 0,
      entra: acc ? acc.entra : residuo,
      resta: acc ? acc.resta : 0,
      daDare: r2(comps.reduce((s, c) => s + (c.esclusa ? 0 : c.importo - c.scalato), 0)),
      compensazioni: comps,
    });
  }
  posizioni.sort((a, b) => b.fatture - a.fatture || a.nome.localeCompare(b.nome, "it"));
  // Ordine del foglio: a sinistra gli incassi per data, poi gli attesi, in
  // fondo gli attesi parcheggiati; a destra per scadenza e nome, a
  // prescindere dalla colonna (così una riga spostata non cambia posto).
  // Le compensazioni stanno in coda agli entranti (prima delle parcheggiate).
  const tipoOrd = (r: RigaCassa) =>
    r.tipo === "incasso"
      ? 0
      : r.daAccordo
        ? 3
        : r.parcheggiata
          ? 4
          : r.tipo === "compensazione"
            ? 2
            : 1;
  // Le tre righe fiscali (Fiscale, IVA, Banca) stanno vicine, alla data della
  // prima scadenza fiscale e in quest'ordine, anche se in colonne diverse
  // (Simone 03/11/2026: "avvicina IVA, Fiscale e Banca").
  const ORD_FISC: Record<string, number> = { Fiscale: 0, IVA: 1, Banca: 2 };
  const dataFisc = righe
    .filter((r) => r.tipo === "fiscale")
    .map((r) => r.scadenza)
    .sort()[0];
  const dataOrd = (r: RigaCassa) => (r.tipo === "fiscale" && dataFisc ? dataFisc : r.scadenza);
  const fiscOrd = (r: RigaCassa) => (r.tipo === "fiscale" ? (ORD_FISC[r.controparte] ?? 3) : 5);
  righe.sort(
    (a, b) =>
      Number(b.entrata) - Number(a.entrata) ||
      tipoOrd(a) - tipoOrd(b) ||
      dataOrd(a).localeCompare(dataOrd(b)) ||
      fiscOrd(a) - fiscOrd(b) ||
      a.controparte.localeCompare(b.controparte, "it"),
  );
  oltre.sort(
    (a, b) =>
      a.scadenza.localeCompare(b.scadenza) || a.controparte.localeCompare(b.controparte, "it"),
  );
  addebitate.sort(
    (a, b) =>
      a.scadenza.localeCompare(b.scadenza) || a.controparte.localeCompare(b.controparte, "it"),
  );

  const somma = (xs: readonly RigaCassa[]) => r2(xs.reduce((s, r) => s + r.importo, 0));
  const entrate = righe.filter((r) => r.entrata);
  const uscite = righe.filter((r) => !r.entrata);
  const entrateRicevute = somma(entrate.filter((r) => !r.standbyIncasso && !r.parcheggiata));
  const entrateStandby = somma(entrate.filter((r) => r.standbyIncasso));
  const entrateParcheggiate = somma(entrate.filter((r) => r.parcheggiata && !r.daAccordo));
  const entrateFuture = somma(entrate.filter((r) => r.parcheggiata && r.daAccordo));
  const entrateDaSollecitare = somma(entrate.filter((r) => r.daSollecitare));
  const entratePeriodo = somma(entrate.filter((r) => r.standbyIncasso && r.nelPeriodo));
  const acconti = r2(Math.max(0, db.acconti?.[meseCorr] ?? 0));
  const entrantiNette = r2(entrateStandby - acconti);
  // Quanto è stato scalato dalle fatture attese (negativo, come prima: è già
  // dentro gli importi delle entrate).
  const compensazioniScalate = r2(0 - compensazioni.reduce((s, c) => s + c.scalato, 0));
  const usciteOra = somma(uscite.filter((r) => r.secchio === "ora"));
  const usciteProssimi = somma(uscite.filter((r) => r.secchio === "prossimi"));
  const usciteStandby = somma(uscite.filter((r) => r.secchio === "standby"));
  const usciteStandby2 = somma(uscite.filter((r) => r.secchio === "standby2"));
  const saldoDopoOra = r2(input.saldo - usciteOra);
  const saldoDopoProssimi = r2(saldoDopoOra - usciteProssimi);
  const totali: TotaliCassa = {
    saldo: r2(input.saldo),
    entrate: r2(entrateRicevute + entrantiNette),
    entrateRicevute,
    entrateStandby,
    entrateParcheggiate,
    entrateFuture,
    entrateDaSollecitare,
    entratePeriodo,
    acconti,
    entrantiNette,
    compensazioni: compensazioniScalate,
    usciteOra,
    usciteProssimi,
    usciteStandby,
    usciteStandby2,
    totaleDaPagare: r2(usciteOra + usciteStandby),
    saldoDopoOra,
    saldoDopoProssimi,
    cassaConStandby: r2(saldoDopoProssimi + entrantiNette - usciteStandby),
    reale: r2(saldoDopoProssimi + entrantiNette),
    usciteAddebitate: somma(addebitate),
    nAddebitate: addebitate.length,
    usciteGiaPagate: r2(pagateInBanca.reduce((s, p) => s + p.importo, 0)),
    nGiaPagate: pagateInBanca.length,
    entrateInBanca: r2(inBanca.incassi.reduce((t, i) => t + i.scalato, 0)),
    nEntrateInBanca: inBanca.incassi.length,
    nOltre: oltre.length,
    entrateOltre: somma(future),
    nEntrateOltre: future.length,
    usciteOltre: somma(oltre.filter((r) => !r.entrata)),
  };
  pagateInBanca.sort(
    (a, b) => b.data.localeCompare(a.data) || a.fornitore.localeCompare(b.fornitore, "it"),
  );
  return {
    righe,
    oltre,
    addebitate,
    pagateInBanca,
    incassateInBanca: inBanca.incassi,
    future,
    compensazioni,
    posizioni,
    totali,
  };
}

export function creaFotografia(
  esito: EsitoCassa,
  p: { data: string; limite: string; da: string; nota?: string; id?: string },
): FotografiaCassa {
  return {
    id: p.id ?? `F${Date.now().toString(36)}`,
    data: p.data,
    limite: p.limite,
    creataIl: new Date().toISOString(),
    da: p.da,
    saldo: esito.totali.saldo,
    totali: esito.totali,
    nota: p.nota,
    righe: esito.righe.map((r) => ({
      k: r.chiave,
      t: r.tipo,
      c: r.controparte,
      d: r.descrizione,
      i: r.importo,
      s: r.scadenza,
      b: r.secchio,
      e: r.entrata,
      n: r.nota || undefined,
      si: r.standbyIncasso || undefined,
      sp: r.parcheggiata || undefined,
      sa: (r.parcheggiata && r.daAccordo) || undefined,
      sr: r.daSollecitare || undefined,
      np: r.nelPeriodo || undefined,
      nd: r.documenti > 1 ? r.documenti : undefined,
      p: r.priorita,
      dv: r.divisa?.base,
    })),
  };
}

/** Confronto tra due fotografie: righe nuove, sparite, cambiate di importo o colonna. */
export function confrontaFotografie(
  prima: FotografiaCassa,
  dopo: FotografiaCassa,
): {
  nuove: RigaFotografia[];
  sparite: RigaFotografia[];
  cambiate: { prima: RigaFotografia; dopo: RigaFotografia }[];
} {
  const a = new Map(prima.righe.map((r) => [r.k, r]));
  const b = new Map(dopo.righe.map((r) => [r.k, r]));
  const nuove = dopo.righe.filter((r) => !a.has(r.k));
  const sparite = prima.righe.filter((r) => !b.has(r.k));
  const cambiate: { prima: RigaFotografia; dopo: RigaFotografia }[] = [];
  for (const [k, r] of b) {
    const p = a.get(k);
    if (p && (Math.abs(p.i - r.i) > 0.005 || p.b !== r.b || Boolean(p.si) !== Boolean(r.si)))
      cambiate.push({ prima: p, dopo: r });
  }
  return { nuove, sparite, cambiate };
}

/** Calendario delle entrate attese: per data (scelta a mano o scadenza),
 *  con il progressivo — "calendario entrate futuro, mettere date" (Simone
 *  20/10/2026). */
export interface VoceCalendario {
  chiave: string;
  data: string;
  nome: string;
  importo: number;
  progressivo: number;
  dataScelta: boolean;
}
export function calendarioEntrate(righe: readonly RigaCassa[]): VoceCalendario[] {
  const attese = righe
    .filter((r) => r.entrata && r.standbyIncasso && r.importo > 0.005)
    .sort(
      (a, b) =>
        a.scadenza.localeCompare(b.scadenza) || a.controparte.localeCompare(b.controparte, "it"),
    );
  let prog = 0;
  return attese.map((r) => {
    prog = r2(prog + r.importo);
    return {
      chiave: r.chiave,
      data: r.scadenza,
      nome: r.controparte,
      importo: r.importo,
      progressivo: prog,
      dataScelta: r.dataScelta,
    };
  });
}

/** Agenda: le note con priorità scritte sulle righe più le voci libere,
 *  ordinate per priorità (alta prima) e data. */
export interface VoceAgendaVista {
  id: string;
  testo: string;
  p: PrioritaCassa;
  data?: string;
  /** Riga del foglio a cui è legata (vuoto = voce libera). */
  riga?: string;
  rigaChiave?: string;
  fatta: boolean;
}
const ORD_P: Record<PrioritaCassa, number> = { h: 0, m: 1, l: 2 };
export function agendaCassa(
  righe: readonly RigaCassa[],
  libere: readonly VoceAgenda[],
): VoceAgendaVista[] {
  const out: VoceAgendaVista[] = [];
  for (const r of righe)
    // Una riga divisa tra le colonne è una voce sola dell'agenda.
    if (r.priorita && (!r.divisa || r.chiave === r.divisa.base))
      out.push({
        id: `r|${r.chiave}`,
        testo: r.nota || r.controparte,
        p: r.priorita,
        data: r.scadenza,
        riga: r.controparte,
        rigaChiave: r.chiave,
        fatta: false,
      });
  for (const v of libere)
    out.push({ id: v.id, testo: v.testo, p: v.p, data: v.scad, fatta: Boolean(v.fatta) });
  return out.sort(
    (a, b) =>
      Number(a.fatta) - Number(b.fatta) ||
      ORD_P[a.p] - ORD_P[b.p] ||
      (a.data ?? "9999").localeCompare(b.data ?? "9999") ||
      a.testo.localeCompare(b.testo, "it"),
  );
}

// ---------------------------------------------------------------------------
// REGISTRO DELLE MODIFICHE (1.131.0, Simone 18/12/2026: "hanno fatto un sacco
// di roba manuale … se non li aggiorni io non ci capisco più nulla e il
// programma perde di credibilità"). Il foglio diceva solo chi aveva salvato
// per ultimo: alla domanda "chi ha toccato cosa" non c'era risposta.
// Ora ogni salvataggio lascia una riga per ogni cosa cambiata: chi, quando,
// quale riga, da quanto a quanto. Il confronto lo fa il SERVER tra il foglio
// che c'era e quello che arriva, quindi non dipende dalla pagina che salva.
// La pagina aggiunge solo quello che il server non può sapere: il nome della
// riga come si legge nel foglio, l'importo calcolato e la colonna automatica.
// Logica pura.
// ---------------------------------------------------------------------------

/** Che cosa è cambiato. I valori `prima` e `dopo` si leggono secondo questo:
 *  - "importo", "entraOra": numero ("31796.84"); con "=" davanti è l'importo
 *    CALCOLATO dal programma ("=31796.84", o "=" se non si conosce); vuoto =
 *    nessun valore;
 *  - "colonna": ora | prossimi | standby | standby2; "=" davanti = colonna
 *    automatica ("=ora", o "=");
 *  - "standby" (entrate): "1" = nello Standby 2, vuoto = tra le entranti;
 *  - "nota", "nome", "data", "priorita", "periodo": testo;
 *  - "tolta", "rimessa", "aggiunta", "eliminata", "aggancioNo", "aggancioSi",
 *    "compensazioneNo", "compensazioneSi", "fotoSalvata", "fotoEliminata",
 *    "ogniMese": l'importo della riga dove serve, altrimenti niente. */
export type CosaRegistroCassa =
  | "importo"
  | "colonna"
  | "divisione"
  | "standby"
  | "nota"
  | "nome"
  | "data"
  | "priorita"
  | "tolta"
  | "rimessa"
  | "aggiunta"
  | "eliminata"
  | "ogniMese"
  | "aggancioNo"
  | "aggancioSi"
  | "compensazioneNo"
  | "compensazioneSi"
  | "entraOra"
  | "periodo"
  | "fotoSalvata"
  | "fotoEliminata"
  | "altre";

export interface VoceRegistroCassa {
  /** Quando (ISO) e chi ha salvato. */
  il: string;
  da: string;
  /** La riga toccata, come si legge nel foglio. */
  riga: string;
  cosa: CosaRegistroCassa;
  prima?: string;
  dopo?: string;
  /** Colonna della riga a mano aggiunta o eliminata. */
  col?: string;
}

/** Quello che la pagina sa di una riga e il server no. */
export interface EtichettaRigaCassa {
  /** Il nome della riga come si legge nel foglio. */
  n: string;
  /** L'importo calcolato dal programma (prima di una correzione a mano). */
  i?: number;
  /** La colonna automatica. */
  c?: string;
}

/** Quante righe di registro si tengono, e quante al massimo per un solo
 *  salvataggio (oltre, una riga sola dice quante altre). */
export const REGISTRO_CASSA_MAX = 600;
const REGISTRO_PER_SALVATAGGIO = 60;

const numReg = (n: number | undefined | null): string => (n == null ? "" : String(r2(n)));
const testoReg = (s: string | undefined, max = 140): string =>
  (s ?? "").replace(/\s+/g, " ").trim().slice(0, max);

/** Il nome di una riga ricavato dalla sua chiave, quando la pagina non l'ha
 *  mandato (riga non più nel foglio, salvataggio da una pagina vecchia). */
export function nomeDaChiaveCassa(
  chiave: string,
  manuali: ReadonlyMap<string, RigaManualeCassa> = new Map(),
): string {
  const p = chiave.split("|");
  const giorno = (iso: string | undefined) =>
    iso && iso.length >= 10 && iso.charAt(4) === "-" ? ddmm(iso) : (iso ?? "");
  const mese = (m: string | undefined) =>
    m && m.length === 7 && m.charAt(4) === "-" ? etichettaMeseCassa(m) : (m ?? "");
  switch (p[0]) {
    case "man":
      return manuali.get(p[1] ?? "")?.descrizione ?? "riga a mano";
    case "pasg":
      return p[1] ?? chiave;
    case "pstima":
      return `${p[1] ?? ""} · stima del ${giorno(p[2])}`;
    case "attc":
      return p[3] ? `${p[2] ?? ""} · scad. ${giorno(p[3])}` : (p[2] ?? chiave);
    case "attf":
      return `fattura ${p.slice(1).join("|")}`;
    case "stip":
    case "stipa":
      return `Stipendi ${p[2] ?? ""} · ${mese(p[1])}`;
    case "tfr":
      return `TFR ${p[2] ?? ""} · ${mese(p[1])}`;
    case "fiscg":
      return `${(p[2] ?? "fiscale").replace(/^./, (c) => c.toUpperCase())} · ${mese(p[1])}`;
    case "fiscv":
      return `Fiscale · ${[p[1], p[3]].filter(Boolean).join(" ")} · ${giorno(p[4])}`;
    case "pagb":
      return `pagamento in banca · ${p.slice(1).join("|")}`;
    case "incb":
      return `accredito in banca · ${p.slice(1).join("|")}`;
    case "comp":
      return `compensazione · ${p[2] ?? p[1] ?? ""}`;
    default:
      return chiave;
  }
}

/** La riga a cui appartiene una chiave, senza quello che cambia da solo col
 *  calendario: il mese delle entrate attese e la colonna automatica delle
 *  uscite. Serve a non registrare come modifica una decisione che ha solo
 *  cambiato chiave (vedi `riportaStatiCassa` e il riporto delle uscite). */
function identitaRigaCassa(chiave: string): string {
  if (chiave.startsWith("attc|") && chiave.charAt(12) === "|") return `attc|${chiave.slice(13)}`;
  if (chiave.startsWith("pasg|")) {
    const p = chiave.split("|");
    while (p.length > 2 && ["ora", "prossimi", "oltre", "add"].includes(p[p.length - 1])) p.pop();
    return p.join("|");
  }
  return chiave;
}

/** Le righe di registro di un salvataggio: tutto quello che è cambiato tra il
 *  foglio di prima e quello di dopo. Le più importanti (importi e colonne)
 *  vengono per prime. */
export function registraModificheCassa(
  prima: CassaDb,
  dopo: CassaDb,
  etichette: Readonly<Record<string, EtichettaRigaCassa>>,
  chi: string,
  quando: string,
): VoceRegistroCassa[] {
  const manuali = new Map<string, RigaManualeCassa>();
  for (const m of prima.manuali ?? []) manuali.set(m.id, m);
  for (const m of dopo.manuali ?? []) manuali.set(m.id, m);
  const nomeDi = (k: string) =>
    testoReg(etichette[k]?.n) || testoReg(nomeDaChiaveCassa(k, manuali)) || k;
  const voce = (
    riga: string,
    cosa: CosaRegistroCassa,
    p?: string,
    d?: string,
    col?: string,
  ): VoceRegistroCassa => {
    const v: VoceRegistroCassa = { il: quando, da: chi, riga, cosa };
    if (p) v.prima = p;
    if (d) v.dopo = d;
    if (col) v.col = col;
    return v;
  };
  const out: VoceRegistroCassa[] = [];

  // --- stati delle righe -----------------------------------------------------
  type Mossa = {
    id: string;
    campo: string;
    va: string;
    vb: string;
    k: string;
    v: VoceRegistroCassa;
  };
  const mosse: Mossa[] = [];
  const meseVero = quando.slice(0, 7);
  const statiPrima = prima.stati ?? {};
  const statiDopo = dopo.stati ?? {};
  for (const k of new Set([...Object.keys(statiPrima), ...Object.keys(statiDopo)])) {
    const a = statiPrima[k] ?? {};
    const b = statiDopo[k] ?? {};
    const id = identitaRigaCassa(k);
    const riga = nomeDi(k);
    const et = etichette[k];
    const mossa = (campo: string, va: string, vb: string, v: VoceRegistroCassa) =>
      mosse.push({ id, campo, va, vb, k, v });
    if ((a.i ?? null) !== (b.i ?? null)) {
      const calc = `=${numReg(et?.i)}`;
      mossa(
        "i",
        numReg(a.i),
        numReg(b.i),
        voce(riga, "importo", a.i != null ? numReg(a.i) : calc, b.i != null ? numReg(b.i) : calc),
      );
    }
    if ((a.b ?? "") !== (b.b ?? "")) {
      const auto = `=${et?.c ?? ""}`;
      mossa("b", a.b ?? "", b.b ?? "", voce(riga, "colonna", a.b ?? auto, b.b ?? auto));
    }
    // Divisione tra le colonne (1.132.0): com'era e com'è, colonna per colonna.
    const qa = testoQuoteCassa(a.q);
    const qb = testoQuoteCassa(b.q);
    if (qa !== qb) mossa("q", qa, qb, voce(riga, "divisione", qa, qb));
    if (Boolean(a.s) !== Boolean(b.s))
      mossa(
        "s",
        a.s ? "1" : "",
        b.s ? "1" : "",
        voce(riga, "standby", a.s ? "1" : "", b.s ? "1" : ""),
      );
    if (Boolean(a.x) !== Boolean(b.x)) {
      const cosa: CosaRegistroCassa =
        k.startsWith("pagb|") || k.startsWith("incb|")
          ? b.x
            ? "aggancioNo"
            : "aggancioSi"
          : k.startsWith("comp|")
            ? b.x
              ? "compensazioneNo"
              : "compensazioneSi"
            : b.x
              ? "tolta"
              : "rimessa";
      // L'importo della riga: "prima" se esce dal foglio, "dopo" se ci entra.
      const imp = numReg(et?.i);
      mossa(
        "x",
        a.x ? "1" : "",
        b.x ? "1" : "",
        cosa === "tolta" ? voce(riga, cosa, imp) : voce(riga, cosa, undefined, imp),
      );
    }
    if ((a.n ?? "") !== (b.n ?? ""))
      mossa("n", a.n ?? "", b.n ?? "", voce(riga, "nota", testoReg(a.n), testoReg(b.n)));
    if ((a.d ?? "") !== (b.d ?? ""))
      mossa("d", a.d ?? "", b.d ?? "", voce(riga, "data", a.d ?? "", b.d ?? ""));
    if ((a.p ?? "") !== (b.p ?? ""))
      mossa("p", a.p ?? "", b.p ?? "", voce(riga, "priorita", a.p ?? "", b.p ?? ""));
  }
  // Una decisione che ha solo cambiato chiave (stessa riga, stesso valore:
  // tolta da una chiave e comparsa su un'altra) non è una modifica.
  const spente = new Set<Mossa>();
  for (const m of mosse) {
    if (spente.has(m) || !m.va || m.vb) continue;
    const gemella = mosse.find(
      (x) =>
        !spente.has(x) && x !== m && x.id === m.id && x.campo === m.campo && !x.va && x.vb === m.va,
    );
    if (gemella) {
      spente.add(m);
      spente.add(gemella);
    }
  }
  // Stessa riga, chiave cambiata e valore cambiato (lo Standby riportato da
  // un'altra colonna che diventa Standby 2): una riga sola, dal vecchio al
  // nuovo valore, non una che toglie e una che mette.
  for (const m of mosse) {
    if (spente.has(m) || !m.va || m.vb || m.campo === "x" || m.campo === "s") continue;
    const nuova = mosse.find(
      (x) =>
        !spente.has(x) &&
        x.k !== m.k &&
        x.id === m.id &&
        x.campo === m.campo &&
        !x.va &&
        Boolean(x.vb),
    );
    if (!nuova) continue;
    if (m.v.prima) nuova.v.prima = m.v.prima;
    spente.add(m);
  }
  for (const m of mosse) {
    if (spente.has(m)) continue;
    // Al cambio di mese l'importo scritto a mano e il "nascondi" delle entrate
    // attese non si riportano (vedi `riportaStatiCassa`): cadono da soli.
    if (
      m.k.startsWith("attc|") &&
      m.k.slice(5, 12) < meseVero &&
      (m.campo === "i" || m.campo === "x") &&
      !m.vb
    )
      continue;
    out.push(m.v);
  }

  // --- righe scritte a mano --------------------------------------------------
  const pm = new Map((prima.manuali ?? []).map((m) => [m.id, m]));
  const dm = new Map((dopo.manuali ?? []).map((m) => [m.id, m]));
  for (const [id, m] of dm) {
    const v = pm.get(id);
    const riga = testoReg(m.descrizione) || "riga a mano";
    if (!v) {
      out.push(
        voce(riga, "aggiunta", undefined, numReg(m.importo), m.entrata ? "entrata" : m.secchio),
      );
      continue;
    }
    if (r2(v.importo) !== r2(m.importo))
      out.push(voce(riga, "importo", numReg(v.importo), numReg(m.importo)));
    // Le entrate scritte a mano non hanno colonna: stanno tra le entranti.
    if (!m.entrata && v.secchio !== m.secchio)
      out.push(voce(riga, "colonna", v.secchio, m.secchio));
    if (v.data !== m.data) out.push(voce(riga, "data", v.data, m.data));
    if (v.descrizione !== m.descrizione)
      out.push(voce(riga, "nome", testoReg(v.descrizione), testoReg(m.descrizione)));
    if ((v.nota ?? "") !== (m.nota ?? ""))
      out.push(voce(riga, "nota", testoReg(v.nota), testoReg(m.nota)));
    if ((v.p ?? "") !== (m.p ?? "")) out.push(voce(riga, "priorita", v.p ?? "", m.p ?? ""));
    if (Boolean(v.ricorrente) !== Boolean(m.ricorrente))
      out.push(voce(riga, "ogniMese", v.ricorrente ? "1" : "", m.ricorrente ? "1" : ""));
  }
  for (const [id, m] of pm)
    if (!dm.has(id))
      out.push(
        voce(
          testoReg(m.descrizione) || "riga a mano",
          "eliminata",
          numReg(m.importo),
          undefined,
          m.entrata ? "entrata" : m.secchio,
        ),
      );

  // --- fotografie, saldo, acconti, "Entra ora", periodo ----------------------
  const fotoPrima = new Set((prima.fotografie ?? []).map((f) => f.id));
  const fotoDopo = new Set((dopo.fotografie ?? []).map((f) => f.id));
  let fotoNuova = false;
  for (const f of dopo.fotografie ?? [])
    if (!fotoPrima.has(f.id)) {
      fotoNuova = true;
      out.push(voce(`Fotografia del ${ddmm(f.data)}`, "fotoSalvata"));
    }
  for (const f of prima.fotografie ?? [])
    if (!fotoDopo.has(f.id)) out.push(voce(`Fotografia del ${ddmm(f.data)}`, "fotoEliminata"));
  // Salvando una fotografia il saldo del momento viene scritto da solo.
  const sp = prima.saldoManuale?.importo;
  const sd = dopo.saldoManuale?.importo;
  if (
    !fotoNuova &&
    (sp ?? null) !== (sd ?? null) &&
    (sp == null || sd == null || r2(sp) !== r2(sd))
  )
    out.push(voce("Saldo banca scritto a mano", "importo", numReg(sp), numReg(sd)));
  const mesiAcc = new Set([
    ...Object.keys(prima.acconti ?? {}),
    ...Object.keys(dopo.acconti ?? {}),
  ]);
  for (const m of mesiAcc) {
    const a = prima.acconti?.[m];
    const b = dopo.acconti?.[m];
    if (r2(a ?? 0) !== r2(b ?? 0))
      out.push(
        voce(`Acconti già in banca · ${etichettaMeseCassa(m)}`, "importo", numReg(a), numReg(b)),
      );
  }
  const chiaviAcc = new Set([
    ...Object.keys(prima.accordi ?? {}),
    ...Object.keys(dopo.accordi ?? {}),
  ]);
  for (const k of chiaviAcc) {
    const a = prima.accordi?.[k];
    const b = dopo.accordi?.[k];
    if ((a ?? null) === (b ?? null) || (a != null && b != null && r2(a) === r2(b))) continue;
    out.push(voce(testoReg(etichette[`acc|${k}`]?.n) || k, "entraOra", numReg(a), numReg(b)));
  }
  if ((prima.giornoLimite ?? 5) !== (dopo.giornoLimite ?? 5))
    out.push(
      voce(
        "Periodo dopo la fine del mese",
        "periodo",
        `1-${prima.giornoLimite ?? 5}`,
        `1-${dopo.giornoLimite ?? 5}`,
      ),
    );

  // Importi e colonne per primi; un salvataggio enorme non riempie il registro.
  const PESO: Partial<Record<CosaRegistroCassa, number>> = {
    importo: 0,
    entraOra: 0,
    colonna: 1,
    standby: 1,
    aggiunta: 1,
    eliminata: 1,
    tolta: 1,
    rimessa: 1,
  };
  const ordinate = out
    .map((v, i) => ({ v, i }))
    .sort((a, b) => (PESO[a.v.cosa] ?? 2) - (PESO[b.v.cosa] ?? 2) || a.i - b.i)
    .map((x) => x.v);
  if (ordinate.length <= REGISTRO_PER_SALVATAGGIO) return ordinate;
  const resto = ordinate.length - (REGISTRO_PER_SALVATAGGIO - 1);
  return [
    ...ordinate.slice(0, REGISTRO_PER_SALVATAGGIO - 1),
    voce("…", "altre", undefined, String(resto)),
  ];
}
