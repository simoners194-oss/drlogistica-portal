// DR Portal — Finanza → Flussi → vista "Cassa proprietà".
// IL FOGLIO del commercialista, tale e quale: colonne Entrate | Note |
// Saldo | Uscite | 1-5 del mese dopo | Standby | Note | Note2, i totali in
// fondo con le sue etichette, le fotografie come le linguette dei fogli
// Excel ("1210"/"1510"). Niente cruscotti: la proprietà legge solo questo.
// Si lavora dentro le celle: clic su una cella vuota delle tre colonne per
// spostare un'uscita, clic sull'importo per correggerlo (stipendi, fiscale,
// fissi, attesi), Note2 è una cella scrivibile, la × a bordo riga toglie la
// riga. Logica in lib/cassa-logic; dati in FinanzaData/cassa.json.
import { useEffect, useLayoutEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { toast } from "sonner";
import {
  CalendarDays,
  Camera,
  Download,
  ChevronDown,
  Filter,
  History,
  ListTodo,
  Loader2,
  Lock,
  Minimize2,
  Pencil,
  ListChecks,
  Plus,
  Printer,
  Search,
  StickyNote,
  Tv,
  X,
} from "lucide-react";
import { useLang } from "@/lib/i18n";
import { EsportaStampa } from "@/components/EsportaStampa";
import {
  SchedaClienteCassa,
  SchedaFiscaleCassa,
  SchedaGruppoCassa,
  type ScadenzaFiscaleVista,
} from "@/components/CassaSchede";
import type { FatturaConStato, TerminePagamento } from "@/lib/fatture-logic";
import type {
  CostoFisso,
  FornitoreInfo,
  ParcoPerRipartizione,
  QuotaAppalto,
} from "@/lib/flussi-logic";
import type { ScadenzaFiscale } from "@/lib/fiscale-logic";
import type { SpMovimento } from "@/lib/sharepoint.server";
import { spEbSaldoCache } from "@/lib/sharepoint.functions";
import { spStipendiGet } from "@/lib/stipendi.functions";
import { spCassaGet, spCassaSalva } from "@/lib/cassa.functions";
import {
  COLONNE_USCITE,
  FILTRI_VUOTI,
  SENZA,
  bloccoEntrata,
  clientiDi,
  distinti,
  filtraEntrate,
  filtraUscite,
  filtroEntrateAttivo,
  filtroUsciteAttivo,
  sommaCelle,
  tipologiaDi,
  type BloccoEntrate,
  type FiltriFoglio,
} from "@/lib/cassa-filtri";
import {
  apriStampa,
  csvSezioni,
  htmlStampaSezioni,
  sezioniCassa,
  type EtichetteStampa,
  type SezioneCassa,
  type SezioneCassaId,
} from "@/lib/cassa-stampa";
import { esportaCsvFile } from "@/lib/csv";
import type { StipendiDb } from "@/lib/stipendi-logic";
import {
  agendaCassa,
  annullaSpostamentoCassa,
  calendarioEntrate,
  chiaveSceltaFattura,
  costruisciCassa,
  creaFotografia,
  etichettaMeseCassa,
  etichettaProssimi,
  etichettaProssimiBreve,
  gruppoDiCliente,
  limiteDefault,
  riportaStatiCassa,
  sceltaFatturaDi,
  stipendiDaPagare,
  tokenGruppi,
  type CassaDb,
  type CosaRegistroCassa,
  type DivisioneRigaCassa,
  type EtichettaRigaCassa,
  type FotografiaCassa,
  type GruppoClientiCassa,
  type PosizioneCassa,
  type PrimaDelloSpostamentoCassa,
  type PrioritaCassa,
  type QuoteColonneCassa,
  type RigaCassa,
  type RigaManualeCassa,
  type SceltaFattura,
  type SecchioCassa,
  type StatoRigaCassa,
  type TipoRigaCassa,
  type TotaliCassa,
  type VoceAgenda,
  type VoceAgendaVista,
  type VoceDettaglioCassa,
  type VoceRegistroCassa,
  type AltreSpeseCassa,
} from "@/lib/cassa-logic";

type TFn = ReturnType<typeof useLang>["t"];

const fmt = (n: number) =>
  n.toLocaleString("it-IT", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const fmtData = (iso: string) => (iso ? iso.slice(0, 10).split("-").reverse().join("/") : "—");
const ddmm = (iso: string) => (iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}` : "");
/** Con l'anno a due cifre: per le attese ("entranti metti anche anno", Simone 02/11/2026). */
const ddmmyy = (iso: string) =>
  iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(2, 4)}` : "";
const oggiISO = () => new Date().toISOString().slice(0, 10);
const parseNum = (s: string): number | null => {
  const n = Number(s.trim().replace(/\./g, "").replace(",", "."));
  return s.trim() && Number.isFinite(n) ? n : null;
};
const inputCls =
  "rounded-lg border border-border bg-background px-2 py-1 text-sm text-foreground focus:outline-none focus:ring-2 focus:ring-primary/40";
/** Ultimo saldo banca visto in questa sessione: si dipinge subito al rientro
 *  nella vista, poi si riaggiorna dalla cache del server. */
let saldoMemo: { saldo: number; al?: string } | null = null;

/** Riga del foglio, uguale per la vista viva e per una fotografia. */
interface Cella {
  chiave: string;
  tipo: TipoRigaCassa;
  nome: string;
  dettaglio: string;
  importo: number;
  importoOrigine: number;
  secchio: SecchioCassa;
  entrata: boolean;
  attesa: boolean;
  /** Entrata attesa messa in standby: a mano = blocco "Standby 2" (non la
   *  incasseremo); dall'accordo (`daAccordo`) = blocco "Standby". */
  parcheggiata: boolean;
  /** Entrata attesa da sollecitare (blocco "Da sollecitare"). */
  daSollecitare: boolean;
  nota: string;
  data: string;
  certa: boolean;
  documenti: number;
  editabile: boolean;
  priorita?: PrioritaCassa;
  dataScelta: boolean;
  modalita?: string;
  stima?: boolean;
  /** Stima ad addebito automatico: quando è previsto e l'ultimo in banca. */
  addebito?: {
    previsto: string;
    ultimo?: { data: string; importo: number };
    attesaDal?: string;
  };
  /** Per raggruppare le uscite per tipologia o per cliente. */
  tipologia?: string;
  cliente?: string;
  /** Righe di gruppo: i fornitori dentro, per aprirli con un clic. */
  membri?: { nome: string; importo: number; tipo: TipoRigaCassa }[];
  /** Promemoria della scheda fornitore (icona col testo al passaggio). */
  promemoria?: string;
  /** Scadenze dentro la riga (Fiscale/IVA/Banca): per il popup. */
  voci?: VoceDettaglioCassa[];
  /** Quote per appalto del fornitore: "Uscite per cliente" divide la riga. */
  quote?: QuotaAppalto[];
  /** Entrate unite per gruppo: le società dentro la riga. */
  membriClienti?: string[];
  /** Entrate attese: chiave della controparte, per l'accordo sugli entranti. */
  chiaveControparte?: string;
  /** Riga dell'accordo (quanto entra); totale = quanto era atteso. */
  accordo?: { totale: number };
  /** In standby per via dell'accordo, col residuo non coperto. */
  daAccordo?: boolean;
  /** In standby perché scelta fattura per fattura nella scheda del cliente. */
  sceltaFattura?: SceltaFattura;
  /** Le fatture dentro la riga (nomeFile). */
  fatture?: string[];
  /** Attesa con la data dopo la fine del mese: blocco "Incassi 1-N". */
  nelPeriodo?: boolean;
  /** Fattura attesa con la data dopo il periodo: blocco delle fatture future. */
  oltrePeriodo?: boolean;
  /** Quanto è stato tolto per compensazione: la riga mostra già il netto. */
  compensato?: number;
  /** Parte di una riga divisa a mano tra le colonne (1.132.0). */
  divisa?: DivisioneRigaCassa;
  /** Riga divisa ridisegnata su una riga sola: tutte le sue parti. */
  parti?: Cella[];
}

/** Vista raggruppata delle uscite (Simone 02/11/2026: "raggruppare le spese
 *  per tipologia o per cliente"): una riga per gruppo e colonna, in sola
 *  lettura (chiave "grp|…"), con l'elenco dei fornitori nel dettaglio. */
type Raggruppa = "fornitore" | "tipologia" | "cliente";
function raggruppaUscite(uscite: readonly Cella[], per: Raggruppa, t: TFn): Cella[] {
  if (per === "fornitore") return [...uscite];
  const gruppi = new Map<string, Cella & { nomi: string[] }>();
  for (const u of uscite) {
    // Per cliente, un fornitore ripartito su più appalti (quote della scheda
    // o dai mezzi) si divide: ogni appalto prende la sua percentuale —
    // Simone 09/11/2026 ("dividere meglio le spese").
    const parti =
      per === "cliente" && u.quote && u.quote.length > 1
        ? u.quote.map((q) => ({
            g: q.appalto.trim() || t("cpr.senzaCliente"),
            importo: Math.round(u.importo * q.quota) / 100,
            nome: `${u.nome} ${q.quota}%`,
          }))
        : [
            {
              g:
                (per === "tipologia" ? u.tipologia : u.cliente)?.trim() ||
                t(per === "tipologia" ? "cpr.senzaTipologia" : "cpr.senzaCliente"),
              importo: u.importo,
              nome: u.nome,
            },
          ];
    for (const p of parti) {
      const g = p.g;
      const k = `grp|${per}|${g.toLowerCase()}|${u.secchio}`;
      const r = gruppi.get(k) ?? {
        ...u,
        chiave: k,
        tipo: "passiva",
        nome: g,
        dettaglio: "",
        importo: 0,
        importoOrigine: 0,
        nota: "",
        certa: true,
        documenti: 0,
        editabile: false,
        priorita: undefined,
        dataScelta: false,
        modalita: undefined,
        stima: false,
        membri: [],
        nomi: [],
      };
      r.importo = Math.round((r.importo + p.importo) * 100) / 100;
      r.importoOrigine = r.importo;
      r.documenti += 1;
      if (u.data < r.data) r.data = u.data;
      r.nomi.push(`${p.nome} ${fmt(p.importo)}`);
      r.membri?.push({ nome: u.nome, importo: p.importo, tipo: u.tipo });
      gruppi.set(k, r);
    }
  }
  return [...gruppi.values()]
    .map((r) => ({ ...r, dettaglio: r.nomi.join(" · ") }))
    .sort((a, b) => b.importo - a.importo || a.nome.localeCompare(b.nome, "it"));
}
const eGruppo = (c: Cella) => c.chiave.startsWith("grp|");
/** RIGA DIVISA TRA LE COLONNE (1.132.0, Simone 21/12/2026: "nella stessa riga
 *  mettere importi da pagare subito, dal 1 al 15, stand by e stand by2, così
 *  posso suddividerli"). Nei conti la riga è una parte per colonna; nel foglio
 *  torna una riga sola con un importo in ogni colonna. Nota, priorità e
 *  divisione stanno sulla chiave della riga intera. */
const kRiga = (c: Cella) => c.divisa?.base ?? c.chiave;
function unisciParti(celle: readonly Cella[]): Cella[] {
  const out: Cella[] = [];
  const dove = new Map<string, number>();
  for (const c of celle) {
    const base = c.divisa?.base;
    if (!base) {
      out.push(c);
      continue;
    }
    const i = dove.get(base);
    if (i == null) {
      dove.set(base, out.length);
      out.push({ ...c, chiave: base, parti: [c] });
    } else out[i] = { ...out[i], parti: [...(out[i].parti ?? []), c] };
  }
  return out.map((c) => {
    // Dalla fotografia arrivano solo le parti: totale e divisione si rifanno.
    if (!c.parti || !c.divisa || c.divisa.totale > 0) return c;
    const quote: QuoteColonneCassa = {};
    for (const x of c.parti) quote[x.secchio] = x.importo;
    const totale = Math.round(c.parti.reduce((t, x) => t + x.importo, 0) * 100) / 100;
    return { ...c, divisa: { ...c.divisa, totale, quote } };
  });
}
/** Quanto di una riga sta in una colonna (per una riga divisa, la sua parte). */
const importoIn = (u: Cella, col: SecchioCassa): number | undefined =>
  u.parti
    ? u.parti.find((x) => x.secchio === col)?.importo
    : u.secchio === col
      ? u.importo
      : undefined;
/** I nomi del foglio sono link (Simone 04/11/2026, "come su vista classica"). */
const LINK_CLS =
  "text-left underline decoration-dotted decoration-border underline-offset-4 hover:text-primary hover:decoration-primary";

const daRiga = (r: RigaCassa): Cella => ({
  chiave: r.chiave,
  tipo: r.tipo,
  nome: r.controparte,
  dettaglio: r.descrizione,
  importo: r.importo,
  importoOrigine: r.importoOrigine,
  secchio: r.secchio,
  entrata: r.entrata,
  attesa: r.standbyIncasso || r.parcheggiata,
  parcheggiata: r.parcheggiata,
  daSollecitare: r.daSollecitare,
  nota: r.nota,
  data: r.scadenza,
  certa: r.certa,
  documenti: r.documenti,
  editabile: r.editabile,
  priorita: r.priorita,
  dataScelta: r.dataScelta,
  modalita: r.modalita,
  stima: r.stima,
  addebito: r.addebito,
  tipologia: r.tipologia,
  cliente: r.cliente,
  promemoria: r.promemoria,
  voci: r.voci,
  quote: r.quote,
  membriClienti: r.membriClienti,
  chiaveControparte: r.chiaveControparte,
  accordo: r.accordo,
  daAccordo: r.daAccordo,
  sceltaFattura: r.sceltaFattura,
  fatture: r.fatture,
  nelPeriodo: r.nelPeriodo,
  oltrePeriodo: r.oltrePeriodo,
  compensato: r.compensato,
  divisa: r.divisa,
});

/** La colonna Entrate in tre blocchi col loro totale: "Già entrate" (in
 *  banca, dentro il saldo), "Entranti" (attese = standby incasso, al netto
 *  degli acconti) e "Standby" (attese parcheggiate, non contano) — Simone
 *  19/10 e 02/11/2026. */
/** CLIENTI SOTTO UN TOTALE SOLO (Simone 19/11/2026: "Univex uniscilo tutto
 *  sotto un unico Cliente Univex totale, si apre poi con il + e si vedono i
 *  clienti come ora. Univex srl, Univex Freight, Univex Healthcare e Nolvex").
 *  È solo il modo di mostrarli: nel foglio le società restano distinte, con i
 *  loro accordi, le loro compensazioni e le loro fatture. Una società sta nel
 *  gruppo se il suo nome contiene una di queste parole. */
const GRUPPI_ENTRATE: readonly GruppoClientiCassa[] = [
  { nome: "Univex", token: ["univex", "nolvex"] },
];

type SlotE =
  /** Testata di un blocco: somma delle voci che ha sotto, quante sono, e se
   *  è richiuso (Simone 11/11/2026: "chiudere anche entrate, entranti e
   *  standby con un +"). */
  | {
      kind: "head";
      id: BloccoEntrate;
      label: string;
      value: number;
      n: number;
      chiuso: boolean;
    }
  /** `rientro` = 1 per le righe dentro un gruppo aperto. */
  | { kind: "riga"; c: Cella; figlio?: boolean; rientro?: number }
  /** Cliente con più fatture attese: una riga sola col totale e il "+" che
   *  apre le singole fatture (Simone 10/11/2026, "un + per cliente").
   *  Con `gruppo` (quante società ha dentro) è il totale di un gruppo di
   *  clienti: il "+" apre le società, ognuna come sempre. */
  | {
      kind: "padre";
      c: Cella;
      figli: Cella[];
      aperto: boolean;
      rientro?: number;
      gruppo?: number;
    };
function slotsEntrate(
  entrate: readonly Cella[],
  t: TFn,
  espansi: ReadonlySet<string> = new Set(),
  /** Blocchi richiusi ("e:gia", "e:entranti"…): resta solo la testata. */
  chiusi: ReadonlySet<string> = new Set(),
  /** Gruppi di clienti tutti aperti (con un filtro acceso: quello che si
   *  cerca non deve restare nascosto sotto un totale richiuso). */
  gruppiAperti = false,
  /** Fin dove guarda il foglio: dà il nome al blocco "Incassi 1-N". */
  limite = "",
): SlotE[] {
  // Per cliente: le fatture dello stesso cliente (o gruppo) stanno sotto una
  // riga padre col totale; il "+" le apre una per scadenza. Vale per gli
  // entranti, per le "da sollecitare" e per lo standby (Simone 10/11/2026).
  const conPadri = (lista: readonly Cella[], prefisso: string): SlotE[] => {
    const perCliente = new Map<string, Cella[]>();
    for (const c of lista) {
      const l = perCliente.get(c.nome) ?? [];
      l.push(c);
      perCliente.set(c.nome, l);
    }
    // Un cliente: la sua riga sola, oppure il padre con le sue fatture.
    const diCliente = (nome: string, figli: Cella[], rientro: number): SlotE[] => {
      if (figli.length === 1) return [{ kind: "riga", c: figli[0], rientro }];
      // Le righe scritte a mano non si chiudono sotto un totale (1.131.1,
      // Simone 21/12/2026: "queste manuale dammi la possibilità di
      // modificarlo direttamente"): due righe a mano con lo stesso nome
      // restano due righe, ognuna con importo, nome, data e × cliccabili.
      if (figli.every((c) => c.tipo === "manuale" || c.tipo === "amex"))
        return figli.map((c): SlotE => ({ kind: "riga", c, rientro }));
      // La riga del cliente prende l'aspetto di una sua fattura, non della
      // compensazione: così resta la casella "Entra ora" anche nello Standby.
      const primo = figli.find((c) => c.tipo !== "compensazione") ?? figli[0];
      const importo = Math.round(figli.reduce((s, c) => s + c.importo, 0) * 100) / 100;
      const padre: Cella = {
        ...primo,
        chiave: `${prefisso}|${nome}`,
        importo,
        importoOrigine: importo,
        data: figli.reduce((m, c) => (c.data < m ? c.data : m), primo.data),
        documenti: figli.reduce((s, c) => s + c.documenti, 0),
        dettaglio: figli.map((c) => `${ddmm(c.data)} ${fmt(c.importo)}`).join(" · "),
        nota: "",
        editabile: false,
        dataScelta: false,
        priorita: undefined,
      };
      const aperto = espansi.has("*") || espansi.has(`${prefisso}|${nome}`);
      const righe: SlotE[] = [{ kind: "padre", c: padre, figli, aperto, rientro }];
      if (aperto) for (const c of figli) righe.push({ kind: "riga", c, figlio: true, rientro });
      return righe;
    };
    // I clienti di un gruppo (Univex): un totale solo, che col "+" si apre
    // nelle società. Serve che nel blocco ce ne siano almeno due.
    const gruppoDi = (nome: string, celle: Cella[]) =>
      celle.some((c) => c.tipo === "attiva") ? gruppoDiCliente(nome, GRUPPI_ENTRATE) : undefined;
    const membriDi = new Map<string, { nome: string; celle: Cella[] }[]>();
    for (const [nome, figli] of perCliente) {
      const g = gruppoDi(nome, figli);
      if (g) membriDi.set(g.nome, [...(membriDi.get(g.nome) ?? []), { nome, celle: figli }]);
    }
    const out: SlotE[] = [];
    const fatti = new Set<string>();
    for (const [nome, figli] of perCliente) {
      const g = gruppoDi(nome, figli);
      const membri = g ? (membriDi.get(g.nome) ?? []) : [];
      if (!g || membri.length < 2) {
        out.push(...diCliente(nome, figli, 0));
        continue;
      }
      if (fatti.has(g.nome)) continue;
      fatti.add(g.nome);
      const tutte = membri.flatMap((m) => m.celle);
      const primo = tutte.find((c) => c.tipo !== "compensazione") ?? tutte[0];
      const importo = sommaCelle(tutte);
      const chiave = `${prefisso}|grp|${g.nome}`;
      const padre: Cella = {
        ...primo,
        chiave,
        nome: `${g.nome} ${t("cpr.gruppoTotale")}`,
        importo,
        importoOrigine: importo,
        data: tutte.reduce((m, c) => (c.data < m ? c.data : m), primo.data),
        documenti: tutte.reduce((s, c) => s + c.documenti, 0),
        dettaglio: membri.map((m) => `${m.nome} ${fmt(sommaCelle(m.celle))}`).join(" · "),
        nota: "",
        editabile: false,
        dataScelta: false,
        priorita: undefined,
        // È un totale: niente accordo, compensazione o scelta suoi.
        chiaveControparte: undefined,
        accordo: undefined,
        compensato: undefined,
        sceltaFattura: undefined,
        fatture: undefined,
        membriClienti: membri.map((m) => m.nome),
      };
      const aperto = gruppiAperti || espansi.has("*") || espansi.has(chiave);
      out.push({ kind: "padre", c: padre, figli: tutte, aperto, gruppo: membri.length });
      if (aperto) for (const m of membri) out.push(...diCliente(m.nome, m.celle, 1));
    }
    return out;
  };
  const blocco = (id: BloccoEntrate) => entrate.filter((c) => bloccoEntrata(c) === id);
  const gia = blocco("gia");
  const ent = blocco("entranti");
  const per = blocco("periodo");
  const fut = blocco("futuro");
  // Il giorno dopo il limite: da lì cominciano le fatture future.
  const dalGiorno = limite
    ? ddmm(new Date(Date.parse(`${limite}T00:00:00Z`) + 86400000).toISOString().slice(0, 10))
    : "";
  const stb = blocco("standby");
  const stb2 = blocco("standby2");
  const blocchi: { id: BloccoEntrate; label: string; celle: Cella[]; slots: () => SlotE[] }[] = [
    {
      id: "gia",
      label: t("cpr.giaEntrate"),
      celle: gia,
      slots: () => gia.map((c): SlotE => ({ kind: "riga", c })),
    },
    { id: "entranti", label: t("cpr.entranti"), celle: ent, slots: () => conPadri(ent, "cli") },
    // INCASSI NEL PERIODO (1.124.0): le attese con la data dopo la fine del
    // mese, nello stesso periodo della colonna "1-N" delle uscite.
    {
      id: "periodo",
      label: `${t("cpr.incassiPeriodo")} ${limite ? etichettaProssimi(limite) : ""}`.trim(),
      celle: per,
      slots: () => conPadri(per, "per"),
    },
    // Due standby (Simone 19/11/2026): "Standby" = in attesa di accordo, per
    // poterle recuperare (il resto degli accordi e le fatture scelte una per
    // una); "Standby 2" = perse.
    { id: "standby", label: t("cpr.eStandby"), celle: stb, slots: () => conPadri(stb, "stb") },
    {
      id: "standby2",
      label: t("cpr.eStandby2"),
      celle: stb2,
      slots: () => conPadri(stb2, "stb2"),
    },
    // FATTURE FUTURE (1.125.0, Simone 19/11/2026): quelle che scadono dopo il
    // periodo. In fondo alle entrate, fuori dal conto.
    {
      id: "futuro",
      label: `${t("cpr.fattureFuture")} · ${t("cpr.fattureFutureDal")} ${dalGiorno} ${t("cpr.fattureFutureInPoi")}`,
      celle: fut,
      slots: () => conPadri(fut, "fut"),
    },
  ];
  // Ogni testata porta la somma delle SUE voci (così i numeri tornano a
  // colpo d'occhio); i blocchi senza voci non compaiono.
  return blocchi
    .filter((b) => b.celle.length > 0)
    .flatMap((b): SlotE[] => {
      const chiuso = chiusi.has(`e:${b.id}`);
      return [
        {
          kind: "head",
          id: b.id,
          label: b.label,
          value: sommaCelle(b.celle),
          n: b.celle.length,
          chiuso,
        },
        ...(chiuso ? [] : b.slots()),
      ];
    });
}

/** Le uscite in blocchi come le entrate (Simone 11/11/2026: "le uscite
 *  imminenti salgono in alto, poi le standby e poi le standby 2, tutto
 *  chiudibile con il +"): imminenti, 1-5 del mese dopo, standby, standby 2.
 *  Dentro ogni blocco resta l'ordine del foglio (scadenza e nome). */
type SlotU =
  | { kind: "head"; col: SecchioCassa; label: string; value: number; n: number; chiuso: boolean }
  /** Ordine del foglio (una lista sola): la riga coi totali delle quattro colonne. */
  | { kind: "totali"; valori: Record<SecchioCassa, number>; n: number; chiuso: boolean }
  | { kind: "riga"; c: Cella; aperta?: boolean }
  /** Una voce dentro la riga aperta col "+" (le tipologie delle Altre spese). */
  | { kind: "voce"; padre: Cella; v: VoceDettaglioCassa };
/** Le righe che si aprono col "+" per vedere da cosa sono composte. */
const haVoci = (c: Cella) => c.tipo === "altre" && (c.voci?.length ?? 0) > 0;
/** Come si elencano le uscite. "foglio" (Simone 13/11/2026: "non ordinare
 *  più per uscite, data, standby, standby 2… quando sposta i movimenti non si
 *  devono riordinare"): UNA lista nell'ordine del foglio, per scadenza e
 *  nome, qualunque sia la colonna; spostando una voce da una colonna
 *  all'altra la riga resta dov'è. "colonne": i quattro blocchi della 1.110.0
 *  (imminenti, 1-5 del mese dopo, standby, standby 2), a richiesta. */
export type OrdineUscite = "foglio" | "colonne";

function slotsUscite(
  uscite: readonly Cella[],
  t: TFn,
  limite: string,
  chiusi: ReadonlySet<string> = new Set(),
  espansi: ReadonlySet<string> = new Set(),
  ordine: OrdineUscite = "foglio",
  /** La riga coi totali delle quattro colonne in testa alla lista. Nel foglio
   *  a schermo no: lì i totali stanno nella testata fissa (1.119.1). */
  rigaTotali = true,
): SlotU[] {
  const righeDi = (celle: readonly Cella[]): SlotU[] =>
    celle.flatMap((c): SlotU[] => {
      const aperta = haVoci(c) && espansi.has(c.chiave);
      return [
        { kind: "riga", c, aperta },
        ...(aperta ? (c.voci ?? []).map((v): SlotU => ({ kind: "voce", padre: c, v })) : []),
      ];
    });
  if (ordine === "foglio") {
    if (!uscite.length) return [];
    const chiuso = chiusi.has("u:foglio");
    const valori = Object.fromEntries(
      COLONNE_USCITE.map((col) => [col, sommaCelle(uscite.filter((u) => u.secchio === col))]),
    ) as Record<SecchioCassa, number>;
    // Una riga divisa tra le colonne è una riga sola del foglio.
    const unite = unisciParti(uscite);
    return [
      ...(rigaTotali ? [{ kind: "totali", valori, n: unite.length, chiuso } as const] : []),
      ...(chiuso ? [] : righeDi(unite)),
    ];
  }
  const etichetta: Record<SecchioCassa, string> = {
    ora: t("cpr.vUsciteOra"),
    prossimi: `${t("cpr.colUscite")} ${etichettaProssimi(limite)}`,
    standby: t("cpr.vStandbyUscite"),
    standby2: t("cpr.vStandby2Uscite"),
  };
  return COLONNE_USCITE.flatMap((col): SlotU[] => {
    const celle = uscite.filter((u) => u.secchio === col);
    if (!celle.length) return [];
    const chiuso = chiusi.has(`u:${col}`);
    return [
      {
        kind: "head",
        col,
        label: etichetta[col],
        value: sommaCelle(celle),
        n: celle.length,
        chiuso,
      },
      ...(chiuso ? [] : righeDi(celle)),
    ];
  });
}

function daFoto(r: FotografiaCassa["righe"][number]): Cella {
  return {
    chiave: r.k,
    tipo: r.t,
    nome: r.c,
    dettaglio: r.d,
    importo: r.i,
    importoOrigine: r.i,
    secchio: r.b,
    entrata: r.e,
    attesa: Boolean(r.si) || Boolean(r.sp),
    parcheggiata: Boolean(r.sp),
    daAccordo: r.sa ? true : undefined,
    nelPeriodo: r.np ? true : undefined,
    daSollecitare: false,
    nota: r.n ?? "",
    data: r.s,
    certa: false,
    documenti: r.nd ?? 1,
    editabile: false,
    priorita: r.p,
    dataScelta: false,
    // Nella fotografia c'è solo la chiave della riga intera: totale e parti
    // si rifanno quando il foglio le rimette su una riga sola.
    divisa: r.dv ? { base: r.dv, totale: 0, casa: r.b, quote: {} } : undefined,
  };
}

export function CassaProprietaView({
  attive,
  passive,
  esclusioni,
  infoFornitori,
  fiscale,
  fiscaleFonte,
  fissi,
  altreSpese,
  movimenti,
  termini,
  onApriFornitore,
  mezzi,
  gruppi,
  avviso,
}: {
  /** Avviso da mostrare in testa (dati non caricati): sta dentro la vista
   *  perché si veda anche nella modalità TV. */
  avviso?: ReactNode;
  attive: readonly FatturaConStato[];
  passive: readonly FatturaConStato[];
  esclusioni: readonly { nome: string; mese?: string; meseFine?: string }[];
  infoFornitori: ReadonlyMap<string, FornitoreInfo>;
  fiscale: readonly ScadenzaFiscale[];
  /** Da quale file viene lo scadenzario (nome, salvato il, letto il): si
   *  legge in fondo al popup delle righe Fiscale / IVA / Banca. */
  fiscaleFonte?: string;
  fissi: readonly CostoFisso[];
  /** "Altre spese" stimate della vista classica (facoltative). */
  altreSpese?: AltreSpeseCassa;
  movimenti: readonly SpMovimento[];
  /** Termini di pagamento: per il mese di competenza delle fatture quando
   *  il bonifico dice "competenza agosto" (incassi riconosciuti dalla banca). */
  termini?: readonly TerminePagamento[];
  /** Clic sul nome di un fornitore: apre la scheda come nei Flussi. */
  onApriFornitore?: (nome: string) => void;
  /** Parco mezzi per la ripartizione automatica dei fornitori (facoltativo). */
  mezzi?: ParcoPerRipartizione;
  /** Gruppi di controparti (Resoconto → Gruppi): per unire le entrate per gruppo. */
  gruppi?: readonly { nome: string; membri: string }[];
}) {
  const { t } = useLang();
  // Il foglio com'è salvato. Quello che si usa (`db`, qui sotto) ha le
  // decisioni riportate nel mese che si guarda.
  const [dbSalvato, setDb] = useState<CassaDb | null>(null);
  const [stipendiDb, setStipendiDb] = useState<StipendiDb | null>(null);
  const [saldoBanca, setSaldoBanca] = useState<{ saldo: number; al?: string } | null>(saldoMemo);
  const [saldoErr, setSaldoErr] = useState(false);
  const [oggi, setOggi] = useState(oggiISO());
  // LE DECISIONI SEGUONO LA RIGA QUANDO CAMBIA IL MESE (1.127.1, Simone
  // 04/12/2026: "mi dà SG Logistics e Innovative in entranti ma non è vero").
  // Gli standby, le note e le date scritte a novembre valgono anche a
  // dicembre: si leggono e si salvano sempre sul mese della situazione, così
  // tutto il resto del foglio lavora su una sola decisione per riga.
  const db = useMemo(() => {
    if (!dbSalvato) return null;
    const stati = riportaStatiCassa(dbSalvato.stati, oggi.slice(0, 7), oggiISO().slice(0, 7));
    return stati === dbSalvato.stati ? dbSalvato : { ...dbSalvato, stati };
  }, [dbSalvato, oggi]);
  const [limite, setLimite] = useState("");
  const [saldoIn, setSaldoIn] = useState<string | null>(null);
  const [salvando, setSalvando] = useState(false);
  const [mostraOltre, setMostraOltre] = useState(false);
  const [fotoId, setFotoId] = useState<string | null>(null);
  // Uscite per fornitore (il foglio) oppure raggruppate per tipologia o cliente.
  const [raggruppa, setRaggruppa] = useState<Raggruppa>("fornitore");
  // Ordine delle uscite: parte SEMPRE dall'ordine del foglio (non si ricorda:
  // chi apre la cassa la trova come l'ha sempre vista); "per colonna" è una
  // scelta del momento.
  const [ordineUscite, setOrdineUscite] = useState<OrdineUscite>("foglio");
  // Filtri del foglio: solo vista, non si salvano.
  const [filtri, setFiltri] = useState<FiltriFoglio>(FILTRI_VUOTI);
  // SCHERMO TV (Simone 12/11/2026: "ottimizza la vista per la tv, me la
  // taglia sempre a destra"): la cassa a tutto schermo, senza menù né
  // testata, in sola lettura (senza i pulsanti di lavoro, che allargano il
  // foglio), disegnata sempre alla stessa larghezza e poi ingrandita o
  // rimpicciolita per riempire lo schermo: non resta mai tagliata.
  const [tv, setTv] = useState(false);
  // Dalla 1.113.1 la vista TV parte CON i pulsanti di lavoro: in riunione si
  // spostano le voci e si correggono gli importi dalla TV (Simone 12/11/2026:
  // "non mi fa spostare le voci, non mi fa cambiare le cifre"). Togliendo la
  // spunta "modifica" si ha la sola lettura.
  const [tvModifica, setTvModifica] = useState(true);
  const [finestra, setFinestra] = useState({ w: 0, h: 0 });
  useEffect(() => {
    const misura = () => setFinestra({ w: window.innerWidth, h: window.innerHeight });
    const tasto = (e: KeyboardEvent) => {
      const dentroUnCampo = (e.target as HTMLElement | null)?.closest?.("input,textarea,select");
      if (e.key === "Escape" && !dentroUnCampo) setTv(false);
    };
    // Uscendo dallo schermo intero del browser si esce anche dalla vista TV.
    const schermo = () => {
      if (!document.fullscreenElement) setTv(false);
    };
    const scorrimento = document.body.style.overflow;
    if (tv) {
      misura();
      document.body.style.overflow = "hidden";
      window.addEventListener("resize", misura);
      window.addEventListener("keydown", tasto);
      document.addEventListener("fullscreenchange", schermo);
    }
    return () => {
      document.body.style.overflow = scorrimento;
      window.removeEventListener("resize", misura);
      window.removeEventListener("keydown", tasto);
      document.removeEventListener("fullscreenchange", schermo);
    };
  }, [tv]);
  const entraTv = () => {
    setTvModifica(true);
    setTv(true);
    // Schermo intero del browser, se lo concede (sulla TV toglie le barre).
    try {
      void document.documentElement.requestFullscreen?.().catch(() => undefined);
    } catch {
      // senza schermo intero resta comunque la vista TV
    }
  };
  const esciTv = () => {
    setTv(false);
    if (document.fullscreenElement) void document.exitFullscreen().catch(() => undefined);
  };
  // Schede che si aprono dai nomi del foglio (Simone 04/11/2026): cliente
  // (le sue fatture aperte) e gruppo (i fornitori dentro); i fornitori
  // aprono la scheda dei Flussi tramite onApriFornitore.
  const [clienteAperto, setClienteAperto] = useState<string | null>(null);
  const [gruppoAperto, setGruppoAperto] = useState<Cella | null>(null);
  // La finestra del Fiscale: la riga cliccata e la sua colonna automatica
  // (questo mese / 1-N / oltre), che tiene insieme le scadenze della stessa
  // famiglia anche quando una esce dal gruppo e va su una riga a parte.
  const [fiscaleAperto, setFiscaleAperto] = useState<{
    c: Cella;
    auto?: SecchioCassa | "oltre";
  } | null>(null);

  // LETTURA FALLITA (1.115.0, incidente del 12/11/2026: Microsoft 365 ha
  // rifiutato le letture per qualche minuto e il foglio è uscito vuoto, col
  // saldo a zero, senza dire niente). Se il foglio salvato non si legge NON
  // si parte da un foglio vuoto (sembrava "sparito tutto"): resta l'avviso
  // col pulsante per riprovare. Il saldo non letto si scrive in rosso.
  const [dbErr, setDbErr] = useState<string | null>(null);
  const caricaDb = () => {
    setDbErr(null);
    spCassaGet()
      .then((d) => {
        setDb(d);
        setLimite(limiteDefault(oggiISO(), d.giornoLimite));
      })
      .catch((e) => setDbErr(e instanceof Error ? e.message : String(e)));
  };
  // Saldo dalla cache del server (una riga SharePoint, niente banca e
  // niente rilettura dei movimenti): arriva subito.
  const caricaSaldo = () => {
    spEbSaldoCache()
      .then((s) => {
        if (s) {
          saldoMemo = { saldo: s.saldo, al: s.aggiornatoAl };
          setSaldoBanca(saldoMemo);
          setSaldoErr(false);
        } else setSaldoErr(true);
      })
      .catch(() => setSaldoErr(true));
  };
  useEffect(() => {
    caricaDb();
    spStipendiGet()
      .then((d) => setStipendiDb(d))
      .catch(() => setStipendiDb(null));
    caricaSaldo();
    // Una volta sola, all'apertura.
  }, []);

  // Saldo: scritto a mano (vince), altrimenti dalla banca, altrimenti
  // l'ultimo scritto a mano e salvato.
  const saldo = useMemo(() => {
    if (saldoIn != null) {
      const n = parseNum(saldoIn);
      if (n != null) return n;
    }
    if (saldoBanca) return saldoBanca.saldo;
    return db?.saldoManuale?.importo ?? 0;
  }, [saldoIn, saldoBanca, db]);

  const stipendi = useMemo(
    () =>
      stipendiDb
        ? stipendiDaPagare(
            stipendiDb,
            (limite || oggi).slice(0, 7),
            oggi.slice(0, 7),
            db?.chiusure ?? {},
          )
        : [],
    [stipendiDb, limite, oggi, db?.chiusure],
  );

  const esito = useMemo(() => {
    if (!db || !limite) return null;
    return costruisciCassa({
      oggi,
      limite,
      saldo,
      attive,
      passive,
      esclusioni,
      infoFornitori,
      fiscale,
      fissi,
      altreSpese,
      movimenti: movimenti.map((m) => ({
        id: m.id,
        cliente: m.cliente,
        descrizione: m.descrizione,
        importo: m.importo,
        dataContabile: m.dataContabile,
      })),
      stipendi,
      mezzi,
      termini,
      gruppiClienti: tokenGruppi(gruppi ?? []),
      unisciClienti: Boolean(db.unisciClienti),
      db,
    });
  }, [
    db,
    limite,
    oggi,
    saldo,
    attive,
    passive,
    esclusioni,
    infoFornitori,
    fiscale,
    fissi,
    altreSpese,
    movimenti,
    stipendi,
    mezzi,
    termini,
    gruppi,
  ]);

  // --- salvataggio: ogni modifica scrive subito il db (piccolo) -------------
  // REGISTRO DELLE MODIFICHE (1.131.0): chi cambia cosa lo scrive il server,
  // confrontando il foglio che c'era con quello che arriva. La pagina manda
  // solo quello che il server non sa: il nome delle righe toccate come si
  // legge nel foglio, l'importo calcolato e la colonna automatica.
  const etichettePer = (prossimo: CassaDb): Record<string, EtichettaRigaCassa> => {
    const out: Record<string, EtichettaRigaCassa> = {};
    const base = dbSalvato;
    if (!base) return out;
    const righe = new Map<string, RigaCassa>();
    for (const r of [
      ...(esito?.righe ?? []),
      ...(esito?.oltre ?? []),
      ...(esito?.future ?? []),
      ...(esito?.addebitate ?? []),
    ])
      righe.set(r.chiave, r);
    const mese = oggi.slice(0, 7);
    const diversi = (a: unknown, b: unknown) =>
      JSON.stringify(a ?? null) !== JSON.stringify(b ?? null);
    for (const k of new Set([...Object.keys(base.stati), ...Object.keys(prossimo.stati)])) {
      if (!diversi(base.stati[k], prossimo.stati[k])) continue;
      const r =
        righe.get(k) ??
        (k.startsWith("attc|") && k.charAt(12) === "|"
          ? righe.get(`attc|${mese}|${k.slice(13)}`)
          : undefined);
      if (r) {
        out[k] = {
          n: nomeRegistro(r),
          i: r.divisa ? r.divisa.totale : r.importoOrigine,
          c: r.secchioAuto,
        };
      } else if (k.startsWith("pagb|")) {
        const p = esito?.pagateInBanca.find((x) => x.nomeFile === k.slice(5));
        if (p)
          out[k] = {
            n: `${p.fornitore} ${p.numero} · pagamento del ${ddmm(p.data)}`,
            i: p.importo,
          };
      } else if (k.startsWith("incb|")) {
        const p = esito?.incassateInBanca.find((x) => x.chiave === k.slice(5));
        if (p) out[k] = { n: `${p.cliente} · accredito del ${ddmm(p.data)}`, i: p.scalato };
      } else if (k.startsWith("attf|")) {
        const f = attive.find((x) => x.f.nomeFile === k.slice(5));
        if (f) out[k] = { n: `${f.f.cliente} ${f.f.numero}`, i: f.f.totale };
      } else if (k.startsWith("comp|")) {
        const c = esito?.compensazioni.find((x) => x.chiave === k);
        if (c) out[k] = { n: `${c.fornitore} · compensazione`, i: c.importo };
      }
    }
    for (const k of new Set([
      ...Object.keys(base.accordi ?? {}),
      ...Object.keys(prossimo.accordi ?? {}),
    ])) {
      if (!diversi(base.accordi?.[k], prossimo.accordi?.[k])) continue;
      const p = esito?.posizioni.find((x) => x.chiave === k);
      if (p) out[`acc|${k}`] = { n: `${p.nome} · Entra ora` };
    }
    return out;
  };
  // L'ultimo foglio messo in pagina e il salvataggio in corso. Servono a chi
  // agisce DOPO un salvataggio (l'annulla di uno spostamento): parte dal
  // foglio salvato davvero, senza aspettare che la pagina si ridisegni.
  const ultimoDb = useRef<CassaDb | null>(null);
  const inCorso = useRef<Promise<boolean>>(Promise.resolve(true));
  /** Salva il foglio. Risponde `true` se il salvataggio è riuscito. */
  const salva = (prossimo: CassaDb): Promise<boolean> => {
    const lavoro = (async () => {
      const etichette = etichettePer(prossimo);
      setDb(prossimo);
      ultimoDb.current = prossimo;
      setSalvando(true);
      try {
        // Il registro lo tiene il server: non serve rimandarglielo.
        const saved = await spCassaSalva({
          data: { db: { ...prossimo, registro: undefined }, etichette },
        });
        setDb(saved);
        ultimoDb.current = saved;
        return true;
      } catch (e) {
        toast.error(t("cpr.errSalva"), {
          description: e instanceof Error ? e.message : String(e),
        });
        try {
          const riletto = await spCassaGet();
          setDb(riletto);
          ultimoDb.current = riletto;
        } catch {
          /* resta il db locale */
        }
        return false;
      } finally {
        setSalvando(false);
      }
    })();
    inCorso.current = lavoro;
    return lavoro;
  };
  const setStato = (chiave: string, patch: Partial<StatoRigaCassa>) => {
    if (!db) return;
    // Uscita con le decisioni riportate da un'altra colonna del fornitore
    // (1.127.1): la modifica parte da quelle, la riga le fa sue e le chiavi
    // vecchie si cancellano, altrimenti lo standby tolto tornerebbe da solo.
    const riportata = db.stati[chiave]
      ? undefined
      : [...(esito?.righe ?? []), ...(esito?.oltre ?? [])].find(
          (r) => r.chiave === chiave && r.statoDa?.length,
        );
    const prev = db.stati[chiave] ?? riportata?.statoRiportato ?? {};
    const next: StatoRigaCassa = { ...prev, ...patch };
    for (const k of Object.keys(next) as (keyof StatoRigaCassa)[])
      if (next[k] === undefined || next[k] === false || next[k] === "") delete next[k];
    const stati = { ...db.stati };
    if (Object.keys(next).length) stati[chiave] = next;
    else delete stati[chiave];
    for (const k of riportata?.statoDa ?? []) delete stati[k];
    void salva({ ...db, stati });
  };
  const aggiungiManuale = (riga: Omit<RigaManualeCassa, "id">) => {
    if (!db) return;
    void salva({
      ...db,
      manuali: [...db.manuali, { ...riga, id: `M${Date.now().toString(36)}` }],
    });
  };
  const aggiornaManuale = (id: string, patch: Partial<RigaManualeCassa>) => {
    if (!db) return;
    void salva({
      ...db,
      manuali: db.manuali.map((m) => (m.id === id ? { ...m, ...patch } : m)),
    });
  };
  const eliminaManuale = (id: string) => {
    if (!db) return;
    const stati = { ...db.stati };
    delete stati[`man|${id}`];
    void salva({ ...db, manuali: db.manuali.filter((m) => m.id !== id), stati });
  };
  const salvaSaldoManuale = () => {
    if (!db || saldoIn == null) return;
    const n = parseNum(saldoIn);
    if (n == null) {
      setSaldoIn(null);
      return;
    }
    void salva({ ...db, saldoManuale: { importo: Math.round(n * 100) / 100, data: oggi } });
  };
  const salvaFotografia = () => {
    if (!db || !esito) return;
    const nota = window.prompt(t("cpr.fotoNotaPrompt"), "") ?? "";
    const foto = creaFotografia(esito, { data: oggi, limite, da: "", nota: nota || undefined });
    void salva({
      ...db,
      fotografie: [foto, ...db.fotografie].slice(0, 120),
      saldoManuale: { importo: saldo, data: oggi },
    });
    toast.success(t("cpr.fotoSalvata"));
  };
  const eliminaFotografia = (id: string) => {
    if (!db) return;
    if (!window.confirm(t("cpr.fotoEliminaConferma"))) return;
    void salva({ ...db, fotografie: db.fotografie.filter((f) => f.id !== id) });
    if (fotoId === id) setFotoId(null);
  };
  const cambiaLimite = (iso: string) => {
    if (!iso) return;
    setLimite(iso);
    const g = Number(iso.slice(8, 10));
    if (db && iso.slice(0, 7) === limiteDefault(oggi, 1).slice(0, 7) && g >= 1 && g <= 28)
      void salva({ ...db, giornoLimite: g });
  };

  // Entrate per società o per gruppo di controparti (Simone 10/11/2026):
  // scelta salvata nel db, così resta.
  const unisci = (on: boolean) => {
    if (!db) return;
    void salva({ ...db, unisciClienti: on || undefined });
  };
  // Spostare un'uscita in una colonna: se è la colonna automatica, si toglie
  // la forzatura; per le righe manuali si aggiorna la riga.
  // Spostare una riga DIVISA la riunisce: tutto l'importo va in quella colonna.
  const sposta = (c: Cella, col: SecchioCassa) => {
    const k = kRiga(c);
    if (c.tipo === "manuale" || c.tipo === "amex") {
      if (!db) return;
      // La colonna di una riga a mano sta sulla riga; la divisione, se c'è,
      // sta negli stati e si toglie nello stesso salvataggio.
      const stati = { ...db.stati };
      const st: StatoRigaCassa = { ...(stati[k] ?? {}) };
      delete st.q;
      delete st.qm;
      if (Object.keys(st).length) stati[k] = st;
      else delete stati[k];
      void salva({
        ...db,
        stati,
        manuali: db.manuali.map((m) => (m.id === k.slice(4) ? { ...m, secchio: col } : m)),
      });
      return;
    }
    const auto = esito?.righe.find((r) => r.chiave === k)?.secchioAuto;
    setStato(k, { b: col === auto ? undefined : col, q: undefined, qm: undefined });
  };
  // DIVIDERE UNA RIGA TRA LE COLONNE (1.132.0, Simone 21/12/2026: "dammi la
  // possibilità nella stessa riga di mettere importi da pagare subito, dal 1
  // al 15, stand by e stand by2, così posso suddividerli"). Arriva quanto va
  // in ogni colonna, già controllato: la somma è il totale della riga. Se
  // tutto sta in una colonna sola non è una divisione: la riga va lì intera.
  const dividi = (c: Cella, quote: QuoteColonneCassa) => {
    const colonne = COLONNE_USCITE.filter((col) => (quote[col] ?? 0) > 0);
    if (!colonne.length) return;
    if (colonne.length === 1) {
      sposta(c, colonne[0]);
      return;
    }
    setStato(kRiga(c), { q: quote, qm: oggi.slice(0, 7) });
  };
  // SPOSTARE CON LA FRECCIA SI PUÒ ANNULLARE (1.133.1, Simone 21/12/2026: una
  // riga era uscita da Standby 2 con un clic solo, e dal registro si vedeva
  // quando ma non perché). La freccia sposta subito, come prima; per qualche
  // secondo resta un avviso col nome della riga e "Annulla", che la rimette
  // dov'era: la colonna, e la divisione se la riga era divisa. L'annulla
  // aspetta che lo spostamento sia salvato e parte dal foglio salvato, così
  // non scavalca quello che è stato fatto nel frattempo.
  const spostaConAnnulla = (c: Cella, col: SecchioCassa) => {
    if (!db) return;
    const k = kRiga(c);
    const aMano = c.tipo === "manuale" || c.tipo === "amex";
    const riga = aMano ? db.manuali.find((m) => m.id === k.slice(4)) : undefined;
    if (aMano && !riga) return;
    // Le decisioni possono essere riportate da un'altra colonna del fornitore
    // (vedi setStato): quelle sono lo stato di prima.
    const st: StatoRigaCassa =
      db.stati[k] ??
      [...(esito?.righe ?? []), ...(esito?.oltre ?? [])].find(
        (r) => r.chiave === k && r.statoDa?.length,
      )?.statoRiportato ??
      {};
    const prima: PrimaDelloSpostamentoCassa = {
      chiave: k,
      ...(aMano ? {} : { b: st.b }),
      q: st.q,
      qm: st.qm,
      ...(riga ? { manuale: { id: riga.id, secchio: riga.secchio } } : {}),
    };
    sposta(c, col);
    const spostamento = inCorso.current;
    const nomeCol =
      col === "ora"
        ? t("cpr.colUscite")
        : col === "prossimi"
          ? etichettaProssimiBreve(limite)
          : col === "standby"
            ? t("cpr.colStandby")
            : t("cpr.colStandby2");
    toast(`${c.nome}: ${t("cpr.spostataIn")} ${nomeCol}`, {
      // Un avviso per riga: se la stessa riga si sposta di nuovo, vale l'ultimo.
      id: `sposta|${k}`,
      duration: 8000,
      action: {
        label: t("cpr.spostaAnnulla"),
        onClick: () => {
          void (async () => {
            const riuscito = await spostamento;
            await inCorso.current;
            const base = ultimoDb.current;
            if (!riuscito || !base) return;
            if (await salva(annullaSpostamentoCassa(base, prima)))
              toast.success(`${c.nome}: ${t("cpr.spostaAnnullata")}`);
          })();
        },
      },
    });
  };
  const correggi = (c: Cella, importo: number) => {
    if (c.tipo === "manuale" || c.tipo === "amex") {
      aggiornaManuale(c.chiave.slice(4), { importo });
      return;
    }
    setStato(c.chiave, { i: Math.abs(importo - c.importoOrigine) < 0.005 ? undefined : importo });
  };
  const annota = (c: Cella, nota: string) => {
    if (c.tipo === "manuale" || c.tipo === "amex") {
      aggiornaManuale(kRiga(c).slice(4), { nota: nota || undefined });
      return;
    }
    setStato(kRiga(c), { n: nota });
  };
  const togli = (c: Cella) => {
    if (c.tipo === "manuale" || c.tipo === "amex") eliminaManuale(kRiga(c).slice(4));
    else setStato(kRiga(c), { x: true });
  };
  // SCADENZE FISCALI UNA PER UNA (1.129.0, Simone 11/12/2026: "rendimele anche
  // separabili manualmente"). Standby o Standby 2 scrive la colonna sulla
  // chiave della singola scadenza: da li' in poi sta su una riga a parte.
  // "Con le altre" cancella tutto quello che c'e' su quella chiave (colonna,
  // nota, importo) e la scadenza torna nella riga del gruppo. Un salvataggio
  // solo anche per piu' scadenze insieme.
  const spostaScadenzeFiscali = (chiavi: string[], dove: "" | "standby" | "standby2") => {
    if (!db) return;
    const stati = { ...db.stati };
    for (const k of chiavi) {
      if (!k.startsWith("fiscv|")) continue;
      if (dove) stati[k] = { ...(stati[k] ?? {}), b: dove };
      else delete stati[k];
    }
    void salva({ ...db, stati });
  };
  // Priorità della nota (agenda) e data attesa (calendario entrate).
  const setPriorita = (c: Cella, p: PrioritaCassa | undefined) => {
    if (c.tipo === "manuale" || c.tipo === "amex") aggiornaManuale(kRiga(c).slice(4), { p });
    else setStato(kRiga(c), { p });
  };
  const setData = (c: Cella, d: string) => {
    if (c.tipo === "manuale" || c.tipo === "amex")
      aggiornaManuale(c.chiave.slice(4), { data: d || c.data });
    else setStato(c.chiave, { d: d || undefined });
  };
  // Entrata attesa in standby / di nuovo tra le entranti (flag `s`, vale
  // anche per le righe manuali: lo stato è per chiave).
  const parcheggia = (c: Cella, on: boolean) => {
    // Una riga nata dalla scelta fattura per fattura si sposta spostando le
    // sue fatture: nello Standby 2, oppure di nuovo tra le entranti.
    if (c.sceltaFattura && c.fatture?.length) scegliFatture(c.fatture, on ? "standby2" : "");
    else setStato(c.chiave, { s: on || undefined });
  };
  // STANDBY FATTURA PER FATTURA (1.122.0, Simone 19/11/2026: "devo poter
  // selezionare per cliente quali fatture mettere in stand by e quali lasciare
  // come entranti … solo alcune fatture per cliente"). La scelta sta negli
  // stati, una chiave per fattura. Se una delle fatture toccate sta su una
  // riga messa in standby TUTTA INSIEME (il ⏸ della riga, o quello ereditato
  // dal cliente), quello standby si scioglie nelle singole fatture: quelle non
  // toccate restano nello Standby 2, una per una, e nel foglio non cambia nulla.
  const scegliFatture = (file: readonly string[], dove: SceltaFattura | "") => {
    if (!db || !file.length) return;
    const stati = { ...db.stati };
    const imposta = (f: string, v: SceltaFattura | "") => {
      const k = chiaveSceltaFattura(f);
      const resto = { ...(stati[k] ?? {}) };
      delete resto.b;
      if (v) resto.b = v;
      if (Object.keys(resto).length) stati[k] = resto;
      else delete stati[k];
    };
    const togliStandbyRiga = (k: string) => {
      const resto = { ...(stati[k] ?? {}) };
      delete resto.s;
      if (Object.keys(resto).length) stati[k] = resto;
      else delete stati[k];
    };
    const scelte = new Set(file);
    const mese = oggi.slice(0, 7);
    const attese = (esito?.righe ?? []).filter(
      (r) => r.tipo === "attiva" && r.fatture?.length && !r.sceltaFattura && !r.accordo,
    );
    for (const r of attese) {
      if (!r.parcheggiata || r.daAccordo) continue;
      if (!r.fatture!.some((f) => scelte.has(f))) continue;
      if (stati[r.chiave]?.s) {
        togliStandbyRiga(r.chiave);
        for (const f of r.fatture!) if (!scelte.has(f)) imposta(f, "standby2");
        continue;
      }
      // Standby ereditato dalla chiave del cliente: vale per tutte le sue righe.
      const kCliente = r.chiaveControparte ? `attc|${mese}|${r.chiaveControparte}` : "";
      if (!kCliente || !stati[kCliente]?.s) continue;
      togliStandbyRiga(kCliente);
      for (const altra of attese) {
        if (altra.chiaveControparte !== r.chiaveControparte || stati[altra.chiave]) continue;
        for (const f of altra.fatture!) if (!scelte.has(f)) imposta(f, "standby2");
      }
    }
    for (const f of file) imposta(f, dove);
    void salva({ ...db, stati });
  };
  // Accordo sugli entranti (Simone 12/11/2026): quanto entra di quel cliente;
  // null = nessun accordo (entra tutto), 0 = non entra nulla (tutto in standby).
  const setAccordo = (c: Cella, importo: number | null) => {
    if (!db || !c.chiaveControparte) return;
    const accordi = { ...(db.accordi ?? {}) };
    // Il giorno in cui l'accordo viene scritto (1.121.0): gli accrediti di
    // quella società arrivati in banca da oggi in poi lo scalano. Riscriverlo
    // lo fa ripartire da oggi.
    const accordiDal = { ...(db.accordiDal ?? {}) };
    if (importo == null) {
      delete accordi[c.chiaveControparte];
      delete accordiDal[c.chiaveControparte];
    } else {
      accordi[c.chiaveControparte] = Math.round(Math.abs(importo) * 100) / 100;
      accordiDal[c.chiaveControparte] = oggi;
    }
    void salva({
      ...db,
      accordi: Object.keys(accordi).length ? accordi : undefined,
      accordiDal: Object.keys(accordiDal).length ? accordiDal : undefined,
    });
  };
  // Toglie un accordo dal riquadro "Accordi e compensazioni": serve per quelli
  // rimasti senza fatture attese, che nel foglio non hanno più una casella.
  const togliAccordo = (chiaveControparte: string) => {
    if (!db?.accordi || !(chiaveControparte in db.accordi)) return;
    const accordi = { ...db.accordi };
    delete accordi[chiaveControparte];
    const accordiDal = { ...(db.accordiDal ?? {}) };
    delete accordiDal[chiaveControparte];
    void salva({
      ...db,
      accordi: Object.keys(accordi).length ? accordi : undefined,
      accordiDal: Object.keys(accordiDal).length ? accordiDal : undefined,
    });
  };
  // Acconti già incassati sugli entranti del mese (colonna Reale).
  const setAcconti = (importo: number) => {
    if (!db) return;
    const acconti = { ...(db.acconti ?? {}) };
    const mese = oggi.slice(0, 7);
    if (importo > 0.005) acconti[mese] = Math.round(importo * 100) / 100;
    else delete acconti[mese];
    void salva({ ...db, acconti });
  };
  // Rinomina una riga scritta a mano (clic sul nome): "stipendi iMile" →
  // "Acconto per DR Logistics (Aldo)", Simone 02/11/2026.
  const rinomina = (c: Cella, nome: string) => {
    if ((c.tipo === "manuale" || c.tipo === "amex") && nome.trim())
      aggiornaManuale(kRiga(c).slice(4), { descrizione: nome.trim() });
  };
  const aggiungiVoce = (testo: string, p: PrioritaCassa, scad?: string) => {
    if (!db) return;
    const v: VoceAgenda = {
      id: `A${Date.now().toString(36)}`,
      testo,
      p,
      scad: scad || undefined,
      creata: new Date().toISOString(),
    };
    void salva({ ...db, agenda: [...(db.agenda ?? []), v] });
  };
  const toggleVoce = (id: string) => {
    if (!db) return;
    void salva({
      ...db,
      agenda: (db.agenda ?? []).map((v) => (v.id === id ? { ...v, fatta: !v.fatta } : v)),
    });
  };
  const eliminaVoce = (id: string) => {
    if (!db) return;
    void salva({ ...db, agenda: (db.agenda ?? []).filter((v) => v.id !== id) });
  };

  if (!db || !esito) {
    return (
      <div className="space-y-4">
        {avviso}
        {dbErr ? (
          <div
            role="alert"
            className="rounded-xl border-2 border-rose-400 bg-rose-50 px-4 py-3 text-rose-900 shadow-sm dark:border-rose-700 dark:bg-rose-950/50 dark:text-rose-100"
          >
            <div className="text-sm font-bold uppercase tracking-wide">
              {t("cpr.errLetturaTitolo")}
            </div>
            <p className="mt-1.5 text-[13px]">{t("cpr.errLetturaTesto")}</p>
            <p className="mt-1 text-[11px] opacity-70">{dbErr}</p>
            <button
              type="button"
              onClick={caricaDb}
              className="mt-2 rounded-lg border border-rose-500 bg-white px-3 py-1 text-[13px] font-semibold text-rose-800 hover:bg-rose-100 dark:bg-rose-900 dark:text-rose-50"
            >
              {t("fc.riprova")}
            </button>
          </div>
        ) : (
          <div className="flex items-center gap-2 text-sm text-muted-foreground">
            <Loader2 className="h-4 w-4 animate-spin" /> {t("common.loading")}
          </div>
        )}
      </div>
    );
  }

  const foto = fotoId ? (db.fotografie.find((f) => f.id === fotoId) ?? null) : null;
  // Tutte le voci del foglio; i filtri (solo vista) restringono quelle
  // mostrate, le uscite prima del raggruppamento per tipologia/cliente.
  const entrateTutte = foto
    ? foto.righe.filter((r) => r.e).map(daFoto)
    : // Le fatture future (dopo il periodo) stanno nel foglio, in fondo alle
      // entrate, ma fuori dal conto: arrivano a parte da `esito.future`.
      [...esito.righe.filter((r) => r.entrata), ...esito.future].map(daRiga);
  const usciteTutte = foto
    ? foto.righe.filter((r) => !r.e).map(daFoto)
    : esito.righe.filter((r) => !r.entrata).map(daRiga);
  const entrate = filtraEntrate(entrateTutte, filtri);
  const usciteFiltrate = filtraUscite(usciteTutte, filtri);
  const uscite = raggruppaUscite(usciteFiltrate, raggruppa, t);
  const totali = foto ? foto.totali : esito.totali;
  const limiteVista = foto ? foto.limite : limite;
  const saldoVista = foto ? foto.saldo : saldo;
  const dataVista = foto ? foto.data : oggi;
  const calendario = foto ? [] : calendarioEntrate(esito.righe);
  // Il conto delle società con un accordo o una compensazione (non nelle
  // fotografie: lì ci sono solo le righe salvate).
  const posizioni = foto ? [] : esito.posizioni;
  const posizioniPerChiave = new Map(posizioni.map((p) => [p.chiave, p]));
  // Dove sta ogni fattura attesa nel foglio (per la scheda del cliente): lo
  // standby scelto fattura per fattura, o lo Standby 2 di tutta la riga.
  const doveFatture = new Map<string, SceltaFattura>();
  // Le fatture che stanno nello Standby perché la società ha un acconto (sono
  // il resto che l'acconto non copre): la scheda lo deve dire, altrimenti
  // sembrano "entranti" che non si spostano (Simone 19/11/2026).
  const fatturePerAcconto = new Set<string>();
  if (!foto)
    for (const r of esito.righe) {
      if (r.tipo !== "attiva" || !r.fatture || !r.parcheggiata) continue;
      if (!r.sceltaFattura && r.daAccordo) {
        for (const f of r.fatture) fatturePerAcconto.add(f);
        continue;
      }
      for (const f of r.fatture) doveFatture.set(f, r.sceltaFattura ?? "standby2");
    }
  // La chiave con cui la Cassa tiene l'acconto del cliente aperto nella scheda.
  const kClienteAperto = clienteAperto
    ? esito.righe.find((r) => r.controparte === clienteAperto && r.chiaveControparte)
        ?.chiaveControparte
    : undefined;
  const agenda = foto ? [] : agendaCassa(esito.righe, db.agenda ?? []);

  const righeCsv = () => {
    const out: (string | number)[][] = [];
    const num = (v: number | undefined) => (v ?? 0).toFixed(2).replace(".", ",");
    // L'export è sempre il foglio INTERO, con tutti i blocchi aperti: filtri
    // e blocchi richiusi sono solo vista.
    const sl = slotsEntrate(entrateTutte, t, new Set(["*"]), undefined, false, limiteVista);
    const su = slotsUscite(
      raggruppaUscite(usciteTutte, raggruppa, t),
      t,
      limiteVista,
      undefined,
      undefined,
      ordineUscite,
    );
    const n = Math.max(sl.length, su.length);
    for (let i = 0; i < n; i++) {
      const s = sl[i];
      const e = s?.kind === "riga" ? s.c : undefined;
      const x = su[i];
      const u = x?.kind === "riga" ? x.c : undefined;
      const colonna = (col: SecchioCassa) =>
        x?.kind === "totali"
          ? num(x.valori[col])
          : x?.kind === "head"
            ? x.col === col
              ? num(x.value)
              : ""
            : u && importoIn(u, col) != null
              ? num(importoIn(u, col))
              : "";
      // I "padri" (cliente con più fatture) non si esportano: escono le
      // singole fatture, così i conti non raddoppiano.
      if (s?.kind === "padre" && !x) continue;
      out.push([
        s?.kind === "head" ? num(s.value) : e ? num(e.importo) : "",
        s?.kind === "head"
          ? `${s.label.toUpperCase()} (${s.n})`
          : e
            ? `${e.nome}${e.attesa ? ` (${t("cpr.attesa")} ${ddmmyy(e.data)})` : ""}`
            : "",
        colonna("ora"),
        colonna("prossimi"),
        colonna("standby"),
        colonna("standby2"),
        x?.kind === "totali"
          ? `${t("cpr.colUscite").toUpperCase()} (${x.n})`
          : x?.kind === "head"
            ? `${x.label.toUpperCase()} (${x.n})`
            : u
              ? u.nome
              : "",
        u
          ? [
              u.dettaglio === "CDC" ? "CDC" : "",
              u.priorita ? `[${u.priorita.toUpperCase()}]` : "",
              u.nota,
            ]
              .filter(Boolean)
              .join(" ")
          : "",
      ]);
    }
    // Il conto in fila, come nella banda in alto.
    const breve = etichettaProssimiBreve(limiteVista);
    const riga = (etichetta: string, v: number | undefined) =>
      out.push(["", "", "", "", "", "", etichetta, num(v)]);
    out.push(["", "", "", "", "", "", "", ""]);
    riga(t("cpr.saldoBanca"), saldoVista);
    riga(`- ${t("cpr.vUsciteOra")}`, totali.usciteOra);
    riga(`= ${t("cpr.rDopoOra")}`, totali.saldoDopoOra);
    riga(`- ${t("cpr.colUscite")} ${breve}`, totali.usciteProssimi);
    riga(`= ${t("cpr.rDopoProssimi")} ${breve}`, totali.saldoDopoProssimi);
    riga(
      `+ ${t("cpr.entranti")} (${t("cpr.acconti")} ${num(totali.acconti)})`,
      totali.entrantiNette,
    );
    riga(`  ${t("cpr.diCuiPeriodo")} ${breve}`, totali.entratePeriodo);
    riga(`= ${t("cpr.colReale")}`, totali.reale);
    riga(`- ${t("cpr.vStandbyUscite")}`, totali.usciteStandby);
    riga(`= ${t("cpr.rCassa")}`, totali.cassaConStandby);
    riga(`${t("cpr.rFuori")}: ${t("cpr.vStandbyEntrate")}`, totali.entrateFuture);
    riga(`${t("cpr.rFuori")}: ${t("cpr.vStandby2Entrate")}`, totali.entrateParcheggiate);
    riga(`${t("cpr.rFuori")}: ${t("cpr.fattureFuture")}`, totali.entrateOltre);
    riga(`${t("cpr.rFuori")}: ${t("cpr.vStandby2Uscite")}`, totali.usciteStandby2);
    return out;
  };

  const saldoTesto =
    saldoIn ??
    (saldoBanca ? fmt(saldoBanca.saldo) : db.saldoManuale ? fmt(db.saldoManuale.importo) : "");
  const saldoNota = saldoBanca
    ? `${t("cpr.saldoDaBanca")} ${saldoBanca.al ? fmtData(saldoBanca.al) : ""}`
    : saldoErr && db.saldoManuale
      ? `${t("cpr.saldoScritto")} ${fmtData(db.saldoManuale.data)}`
      : saldoErr
        ? t("cpr.saldoNonDisponibile")
        : "";

  // Vista TV: tutto disegnato a LARGHEZZA_TV e poi portato alla larghezza
  // dello schermo (più grande su una TV grande, più piccolo se serve).
  const zoomTv = tv && finestra.w > 0 ? Math.round((finestra.w / LARGHEZZA_TV) * 1000) / 1000 : 1;
  const soloLettura = Boolean(foto) || (tv && !tvModifica);
  // Le scadenze nella finestra del Fiscale: tutta la famiglia (Fiscale / IVA /
  // Banca) della stessa colonna automatica, quelle ancora nella riga del
  // gruppo e quelle su una riga a parte. In una fotografia, o se la riga non
  // c'e' piu', solo quelle della riga cliccata.
  const righeFiscaliAperte =
    fiscaleAperto?.auto && !foto
      ? [...esito.righe, ...esito.oltre].filter(
          (r) =>
            r.tipo === "fiscale" &&
            !r.entrata &&
            r.tipologia === fiscaleAperto.c.tipologia &&
            r.secchioAuto === fiscaleAperto.auto,
        )
      : [];
  const scadenzeFiscaliAperte: ScadenzaFiscaleVista[] = !fiscaleAperto
    ? []
    : righeFiscaliAperte.length
      ? righeFiscaliAperte.flatMap((r) =>
          (r.voci ?? []).map((v) => ({
            ...v,
            dove: !r.chiave.startsWith("fiscv|")
              ? ("" as const)
              : r.secchio === "standby" || r.secchio === "standby2"
                ? r.secchio
                : ("sola" as const),
          })),
        )
      : (fiscaleAperto.c.voci ?? []).map((v) => ({ ...v, dove: "" as const }));
  // La riga del gruppo con l'importo scritto a mano: la finestra lo dice.
  const gruppoFiscaleAperto = righeFiscaliAperte.find((r) => r.chiave.startsWith("fiscg|"));
  const fiscaleCorretta = gruppoFiscaleAperto
    ? { importo: gruppoFiscaleAperto.importo, origine: gruppoFiscaleAperto.importoOrigine }
    : fiscaleAperto && !righeFiscaliAperte.length
      ? { importo: fiscaleAperto.c.importo, origine: fiscaleAperto.c.importoOrigine }
      : undefined;

  return (
    <div
      className={tv ? "fixed inset-0 z-40 space-y-4 overflow-auto bg-background p-4" : "space-y-4"}
      style={tv && zoomTv !== 1 ? { zoom: zoomTv } : undefined}
    >
      {/* Dati non caricati: l'avviso sta QUI dentro, così si vede anche
          nella vista TV, che copre il resto della pagina. */}
      {avviso}
      {/* Banda in alto: saldo grande, i tre numeri del foglio, data e limite */}
      <div className="rounded-2xl border border-border bg-card px-5 py-4 shadow-[var(--shadow-card)]">
        <div className="flex flex-wrap items-end gap-x-8 gap-y-4">
          <div>
            <div className="text-[11px] uppercase tracking-wider text-muted-foreground">
              {t("cpr.saldoBanca")}
              {foto && <span className="ml-1 normal-case">· {fmtData(foto.data)}</span>}
            </div>
            {foto ? (
              <div className="mt-0.5 text-3xl font-bold tabular-nums text-foreground">
                {fmt(foto.saldo)} €
              </div>
            ) : (
              <div className="mt-0.5 flex items-baseline gap-1">
                <input
                  value={saldoTesto}
                  onChange={(e) => setSaldoIn(e.target.value)}
                  onBlur={salvaSaldoManuale}
                  placeholder="0,00"
                  title={t("cpr.saldoBanca")}
                  className="w-52 border-b-2 border-dotted border-border bg-transparent text-right text-3xl font-bold tabular-nums text-foreground focus:border-primary focus:outline-none"
                />
                <span className="text-xl font-semibold text-muted-foreground">€</span>
              </div>
            )}
            <div
              className={`mt-1 text-[11px] ${saldoErr && !saldoBanca && !foto ? "font-semibold text-rose-600 dark:text-rose-400" : "text-muted-foreground"}`}
            >
              {saldoNota}
              {saldoErr && !saldoBanca && !foto && (
                <button
                  type="button"
                  onClick={caricaSaldo}
                  className="ml-2 underline underline-offset-2 hover:opacity-80"
                >
                  {t("fc.riprova")}
                </button>
              )}
            </div>
          </div>
          <RiepilogoCassa
            t={t}
            totali={totali}
            limite={limiteVista}
            readOnly={soloLettura}
            onAcconti={setAcconti}
          />
          <div className="ml-auto flex flex-wrap items-center gap-x-4 gap-y-2 text-[13px]">
            <label className="flex items-center gap-2 text-muted-foreground">
              {t("cpr.situazioneAl")}
              <input
                type="date"
                value={oggi}
                onChange={(e) => {
                  const v = e.target.value || oggiISO();
                  setOggi(v);
                  setLimite(limiteDefault(v, db.giornoLimite));
                }}
                className={inputCls}
              />
            </label>
            <label className="flex items-center gap-2 text-muted-foreground">
              {t("cpr.prossimiFinoAl")}
              <input
                type="date"
                value={limite}
                onChange={(e) => cambiaLimite(e.target.value)}
                className={inputCls}
              />
            </label>
            {/* Uscite per fornitore / tipologia / cliente (Simone 02/11/2026) */}
            <span className="flex items-center gap-2 text-muted-foreground">
              {t("cpr.raggruppa")}
              <span
                className="flex overflow-hidden rounded-lg border border-border text-[12px]"
                title={t("cpr.raggruppateTip")}
              >
                {(["fornitore", "tipologia", "cliente"] as const).map((v) => (
                  <button
                    key={v}
                    type="button"
                    onClick={() => setRaggruppa(v)}
                    className={`px-2.5 py-1 ${raggruppa === v ? "bg-primary text-primary-foreground" : "hover:bg-muted"}`}
                  >
                    {t(
                      v === "fornitore"
                        ? "cpr.perFornitore"
                        : v === "tipologia"
                          ? "cpr.perTipologia"
                          : "cpr.perCliente",
                    )}
                  </button>
                ))}
              </span>
            </span>
            {/* Ordine delle uscite: come il foglio (per scadenza) o per colonna */}
            <span className="flex items-center gap-2 text-muted-foreground">
              {t("cpr.ordine")}
              <span
                className="flex overflow-hidden rounded-lg border border-border text-[12px]"
                title={t("cpr.ordineTip")}
              >
                {(["foglio", "colonne"] as const).map((v) => (
                  <button
                    key={v}
                    type="button"
                    onClick={() => setOrdineUscite(v)}
                    className={`px-2.5 py-1 ${ordineUscite === v ? "bg-primary text-primary-foreground" : "hover:bg-muted"}`}
                  >
                    {t(v === "foglio" ? "cpr.ordineFoglio" : "cpr.ordineColonne")}
                  </button>
                ))}
              </span>
            </span>
            {/* Entrate per società / per gruppo di controparti (Simone 10/11/2026) */}
            {gruppi && gruppi.length > 0 && (
              <span className="flex items-center gap-2 text-muted-foreground">
                {t("cpr.entratePer")}
                <span
                  className="flex overflow-hidden rounded-lg border border-border text-[12px]"
                  title={t("cpr.perGruppoTip")}
                >
                  {([false, true] as const).map((v) => (
                    <button
                      key={String(v)}
                      type="button"
                      onClick={() => unisci(v)}
                      className={`px-2.5 py-1 ${Boolean(db?.unisciClienti) === v ? "bg-primary text-primary-foreground" : "hover:bg-muted"}`}
                    >
                      {t(v ? "cpr.perGruppo" : "cpr.perSocieta")}
                    </button>
                  ))}
                </span>
              </span>
            )}
            {salvando && <Loader2 className="h-4 w-4 animate-spin text-muted-foreground" />}
            <button
              type="button"
              onClick={salvaFotografia}
              className="inline-flex items-center gap-1 rounded-lg border border-primary bg-primary px-3 py-1.5 text-primary-foreground shadow-sm hover:opacity-90"
            >
              <Camera className="h-4 w-4" /> {t("cpr.salvaFoto")}
            </button>
            {tv ? (
              <>
                <label
                  className="flex cursor-pointer items-center gap-1.5 text-muted-foreground"
                  title={t("cpr.tvModificaTip")}
                >
                  <input
                    type="checkbox"
                    checked={tvModifica}
                    onChange={(e) => setTvModifica(e.target.checked)}
                  />
                  {t("cpr.tvModifica")}
                </label>
                <button
                  type="button"
                  onClick={esciTv}
                  className="inline-flex items-center gap-2 rounded-lg border border-primary bg-primary px-3 py-1.5 text-sm text-primary-foreground shadow-sm hover:opacity-90"
                >
                  <Minimize2 className="h-4 w-4" /> {t("cpr.tvEsci")}
                </button>
              </>
            ) : (
              <button
                type="button"
                onClick={entraTv}
                title={t("cpr.tvEntraTip")}
                className="inline-flex items-center gap-2 rounded-lg border border-border bg-background px-3 py-1.5 text-sm text-foreground transition-colors hover:bg-secondary"
              >
                <Tv className="h-4 w-4" /> {t("cpr.tvEntra")}
              </button>
            )}
            <MenuVoci
              t={t}
              entrate={entrate}
              uscite={usciteFiltrate}
              limite={limiteVista}
              data={dataVista}
              filtrate={filtroEntrateAttivo(filtri) || filtroUsciteAttivo(filtri)}
            />
            <EsportaStampa
              nomeFile={`cassa-proprieta-${dataVista}`}
              testata={[
                t("cpr.colEntrate"),
                t("cpr.colNote"),
                t("cpr.colUscite"),
                etichettaProssimi(limiteVista),
                t("cpr.colStandby"),
                t("cpr.colStandby2"),
                t("cpr.colNote"),
                t("cpr.colNote2"),
              ]}
              righe={righeCsv}
            />
          </div>
          <FuoriConti t={t} totali={totali} />
        </div>
      </div>

      {/* Il foglio */}
      <div className="overflow-hidden rounded-2xl border border-border bg-card shadow-[var(--shadow-card)]">
        <Foglio
          t={t}
          entrate={entrate}
          uscite={uscite}
          entrateTutte={entrateTutte}
          usciteTutte={usciteTutte}
          filtri={filtri}
          onFiltri={setFiltri}
          ordineUscite={ordineUscite}
          altezzaMax={
            tv && finestra.h > 0
              ? Math.max(320, Math.round((finestra.h / zoomTv) * 0.88))
              : undefined
          }
          limite={limiteVista}
          readOnly={soloLettura}
          onSposta={spostaConAnnulla}
          onDividi={dividi}
          onImporto={correggi}
          onNota={annota}
          onTogli={togli}
          onAggiungi={aggiungiManuale}
          onPriorita={setPriorita}
          onData={setData}
          onParcheggia={parcheggia}
          onAccordo={setAccordo}
          accordi={foto ? undefined : db.accordi}
          posizioni={posizioniPerChiave}
          onRinomina={rinomina}
          onApriFornitore={onApriFornitore}
          onApriCliente={setClienteAperto}
          onApriGruppo={setGruppoAperto}
          onApriFiscale={(c) =>
            setFiscaleAperto({
              c,
              auto: foto
                ? undefined
                : [...esito.righe, ...esito.oltre].find((r) => r.chiave === kRiga(c))?.secchioAuto,
            })
          }
          oggi={oggi}
        />
        {clienteAperto && (
          <SchedaClienteCassa
            nome={clienteAperto}
            nomi={esito?.righe.find((r) => r.controparte === clienteAperto)?.membriClienti}
            attive={attive}
            oggi={oggi}
            limite={limiteVista}
            // Dove sta ogni fattura: come la mostra il foglio (lo standby della
            // riga compreso), altrimenti la scelta salvata.
            dove={
              foto || !db
                ? undefined
                : (file) => doveFatture.get(file) ?? sceltaFatturaDi(db.stati, file) ?? ""
            }
            onScelta={soloLettura ? undefined : scegliFatture}
            accordo={
              kClienteAperto && db?.accordi && kClienteAperto in db.accordi
                ? db.accordi[kClienteAperto]
                : undefined
            }
            perAcconto={foto ? undefined : (file) => fatturePerAcconto.has(file)}
            onTogliAcconto={
              soloLettura || !kClienteAperto ? undefined : () => togliAccordo(kClienteAperto)
            }
            onChiudi={() => setClienteAperto(null)}
          />
        )}
        {gruppoAperto && (
          <SchedaGruppoCassa
            gruppo={gruppoAperto}
            onApriFornitore={onApriFornitore}
            onChiudi={() => setGruppoAperto(null)}
          />
        )}
        {fiscaleAperto && (
          <SchedaFiscaleCassa
            nome={fiscaleAperto.c.tipologia || fiscaleAperto.c.nome}
            voci={scadenzeFiscaliAperte}
            corretta={fiscaleCorretta}
            fonte={fiscaleFonte}
            onSposta={soloLettura || !fiscaleAperto.auto ? undefined : spostaScadenzeFiscali}
            onChiudi={() => setFiscaleAperto(null)}
          />
        )}
        {/* Già pagate in banca ma ancora aperte su Aruba: fuori dalle uscite
            (il saldo è già sceso), in attesa che Aruba le chiuda. La × dice
            "non era quel pagamento" e rimette la fattura tra le uscite. */}
        {!foto && esito.pagateInBanca.length > 0 && (
          <div className="border-t border-border px-3 py-1.5 text-[11px] text-muted-foreground">
            <span className="mr-1 font-bold text-emerald-700 dark:text-emerald-400">✓</span>
            {t("cpr.pagateBanca")}{" "}
            <span className="font-semibold text-foreground">
              {esito.pagateInBanca.length} · {fmt(totali.usciteGiaPagate ?? 0)} €
            </span>{" "}
            (
            {esito.pagateInBanca.slice(0, 10).map((r, i) => (
              <span key={r.nomeFile} className="whitespace-nowrap">
                {i > 0 && ", "}
                {r.fornitore} {r.numero}{" "}
                <span className="tabular-nums">
                  {fmt(r.importo)} · {ddmm(r.data)}
                </span>
                {!soloLettura && (
                  <button
                    type="button"
                    onClick={() => setStato(`pagb|${r.nomeFile}`, { x: true })}
                    title={t("cpr.pagateBancaNoTip")}
                    className="ml-0.5 rounded px-1 text-muted-foreground hover:bg-muted hover:text-rose-600"
                  >
                    ×
                  </button>
                )}
              </span>
            ))}
            {esito.pagateInBanca.length > 10 ? ", …" : ""}) · {t("cpr.pagateBancaNota")}
          </div>
        )}
        {/* Già incassate in banca ma non ancora registrate su Aruba (1.121.0):
            l'accredito è nel saldo, quindi si scala dalle fatture attese di
            quel cliente. La × dice "non era un incasso di queste fatture" e le
            rimette tra le entrate attese. */}
        {!foto && esito.incassateInBanca.length > 0 && (
          <div className="border-t border-border px-3 py-1.5 text-[11px] text-muted-foreground">
            <span className="mr-1 font-bold text-emerald-700 dark:text-emerald-400">✓</span>
            {t("cpr.incBanca")}{" "}
            <span className="font-semibold text-foreground">
              {esito.incassateInBanca.length} · {fmt(totali.entrateInBanca ?? 0)} €
            </span>{" "}
            (
            {esito.incassateInBanca.slice(0, 12).map((r, i) => (
              <span
                key={r.chiave}
                className="whitespace-nowrap"
                title={`${t(CRITERIO_INCASSO[r.criterio])} · ${r.descrizione}`}
              >
                {i > 0 && ", "}
                <span className="text-foreground">{r.cliente}</span>{" "}
                <span className="tabular-nums">
                  {fmt(r.scalato)} · {ddmm(r.data)}
                </span>{" "}
                {r.fatture
                  .slice(0, 4)
                  .map((f) => f.numero.replace(/^FPR\s+/i, ""))
                  .join(" + ")}
                {r.fatture.length > 4 ? " + …" : ""}
                {!soloLettura && (
                  <button
                    type="button"
                    onClick={() => setStato(`incb|${r.chiave}`, { x: true })}
                    title={t("cpr.incBancaNoTip")}
                    className="ml-0.5 rounded px-1 text-muted-foreground hover:bg-muted hover:text-rose-600"
                  >
                    ×
                  </button>
                )}
              </span>
            ))}
            {esito.incassateInBanca.length > 12 ? ", …" : ""}) · {t("cpr.incBancaNota")}
          </div>
        )}
        {/* Accordi e compensazioni (1.119.0): il conto società per società.
            Prende il posto della riga di testo sulle compensazioni. */}
        {posizioni.length > 0 && (
          <PannelloPosizioni
            posizioni={posizioni}
            readOnly={soloLettura}
            onEscludi={(chiave, escludi) => setStato(chiave, { x: escludi || undefined })}
            onTogliAccordo={togliAccordo}
            onApriCliente={setClienteAperto}
            onApriFornitore={onApriFornitore}
            t={t}
          />
        )}
        {/* RID/RiBa già scaduti: la banca li ha già presi, fuori dal foglio */}
        {!foto && esito.addebitate.length > 0 && (
          <div
            className="border-t border-border px-3 py-1.5 text-[11px] text-muted-foreground"
            title={esito.addebitate
              .map((r) => `${r.controparte} ${fmt(r.importo)} (${ddmm(r.scadenza)})`)
              .join(" · ")}
          >
            <Lock className="mr-1 inline h-3 w-3" />
            {t("cpr.addebitati")}{" "}
            <span className="font-semibold text-foreground">
              {esito.addebitate.length} · {fmt(totali.usciteAddebitate)} €
            </span>{" "}
            (
            {esito.addebitate.slice(0, 6).map((r, i) => (
              <span key={r.chiave}>
                {i > 0 && ", "}
                {r.tipo === "passiva" && onApriFornitore ? (
                  <button
                    type="button"
                    onClick={() => onApriFornitore(r.controparte)}
                    title={t("cpr.apriFornitore")}
                    className={LINK_CLS}
                  >
                    {r.controparte}
                  </button>
                ) : (
                  r.controparte
                )}
              </span>
            ))}
            {esito.addebitate.length > 6 ? ", …" : ""})
          </div>
        )}
        {/* Legenda: cosa è scritto a mano, cosa è stimato, cosa esce da solo */}
        <div className="flex flex-wrap items-center gap-x-4 gap-y-1 border-t border-border px-3 py-1.5 text-[11px] text-muted-foreground">
          <span className="inline-flex items-center gap-1">
            <span className={`rounded px-1 text-[9px] font-bold uppercase ${PILL_MAN}`}>
              {t("cpr.manuale")}
            </span>
            {t("cpr.legendaManuale")} · {t("cpr.rinomina")}
          </span>
          <span className="inline-flex items-center gap-1">
            <span className={`rounded px-1 text-[9px] font-bold uppercase ${PILL_COMP}`}>
              {t("cpr.compensazione")}
            </span>
            {t("cpr.legendaCompensazione")}
          </span>
          <span>{t("cpr.regolaFineMese")}</span>
          <span className="inline-flex items-center gap-1">
            <span className={`rounded px-1 text-[9px] font-bold uppercase ${PILL_STIMA}`}>
              {t("cpr.stima")}
            </span>
            {t("cpr.legendaStima")}
          </span>
          <span className="inline-flex items-center gap-1">
            <span
              className={`inline-flex items-center gap-0.5 rounded px-1 text-[9px] font-bold uppercase ${PILL_AUTO}`}
            >
              <Lock className="h-2.5 w-2.5" /> RID
            </span>
            {t("cpr.legendaAuto")}
          </span>
        </div>
        {/* Registro delle modifiche (1.131.0): chi ha cambiato cosa. */}
        {!foto && !tv && (
          <RegistroCassa
            voci={db.registro ?? []}
            ultimoIl={db.aggiornatoIl}
            ultimoDa={db.aggiornatoDa}
            colProssimi={etichettaProssimiBreve(limiteVista)}
            t={t}
          />
        )}
        {/* Linguette come i fogli di Excel */}
        <div className="flex flex-wrap items-center gap-1 border-t border-border bg-muted/50 px-3 pt-1.5 pb-2 text-[12px]">
          <button
            type="button"
            onClick={() => setFotoId(null)}
            className={`rounded-b-lg border border-t-0 px-3 py-1 ${!foto ? "border-primary/40 bg-card font-semibold text-primary shadow-sm" : "border-transparent text-muted-foreground hover:bg-card/70"}`}
          >
            {t("cpr.oggi")} · {ddmm(oggi)}
          </button>
          {db.fotografie.map((f) => (
            <span
              key={f.id}
              className={`group inline-flex items-center gap-1 rounded-b-lg border border-t-0 px-3 py-1 ${foto?.id === f.id ? "border-primary/40 bg-card font-semibold text-primary shadow-sm" : "border-transparent text-muted-foreground hover:bg-card/70"}`}
            >
              <button type="button" onClick={() => setFotoId(f.id)} title={f.nota ?? ""}>
                {ddmm(f.data)}
                {f.nota ? ` · ${f.nota.slice(0, 18)}` : ""}
              </button>
              <button
                type="button"
                onClick={() => eliminaFotografia(f.id)}
                className="opacity-0 group-hover:opacity-100 hover:text-status-absent"
                title={t("common.delete")}
              >
                <X className="h-3 w-3" />
              </button>
            </span>
          ))}
        </div>
      </div>

      {/* Calendario entrate e agenda (Simone 20/10/2026) */}
      {!foto && (
        <div className="grid gap-4 lg:grid-cols-2">
          <div className="rounded-2xl border border-border bg-card p-4 shadow-[var(--shadow-card)]">
            <div className="mb-2 flex items-center gap-2 text-[13px] font-semibold text-foreground">
              <CalendarDays className="h-4 w-4 text-emerald-600" /> {t("cpr.calendario")}
              <span className="ml-auto text-[12px] font-normal tabular-nums text-muted-foreground">
                {fmt(totali.entrateStandby)} €
              </span>
            </div>
            {calendario.length === 0 ? (
              <p className="text-[12px] text-muted-foreground">{t("cpr.calendarioVuoto")}</p>
            ) : (
              <table className="w-full border-collapse text-[13px]">
                <thead>
                  <tr className="text-[10.5px] uppercase tracking-wider text-muted-foreground">
                    <th className="py-1 pr-2 text-left font-semibold">{t("cpr.data")}</th>
                    <th className="py-1 pr-2 text-left font-semibold">{t("cpr.colNote")}</th>
                    <th className="py-1 pr-2 text-right font-semibold">{t("cpr.importo")}</th>
                    <th className="py-1 text-right font-semibold">{t("cpr.progressivo")}</th>
                  </tr>
                </thead>
                <tbody>
                  {calendario.map((v) => {
                    const c = entrate.find((x) => x.chiave === v.chiave);
                    return (
                      <tr
                        key={v.chiave}
                        className={`border-t border-border/50 ${v.data < oggi ? "text-rose-600 dark:text-rose-400" : "text-foreground"}`}
                      >
                        <td className="py-1 pr-2 whitespace-nowrap">
                          {c ? (
                            <DataAttesa c={c} readOnly={false} onData={setData} t={t} />
                          ) : (
                            ddmm(v.data)
                          )}
                        </td>
                        <td className="max-w-[220px] truncate py-1 pr-2">{v.nome}</td>
                        <td className="py-1 pr-2 text-right tabular-nums">{fmt(v.importo)}</td>
                        <td className="py-1 text-right tabular-nums text-muted-foreground">
                          {fmt(v.progressivo)}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            )}
          </div>
          <AgendaBox
            t={t}
            voci={agenda}
            onAggiungi={aggiungiVoce}
            onToggle={toggleVoce}
            onElimina={eliminaVoce}
            onTogliRiga={(chiave) => {
              const c = [...entrate, ...uscite].find((x) => x.chiave === chiave);
              if (c) setPriorita(c, undefined);
            }}
          />
        </div>
      )}

      {!foto && esito.oltre.length > 0 && (
        <div className="text-[12px] text-muted-foreground">
          <button
            type="button"
            onClick={() => setMostraOltre((v) => !v)}
            className="underline-offset-2 hover:underline"
          >
            {mostraOltre ? "▾" : "▸"} {t("cpr.oltreIl")} {ddmm(limite)}: {esito.oltre.length}{" "}
            {t("cpr.voci")} · {fmt(esito.totali.usciteOltre)}
          </button>
          {mostraOltre && (
            <table className="mt-1 border-collapse text-[12px]">
              <tbody>
                {esito.oltre.map((r) => (
                  <tr key={r.chiave} className="border-b border-border/40">
                    <td className="py-0.5 pr-3 whitespace-nowrap">{ddmm(r.scadenza)}</td>
                    <td className="py-0.5 pr-3 text-foreground">
                      {r.tipo === "passiva" && onApriFornitore ? (
                        <button
                          type="button"
                          onClick={() => onApriFornitore(r.controparte)}
                          title={t("cpr.apriFornitore")}
                          className={LINK_CLS}
                        >
                          {r.controparte}
                        </button>
                      ) : (
                        r.controparte
                      )}
                      {r.documenti > 1 && r.tipo !== "stipendi" && (
                        <span className="ml-1 text-muted-foreground">×{r.documenti}</span>
                      )}
                    </td>
                    <td className="py-0.5 pr-3 text-right tabular-nums text-foreground">
                      {fmt(r.importo)}
                    </td>
                    <td className="py-0.5 pr-2">
                      <button
                        type="button"
                        className="rounded border border-border px-1.5 hover:bg-muted"
                        onClick={() => setStato(r.chiave, { b: "prossimi" })}
                      >
                        {t("cpr.portaNeiProssimi")}
                      </button>
                    </td>
                    <td className="py-0.5">
                      <button
                        type="button"
                        className="rounded border border-border px-1.5 hover:bg-muted"
                        onClick={() => setStato(r.chiave, { b: "standby" })}
                      >
                        {t("cpr.parcheggia")}
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>
      )}
    </div>
  );
}

/** Un passo del conto: cosa si toglie o si aggiunge, e dove si arriva. */
function Passo({
  segno,
  voce,
  importo,
  tinta,
  titolo,
  valore,
  forte,
  children,
}: {
  segno: "−" | "+";
  voce: string;
  importo: number;
  tinta: string;
  titolo: string;
  valore: number;
  /** Risultato principale: verde se positivo. */
  forte?: boolean;
  /** Accanto alla prima riga (gli acconti, per gli entranti). */
  children?: ReactNode;
}) {
  const colore =
    valore < 0
      ? "text-rose-600 dark:text-rose-400"
      : forte
        ? "text-emerald-700 dark:text-emerald-400"
        : "text-primary";
  return (
    <div className="border-l-2 border-border pl-4">
      <div className="flex items-center gap-3 whitespace-nowrap">
        <span className={`text-[12px] tabular-nums ${tinta}`}>
          <b>{segno}</b> {voce} <b>{fmt(importo)}</b>
        </span>
        {children}
      </div>
      <div className="mt-1 max-w-[230px] text-[11px] uppercase tracking-wider text-muted-foreground">
        = {titolo}
      </div>
      <div className={`mt-0.5 whitespace-nowrap text-xl font-semibold tabular-nums ${colore}`}>
        {fmt(valore)} €
      </div>
    </div>
  );
}

/** Il conto della cassa letto in fila (Simone 11/11/2026: "rivalutiamo tutte
 *  le somme, la lettura deve essere più pulita"). Dal saldo in banca si
 *  tolgono le uscite imminenti, poi quelle dell'1-5 del mese dopo, si
 *  aggiungono gli entranti (meno gli acconti) e si arriva al Reale; tolto
 *  anche lo standby, alla Cassa. Sono gli stessi numeri e le stesse formule
 *  di prima (colonne Saldo e Reale, riga dei totali in fondo): ora stanno
 *  una volta sola, qui. */
export function RiepilogoCassa({
  t,
  totali,
  limite,
  readOnly,
  onAcconti,
}: {
  t: TFn;
  totali: TotaliCassa;
  limite: string;
  readOnly: boolean;
  onAcconti: (importo: number) => void;
}) {
  const breve = etichettaProssimiBreve(limite);
  // Le fotografie più vecchie non hanno tutti i totali: mancanti = zero.
  const n = (v: number | undefined) => v ?? 0;
  return (
    <>
      <Passo
        segno="−"
        voce={t("cpr.vUsciteOra")}
        importo={n(totali.usciteOra)}
        tinta={TINTA.ora.num}
        titolo={t("cpr.rDopoOra")}
        valore={n(totali.saldoDopoOra)}
      />
      <Passo
        segno="−"
        voce={`${t("cpr.colUscite")} ${breve}`}
        importo={n(totali.usciteProssimi)}
        tinta={TINTA.prossimi.num}
        titolo={`${t("cpr.rDopoProssimi")} ${breve}`}
        valore={n(totali.saldoDopoProssimi)}
      />
      <Passo
        segno="+"
        voce={t("cpr.entranti")}
        importo={n(totali.entrantiNette)}
        tinta={TINTA.entrate.num}
        titolo={t("cpr.colReale")}
        valore={n(totali.reale)}
        forte
      >
        <Acconti importo={n(totali.acconti)} readOnly={readOnly} onAcconti={onAcconti} t={t} />
        {/* La parte degli entranti che cade nel periodo delle uscite "1-N". */}
        {n(totali.entratePeriodo) > 0.005 && (
          <div className="mt-0.5 whitespace-nowrap text-[10.5px] text-muted-foreground">
            {t("cpr.diCuiPeriodo")} {breve}{" "}
            <b className="tabular-nums text-foreground">{fmt(n(totali.entratePeriodo))}</b>
          </div>
        )}
      </Passo>
      <Passo
        segno="−"
        voce={t("cpr.vStandbyUscite")}
        importo={n(totali.usciteStandby)}
        tinta={TINTA.standby.num}
        titolo={t("cpr.rCassa")}
        valore={n(totali.cassaConStandby)}
        forte
      />
      {/* Totale a parte, non sommato a niente (Simone 13/11/2026): lo
          Standby delle entrate, cioè quello che è in attesa di accordo per
          poterlo recuperare. Sta fuori dal conto, come lo Standby 2 (perse). */}
      {Math.abs(n(totali.entrateFuture)) > 0.005 && (
        <div className="rounded-lg border border-dashed border-slate-400 bg-slate-100/70 px-3 py-1.5 dark:border-slate-600 dark:bg-slate-800/50">
          <div className="max-w-[230px] text-[11px] uppercase tracking-wider text-slate-600 dark:text-slate-300">
            {t("cpr.eStandby")}
          </div>
          <div className="mt-0.5 whitespace-nowrap text-xl font-semibold tabular-nums text-slate-700 dark:text-slate-100">
            {fmt(n(totali.entrateFuture))} €
          </div>
          <div className="text-[10.5px] text-muted-foreground">{t("cpr.aParte")}</div>
        </div>
      )}
    </>
  );
}

/** Quello che NON entra nel conto, detto una volta sola sotto la banda. */
export function FuoriConti({ t, totali }: { t: TFn; totali: TotaliCassa }) {
  const voci: [string, number | undefined][] = [
    // Lo Standby delle entrate ha il suo totale a parte, nella banda.
    [t("cpr.vStandby2Entrate"), totali.entrateParcheggiate],
    [t("cpr.fattureFuture"), totali.entrateOltre],
    [t("cpr.vStandby2Uscite"), totali.usciteStandby2],
    [t("cpr.rGiaEntrate"), totali.entrateRicevute],
  ];
  const visibili = voci.filter(([, v]) => Math.abs(v ?? 0) > 0.005);
  if (!visibili.length) return null;
  return (
    <div className="basis-full text-[11.5px] text-muted-foreground">
      <span className="font-semibold uppercase tracking-wider">{t("cpr.rFuori")}</span>
      {visibili.map(([nome, v]) => (
        <span key={nome} className="ml-3 whitespace-nowrap">
          {nome} <b className="tabular-nums text-foreground">{fmt(v ?? 0)}</b>
        </span>
      ))}
    </div>
  );
}

/** Il "+" e il "−" che aprono e richiudono un blocco del foglio. */
function PiuMeno({ aperto, onClick, t }: { aperto: boolean; onClick: () => void; t: TFn }) {
  return (
    <button
      type="button"
      onClick={onClick}
      aria-expanded={aperto}
      title={t(aperto ? "cpr.bChiudi" : "cpr.bApri")}
      className="inline-flex h-[18px] w-[18px] shrink-0 items-center justify-center rounded border border-current bg-background/80 text-[13px] font-bold leading-none hover:bg-background"
    >
      {aperto ? "−" : "+"}
    </button>
  );
}

/** Tinta della testata di ogni blocco: entrate e uscite. */
const TESTA_ENTRATE: Record<BloccoEntrate, string> = {
  gia: "bg-emerald-200/70 text-emerald-900 dark:bg-emerald-900/50 dark:text-emerald-200",
  entranti: "bg-emerald-100/80 text-emerald-800 dark:bg-emerald-900/30 dark:text-emerald-300",
  periodo: "bg-amber-100/90 text-amber-800 dark:bg-amber-900/30 dark:text-amber-300",
  futuro: "bg-sky-100/90 text-sky-800 dark:bg-sky-900/30 dark:text-sky-300",
  standby: "bg-slate-200/80 text-slate-700 dark:bg-slate-700/60 dark:text-slate-200",
  standby2: "bg-slate-300/80 text-slate-800 dark:bg-slate-600/70 dark:text-slate-100",
};
const TESTA_USCITE: Record<SecchioCassa, string> = {
  ora: "bg-rose-100/90 text-rose-800 dark:bg-rose-900/40 dark:text-rose-200",
  prossimi: "bg-amber-100/90 text-amber-800 dark:bg-amber-900/30 dark:text-amber-300",
  standby: "bg-slate-200/80 text-slate-700 dark:bg-slate-700/60 dark:text-slate-200",
  standby2: "bg-slate-300/80 text-slate-800 dark:bg-slate-600/70 dark:text-slate-100",
};
/** Tutti i blocchi del foglio, per "chiudi tutti". */
const TUTTI_I_BLOCCHI = [
  "e:gia",
  "e:entranti",
  "e:periodo",
  "e:futuro",
  "e:standby",
  "e:standby2",
  "u:foglio",
  "u:ora",
  "u:prossimi",
  "u:standby",
  "u:standby2",
] as const;
/** Vista TV: larghezza a cui si disegna la cassa prima di portarla a
 *  quella dello schermo. */
const LARGHEZZA_TV = 1400;
/** Sotto questa scala il foglio non si rimpicciolisce più (non si
 *  leggerebbe): torna la barra di scorrimento. */
const ZOOM_MINIMO = 0.75;
/** Dove il browser ricorda i blocchi richiusi (preferenza di chi guarda). */
const CHIAVE_BLOCCHI = "dr.cassa.blocchiChiusi";
const CHIAVE_BLOCCHI_V = "dr.cassa.blocchiChiusi.v";

// --- il foglio ---------------------------------------------------------------
// Tinte delle colonne (chiare in body, piene in testa): entrate verde,
// uscite rosso, prossimi ambra, standby ardesia, note neutre.
const TINTA = {
  entrate: {
    testa: "bg-emerald-600 text-white",
    col: "bg-emerald-50/60 dark:bg-emerald-950/25",
    num: "text-emerald-800 dark:text-emerald-300",
  },
  ora: {
    testa: "bg-rose-600 text-white",
    col: "bg-rose-50/60 dark:bg-rose-950/25",
    num: "text-rose-700 dark:text-rose-300",
  },
  prossimi: {
    testa: "bg-amber-500 text-white",
    col: "bg-amber-50/70 dark:bg-amber-950/25",
    num: "text-amber-700 dark:text-amber-300",
  },
  standby: {
    testa: "bg-slate-500 text-white",
    col: "bg-slate-100/70 dark:bg-slate-800/40",
    num: "text-slate-600 dark:text-slate-300",
  },
  // Standby prolungato ("Standby 2"): più scuro, fuori dai conti.
  standby2: {
    testa: "bg-slate-700 text-white",
    col: "bg-slate-200/70 dark:bg-slate-800/70",
    num: "text-slate-700 dark:text-slate-200",
  },
  note: { testa: "bg-muted text-foreground", col: "", num: "" },
} as const;
/** Righe scritte a mano (non calcolate): tinta viola e pillola "manuale". */
const TINTA_MAN = "bg-violet-50/80 dark:bg-violet-950/30";
const PILL_MAN = "bg-violet-600 text-white";
const PILL_COMP = "bg-rose-600 text-white";
const PILL_DIV = "bg-sky-600 text-white";
const PILL_STIMA = "bg-amber-500 text-white";
const PILL_AUTO =
  "border border-rose-300 bg-rose-50 text-rose-700 dark:border-rose-700 dark:bg-rose-950/40 dark:text-rose-300";
const eManuale = (c: Cella) => c.tipo === "manuale" || c.tipo === "amex";
/** Tinta di una riga delle entrate: verde; ardesia per lo Standby (il resto
 *  degli accordi, lo incasseremo più avanti); ardesia più scura per lo
 *  Standby 2 (messe da parte a mano, non le incasseremo). */
const tintaEntrata = (e?: Cella) =>
  !e?.parcheggiata
    ? e?.oltrePeriodo
      ? "bg-sky-50/70 dark:bg-sky-950/25"
      : e?.nelPeriodo
        ? TINTA.prossimi.col
        : TINTA.entrate.col
    : e.daAccordo
      ? TINTA.standby.col
      : TINTA.standby2.col;
/** LA LINEA TRA ENTRATE E USCITE (Simone 19/11/2026: "fammi una bella linea
 *  tra entrate e uscite, deve essere evidente"). È una colonna sua, stretta e
 *  scura, presente in ogni riga del foglio e nelle intestazioni: così resta
 *  intera anche mentre si scorre (un bordo di tabella, con la testata fissa,
 *  si spezzerebbe). */
const LINEA_EU = "w-[7px] min-w-[7px] max-w-[7px] bg-slate-800 p-0 dark:bg-slate-300";

/** Riga dei totali nella testata fissa: il filo sotto è un'ombra interna,
 *  perché i bordi di una tabella non seguono la testata che resta ferma. */
const BORDO_TOTALI = "shadow-[inset_0_-2px_0_0_rgb(100_116_139/0.55)]";
const cel = "border-b border-r border-border/60 px-3 py-1.5 align-middle last:border-r-0";
const celN = `${cel} text-right tabular-nums whitespace-nowrap text-[13.5px]`;
const celH = "px-3 py-2 text-left text-[12px] font-semibold uppercase tracking-wide";

export function Foglio({
  t,
  entrate,
  uscite,
  entrateTutte,
  usciteTutte,
  filtri,
  onFiltri,
  ordineUscite = "foglio",
  limite,
  readOnly,
  altezzaMax,
  oggi,
  onSposta,
  onDividi,
  onImporto,
  onNota,
  onTogli,
  onAggiungi,
  onPriorita,
  onData,
  onParcheggia,
  onAccordo,
  accordi,
  posizioni,
  onRinomina,
  onApriFornitore,
  onApriCliente,
  onApriGruppo,
  onApriFiscale,
}: {
  t: TFn;
  /** Voci mostrate (già filtrate; le uscite anche raggruppate). */
  entrate: readonly Cella[];
  uscite: readonly Cella[];
  /** Tutte le voci, senza filtri né raggruppamento: per la barra dei filtri. */
  entrateTutte: readonly Cella[];
  usciteTutte: readonly Cella[];
  filtri: FiltriFoglio;
  onFiltri: (f: FiltriFoglio) => void;
  /** Uscite in una lista sola (ordine del foglio) o nei quattro blocchi. */
  ordineUscite?: OrdineUscite;
  limite: string;
  readOnly: boolean;
  /** Altezza massima della cornice in px (vista TV); senza, il 78% dello schermo. */
  altezzaMax?: number;
  oggi: string;
  onSposta: (c: Cella, col: SecchioCassa) => void;
  /** Divide la riga tra le colonne: quanto va in ognuna (la somma è il totale). */
  onDividi?: (c: Cella, quote: QuoteColonneCassa) => void;
  onImporto: (c: Cella, importo: number) => void;
  onNota: (c: Cella, nota: string) => void;
  onTogli: (c: Cella) => void;
  onAggiungi: (r: Omit<RigaManualeCassa, "id">) => void;
  onPriorita: (c: Cella, p: PrioritaCassa | undefined) => void;
  onData: (c: Cella, d: string) => void;
  /** Entrata attesa in standby (true) o di nuovo tra le entranti (false). */
  onParcheggia: (c: Cella, on: boolean) => void;
  /** Accordo sugli entranti: quanto entra di quel cliente (null = lo toglie). */
  onAccordo: (c: Cella, importo: number | null) => void;
  /** Gli accordi salvati, per controparte. */
  accordi?: Readonly<Record<string, number>>;
  /** Il conto delle società con accordo o compensazione, per controparte. */
  posizioni?: ReadonlyMap<string, PosizioneCassa>;
  /** Nuovo nome per una riga scritta a mano. */
  onRinomina: (c: Cella, nome: string) => void;
  onApriFornitore?: (nome: string) => void;
  /** Clic sul nome di un cliente: le sue fatture aperte. */
  onApriCliente: (nome: string) => void;
  /** Clic sul nome di un gruppo (uscite per tipologia/cliente): i fornitori dentro. */
  onApriGruppo: (c: Cella) => void;
  /** Clic su Fiscale/IVA/Banca: le scadenze dentro la riga. */
  onApriFiscale: (c: Cella) => void;
}) {
  const [nuova, setNuova] = useState<null | {
    entrata: boolean;
    descrizione: string;
    importo: string;
    data: string;
    secchio: SecchioCassa;
    amex: boolean;
    ricorrente: boolean;
  }>(null);
  // Clienti aperti col "+" (singole fatture visibili); non si salva.
  const [espansi, setEspansi] = useState<Set<string>>(new Set());
  const toggleCliente = (nome: string) =>
    setEspansi((prev) => {
      const next = new Set(prev);
      if (next.has(nome)) next.delete(nome);
      else next.add(nome);
      return next;
    });
  // Blocchi richiusi col "−" (Simone 11/11/2026): resta la testata col suo
  // totale. È una preferenza di chi guarda, la ricorda il browser.
  const [chiusi, setChiusi] = useState<Set<string>>(new Set());
  useEffect(() => {
    try {
      const v: unknown = JSON.parse(window.localStorage.getItem(CHIAVE_BLOCCHI) ?? "[]");
      if (Array.isArray(v)) {
        let lista = v.filter((x): x is string => typeof x === "string");
        // 1.115.0: lo standby delle entrate di prima ora si chiama Standby 2.
        // Chi lo teneva chiuso lo ritrova chiuso (una volta sola).
        if (window.localStorage.getItem(CHIAVE_BLOCCHI_V) !== "2") {
          lista = lista.map((x) => (x === "e:standby" ? "e:standby2" : x));
          window.localStorage.setItem(CHIAVE_BLOCCHI, JSON.stringify(lista));
          window.localStorage.setItem(CHIAVE_BLOCCHI_V, "2");
        }
        setChiusi(new Set(lista));
      }
    } catch {
      // preferenza illeggibile: tutto aperto
    }
  }, []);
  const salvaChiusi = (next: Set<string>) => {
    setChiusi(next);
    try {
      window.localStorage.setItem(CHIAVE_BLOCCHI, JSON.stringify([...next]));
    } catch {
      // senza memoria del browser vale solo per questa visita
    }
  };
  const toggleBlocco = (id: string) => {
    const next = new Set(chiusi);
    if (next.has(id)) next.delete(id);
    else next.add(id);
    salvaChiusi(next);
  };
  // Con un filtro acceso i blocchi di quel lato si aprono: quello che si
  // cerca non deve restare nascosto dentro un blocco richiuso.
  const VUOTO: ReadonlySet<string> = new Set();
  const slotsE = slotsEntrate(
    entrate,
    t,
    espansi,
    filtroEntrateAttivo(filtri) ? VUOTO : chiusi,
    filtroEntrateAttivo(filtri),
    limite,
  );
  const chiusiU = filtroUsciteAttivo(filtri) ? VUOTO : chiusi;
  const slotsU = slotsUscite(uscite, t, limite, chiusiU, espansi, ordineUscite, false);
  // I TOTALI NELLA TESTATA FISSA (Simone 17/11/2026: "falli scorrere insieme
  // all'intestazione così rimangono sempre visibili anche scendendo con le
  // varie entrate/uscite"). Entrate: il totale di ogni blocco che ha voci;
  // uscite: le quattro colonne. Sono gli stessi numeri delle testate dei
  // blocchi, che restano al loro posto dentro il foglio.
  const testeE = slotsE.filter((s): s is Extract<SlotE, { kind: "head" }> => s.kind === "head");
  const totaliUscite = Object.fromEntries(
    COLONNE_USCITE.map((col) => [col, sommaCelle(uscite.filter((u) => u.secchio === col))]),
  ) as Record<SecchioCassa, number>;
  const foglioChiuso = chiusiU.has("u:foglio");
  const n = Math.max(slotsE.length, slotsU.length);
  const righe = Array.from({ length: n }, (_, i) => i);
  const breve = etichettaProssimiBreve(limite);
  // Barra di scorrimento orizzontale anche SOPRA il foglio (Simone
  // 11/11/2026, "barra sopra per spostarsi a destra"): segue quella in basso
  // e viceversa. Compare solo se il foglio è più largo della cornice.
  const corniceRef = useRef<HTMLDivElement>(null);
  const barraRef = useRef<HTMLDivElement>(null);
  const [largh, setLargh] = useState({ tot: 0, vis: 0, sb: 0 });
  useEffect(() => {
    const el = corniceRef.current;
    const misura = () => {
      if (!el) return;
      const nuova = {
        tot: el.scrollWidth,
        vis: el.clientWidth,
        sb: el.offsetWidth - el.clientWidth,
      };
      setLargh((p) =>
        p.tot === nuova.tot && p.vis === nuova.vis && p.sb === nuova.sb ? p : nuova,
      );
    };
    misura();
    const ro = typeof ResizeObserver !== "undefined" ? new ResizeObserver(misura) : null;
    if (el && ro) {
      ro.observe(el);
      if (el.firstElementChild) ro.observe(el.firstElementChild);
    }
    return () => ro?.disconnect();
  }, []);
  // ADATTA ALLA LARGHEZZA (Simone 12/11/2026: "me la taglia sempre a
  // destra"). Se il foglio è più largo della sua cornice lo si rimpicciolisce
  // quanto basta per farcelo stare tutto; sotto il 75% non si leggerebbe più
  // e allora resta la barra di scorrimento. Si misura a grandezza naturale a
  // ogni disegno e quando cambia la larghezza della cornice.
  const tabellaRef = useRef<HTMLTableElement>(null);
  const adatta = () => {
    const el = corniceRef.current;
    const tb = tabellaRef.current;
    if (!el || !tb) return;
    tb.style.removeProperty("zoom");
    const spazio =
      el.getBoundingClientRect().width * (el.offsetWidth ? el.clientWidth / el.offsetWidth : 1);
    const naturale = tb.getBoundingClientRect().width;
    if (naturale > spazio + 1)
      tb.style.setProperty(
        "zoom",
        String(Math.max(ZOOM_MINIMO, Math.floor((spazio / naturale) * 1000) / 1000)),
      );
  };
  useLayoutEffect(adatta);
  useEffect(() => {
    const el = corniceRef.current;
    const ro = el && typeof ResizeObserver !== "undefined" ? new ResizeObserver(adatta) : null;
    if (el && ro) ro.observe(el);
    return () => ro?.disconnect();
  }, []);
  const allinea = (da: HTMLDivElement | null, a: HTMLDivElement | null) => {
    if (da && a && Math.abs(a.scrollLeft - da.scrollLeft) > 1) a.scrollLeft = da.scrollLeft;
  };

  const conferma = () => {
    if (!nuova) return;
    const imp = parseNum(nuova.importo);
    if (!nuova.descrizione.trim() || imp == null || imp === 0) {
      toast.error(t("cpr.manualeIncompleta"));
      return;
    }
    onAggiungi({
      tipo: nuova.amex ? "amex" : "manuale",
      descrizione: nuova.descrizione.trim(),
      importo: Math.abs(imp),
      data: nuova.data || oggi,
      secchio: nuova.entrata ? "ora" : nuova.secchio,
      entrata: nuova.entrata || undefined,
      ricorrente: nuova.ricorrente || undefined,
    });
    setNuova(null);
  };
  const apri = (entrata: boolean) =>
    setNuova({
      entrata,
      descrizione: "",
      importo: "",
      data: oggi,
      secchio: "ora",
      amex: false,
      ricorrente: false,
    });

  // DIVIDERE UNA RIGA TRA LE COLONNE (1.132.0, Simone 21/12/2026: "dammi la
  // possibilità nella stessa riga di mettere importi da pagare subito, dal 1
  // al 15, stand by e stand by2, così posso suddividerli"). Il "÷" accanto al
  // nome apre quattro caselle sulla riga, una per colonna. Si scrive quello
  // che va in ogni colonna; quello che manca per fare il totale si legge
  // accanto al nome e compare in grigio nelle caselle vuote: Invio lo mette
  // lì. Si salva solo quando la somma fa il totale della riga.
  const [div, setDiv] = useState<null | {
    k: string;
    fuoco: SecchioCassa;
    v: Record<SecchioCassa, string>;
  }>(null);
  const divisibile = (u: Cella) =>
    !readOnly &&
    Boolean(onDividi) &&
    !eGruppo(u) &&
    !u.entrata &&
    !(u.tipo === "passiva" && u.certa);
  const totaleRiga = (u: Cella) => u.divisa?.totale ?? u.importo;
  const apriDiv = (u: Cella, fuoco?: SecchioCassa) => {
    const v: Record<SecchioCassa, string> = { ora: "", prossimi: "", standby: "", standby2: "" };
    for (const col of COLONNE_USCITE) {
      const qui = u.divisa ? u.divisa.quote[col] : u.secchio === col ? u.importo : undefined;
      if (qui != null && qui > 0) v[col] = fmt(qui);
    }
    setDiv({ k: u.chiave, fuoco: fuoco ?? u.divisa?.casa ?? u.secchio, v });
  };
  const centDiv = (testo: string): number | null => {
    if (!testo.trim()) return 0;
    const n = parseNum(testo);
    return n == null || n < 0 ? null : Math.round(n * 100);
  };
  /** Quanto manca (positivo) o avanza (negativo) per fare il totale della
   *  riga, in centesimi; `null` se in una casella non c'è un importo. */
  const restoDiv = (u: Cella): number | null => {
    if (!div) return null;
    let somma = 0;
    for (const col of COLONNE_USCITE) {
      const c = centDiv(div.v[col]);
      if (c == null) return null;
      somma += c;
    }
    return Math.round(totaleRiga(u) * 100) - somma;
  };
  const salvaDiv = (u: Cella) => {
    if (!div || !onDividi) return;
    const resto = restoDiv(u);
    if (resto == null) {
      toast.error(t("cpr.divNonValido"));
      return;
    }
    if (resto !== 0) {
      toast.error(
        `${t("cpr.divNonTorna")} ${fmt(totaleRiga(u))} (${t(resto > 0 ? "cpr.divDaAssegnare" : "cpr.divTroppo")} ${fmt(Math.abs(resto) / 100)})`,
      );
      return;
    }
    const quote: QuoteColonneCassa = {};
    for (const col of COLONNE_USCITE) {
      const c = centDiv(div.v[col]) ?? 0;
      if (c > 0) quote[col] = c / 100;
    }
    onDividi(u, quote);
    setDiv(null);
  };

  const cellaUscita = (u: Cella | undefined, col: SecchioCassa) => {
    const tinta = TINTA[col];
    if (!u) return <td className={`${celN} ${tinta.col}`} />;
    const man = eManuale(u) ? TINTA_MAN : "";
    // Riga che si sta dividendo: una casella per colonna.
    if (div && div.k === u.chiave) {
      const resto = restoDiv(u);
      const suggerito = !div.v[col].trim() && resto != null && resto > 0 ? resto / 100 : undefined;
      return (
        <td className={`${celN} ${tinta.col} ${man} p-1`}>
          <input
            autoFocus={div.fuoco === col}
            onFocus={(e) => e.target.select()}
            value={div.v[col]}
            onChange={(e) => setDiv({ ...div, v: { ...div.v, [col]: e.target.value } })}
            onKeyDown={(e) => {
              if (e.key === "Escape") setDiv(null);
              if (e.key !== "Enter") return;
              e.preventDefault();
              // Invio in una casella vuota ci mette il resto; altrimenti salva.
              if (suggerito != null) setDiv({ ...div, v: { ...div.v, [col]: fmt(suggerito) } });
              else salvaDiv(u);
            }}
            placeholder={suggerito != null ? fmt(suggerito) : ""}
            title={t(suggerito != null ? "cpr.divRestoQui" : "cpr.divCasella")}
            className={`${inputCls} w-full text-right placeholder:italic`}
          />
        </td>
      );
    }
    const qui = importoIn(u, col);
    if (qui != null) {
      // Una parte di una riga divisa: il clic riapre le quattro caselle.
      if (u.divisa)
        return (
          <td
            className={`${celN} ${tinta.col} ${man} ${tinta.num} font-medium ${u.stima ? "italic" : ""}`}
          >
            {divisibile(u) ? (
              <button
                type="button"
                onClick={() => apriDiv(u, col)}
                title={t("cpr.divCambia")}
                className="w-full text-right underline decoration-dotted decoration-border underline-offset-4 hover:decoration-foreground"
              >
                {fmt(qui)}
              </button>
            ) : (
              fmt(qui)
            )}
          </td>
        );
      return (
        <td
          className={`${celN} ${tinta.col} ${man} ${tinta.num} font-medium ${u.stima ? "italic" : ""}`}
        >
          <Importo c={u} readOnly={readOnly} onImporto={onImporto} t={t} />
        </td>
      );
    }
    if (readOnly) return <td className={`${celN} ${tinta.col} ${man}`} />;
    // Vista raggruppata (tipologia/cliente): sola lettura.
    if (eGruppo(u))
      return <td className={`${celN} ${tinta.col}`} title={t("cpr.raggruppateTip")} />;
    // RID/RiBa: l'addebito arriva da solo alla scadenza, non si parcheggia.
    if (u.tipo === "passiva" && u.certa)
      return <td className={`${celN} ${tinta.col}`} title={t("cpr.nonParcheggiabile")} />;
    return (
      <td className={`${celN} ${tinta.col} ${man} p-0`}>
        <button
          type="button"
          onClick={() => onSposta(u, col)}
          title={t(u.divisa ? "cpr.divSpostaTutto" : "cpr.spostaQui")}
          className="h-full min-h-[34px] w-full px-3 text-right text-transparent hover:bg-primary/10 hover:text-muted-foreground"
        >
          →
        </button>
      </td>
    );
  };

  return (
    // Il foglio scorre dentro la sua cornice (barra di scorrimento sua, come
    // Excel), con le testate fisse in alto — Simone 02/11/2026.
    <div>
      <BarraFiltri
        t={t}
        filtri={filtri}
        onFiltri={onFiltri}
        entrateTutte={entrateTutte}
        usciteTutte={usciteTutte}
        limite={limite}
        onApriTutti={() => salvaChiusi(new Set())}
        onChiudiTutti={() => salvaChiusi(new Set(TUTTI_I_BLOCCHI))}
      />
      {largh.tot > largh.vis + 1 && (
        <div
          ref={barraRef}
          onScroll={() => allinea(barraRef.current, corniceRef.current)}
          title={t("cpr.barraSopra")}
          className="overflow-x-scroll overflow-y-hidden border-b border-border/60 bg-muted/40 [&::-webkit-scrollbar]:h-3 [&::-webkit-scrollbar-thumb]:rounded-full [&::-webkit-scrollbar-thumb]:bg-primary/60 [&::-webkit-scrollbar-thumb:hover]:bg-primary [&::-webkit-scrollbar-track]:bg-transparent"
        >
          <div style={{ width: largh.tot + largh.sb, height: 1 }} />
        </div>
      )}
      <div
        ref={corniceRef}
        onScroll={() => allinea(corniceRef.current, barraRef.current)}
        className={altezzaMax ? "overflow-auto" : "max-h-[78vh] overflow-auto"}
        style={altezzaMax ? { maxHeight: altezzaMax } : undefined}
      >
        <table ref={tabellaRef} className="w-full min-w-[1339px] border-collapse text-[13px]">
          <colgroup>
            <col className="w-[120px]" />
            <col className="w-[150px]" />
            <col className="w-[250px]" />
            <col className="w-[7px]" />
            <col className="w-[120px]" />
            <col className="w-[120px]" />
            <col className="w-[120px]" />
            <col className="w-[120px]" />
            <col className="w-[280px]" />
            <col />
          </colgroup>
          <thead className="sticky top-0 z-10 bg-card">
            <tr>
              <th
                colSpan={3}
                className={`${celH} ${TINTA.entrate.testa} border-r border-white/30 text-center text-[11px]`}
              >
                {t("cpr.colEntrate")}
              </th>
              <th className={LINEA_EU} aria-hidden />
              <th
                colSpan={6}
                className={`${celH} bg-primary text-center text-[11px] text-primary-foreground`}
              >
                {t("cpr.colUscite")}
              </th>
            </tr>
            <tr className="border-b border-border">
              <th
                className={`${celH} ${TINTA.entrate.col} ${TINTA.entrate.num} border-r border-border/60 text-right`}
              >
                {t("cpr.colEntrate")}
              </th>
              <th
                className={`${celH} ${TINTA.entrate.col} border-r border-border/60 text-right text-foreground`}
                title={t("cpr.accordoTip")}
              >
                {t("cpr.colAccordo")}
              </th>
              <th
                className={`${celH} ${TINTA.entrate.col} border-r border-border/60 text-foreground`}
              >
                {t("cpr.colNote")}
              </th>
              <th className={LINEA_EU} aria-hidden />
              <th
                className={`${celH} ${TINTA.ora.col} ${TINTA.ora.num} border-r border-border/60 text-right`}
              >
                {t("cpr.colUscite")}
              </th>
              <th
                className={`${celH} ${TINTA.prossimi.col} ${TINTA.prossimi.num} border-r border-border/60 text-right normal-case`}
              >
                {etichettaProssimi(limite)}
              </th>
              <th
                className={`${celH} ${TINTA.standby.col} ${TINTA.standby.num} border-r border-border/60 text-right`}
              >
                {t("cpr.colStandby")}
              </th>
              <th
                className={`${celH} ${TINTA.standby2.col} ${TINTA.standby2.num} border-r border-border/60 text-right`}
                title={t("cpr.lblStandby2")}
              >
                {t("cpr.colStandby2")}
              </th>
              <th className={`${celH} border-r border-border/60 bg-muted/60 text-foreground`}>
                {t("cpr.colNote")}
              </th>
              <th className={`${celH} bg-muted/60 text-foreground`}>{t("cpr.colNote2")}</th>
            </tr>
            {/* I totali: fermi sotto le intestazioni mentre il foglio scorre */}
            {(testeE.length > 0 || uscite.length > 0) && (
              <tr>
                <th
                  colSpan={3}
                  className={`${TINTA.entrate.col} ${BORDO_TOTALI} border-r border-border/60 px-2 py-1 text-left font-normal`}
                >
                  <span className="flex flex-wrap items-stretch gap-1.5">
                    {testeE.map((h) => (
                      <span
                        key={h.id}
                        title={`${h.label}: ${h.n} ${t("cpr.fVoci")}`}
                        className={`flex flex-col rounded px-2 py-0.5 leading-tight ${TESTA_ENTRATE[h.id]}`}
                      >
                        <span className="text-[9.5px] font-semibold uppercase tracking-wider opacity-80">
                          {h.label.split(" · ")[0]}
                        </span>
                        <span className="text-[13.5px] font-bold tabular-nums">{fmt(h.value)}</span>
                      </span>
                    ))}
                  </span>
                </th>
                <th className={LINEA_EU} aria-hidden />
                {COLONNE_USCITE.map((col) => (
                  <th
                    key={col}
                    className={`${TESTA_USCITE[col]} ${BORDO_TOTALI} whitespace-nowrap border-r border-border/60 px-3 py-1.5 text-right text-[13.5px] font-bold tabular-nums`}
                  >
                    {Math.abs(totaliUscite[col]) > 0.005 ? fmt(totaliUscite[col]) : ""}
                  </th>
                ))}
                <th
                  colSpan={2}
                  className={`${BORDO_TOTALI} bg-muted px-3 py-1.5 text-left font-normal text-foreground`}
                >
                  <span className="flex items-center gap-2">
                    {ordineUscite === "foglio" && uscite.length > 0 && (
                      <PiuMeno
                        aperto={!foglioChiuso}
                        onClick={() => toggleBlocco("u:foglio")}
                        t={t}
                      />
                    )}
                    <span className="text-[11px] font-semibold uppercase tracking-wider">
                      {t("cpr.totaliUscite")}
                    </span>
                    <span className="text-[10.5px] font-normal opacity-70">
                      {uscite.length} {t("cpr.fVoci")}
                      {ordineUscite === "foglio" ? ` · ${t("cpr.ordineFoglioNota")}` : ""}
                    </span>
                  </span>
                </th>
              </tr>
            )}
          </thead>
          <tbody>
            {righe.map((i) => {
              const slot = slotsE[i];
              const e = slot?.kind === "riga" || slot?.kind === "padre" ? slot.c : undefined;
              const padre = slot?.kind === "padre" ? slot : undefined;
              const figlio = slot?.kind === "riga" && slot.figlio === true;
              // Totale di un gruppo di clienti (Univex): quante società ha dentro.
              const gruppoE = padre?.gruppo;
              // Rientro del nome: dentro un gruppo aperto, e sotto il suo cliente.
              const rientroE =
                (slot?.kind === "riga" || slot?.kind === "padre" ? (slot.rientro ?? 0) : 0) +
                (figlio ? 1 : 0);
              // Il conto della società di questa riga (se ha una compensazione
              // o un accordo): per la pillola "al netto" con tutta la catena.
              const posE =
                e && e.tipo === "attiva" && e.attesa && e.chiaveControparte
                  ? posizioni?.get(e.chiaveControparte)
                  : undefined;
              const compE = e
                ? figlio
                  ? (e.compensato ?? 0)
                  : (posE?.compensazione ?? e.compensato ?? 0)
                : 0;
              // Il conto della societa' da scrivere sotto il nome: solo sulla
              // riga del cliente (non sulle singole fatture aperte col "+").
              const catenaE = !figlio && posE && posE.compensazione > 0.005 ? posE : undefined;
              const rientroCls = rientroE >= 2 ? "pl-10" : rientroE === 1 ? "pl-5" : "";
              const slotU = slotsU[i];
              const testaU = slotU?.kind === "head" ? slotU : undefined;
              const u = slotU?.kind === "riga" ? slotU.c : undefined;
              const voceU = slotU?.kind === "voce" ? slotU : undefined;
              const uAperta = slotU?.kind === "riga" && slotU.aperta === true;
              return (
                <tr key={i} className="group/r odd:bg-background/40 hover:bg-primary/5">
                  {slot?.kind === "head" ? (
                    <td colSpan={3} className={`${cel} ${TESTA_ENTRATE[slot.id]}`}>
                      <span className="flex items-center gap-2">
                        <PiuMeno
                          aperto={!slot.chiuso}
                          onClick={() => toggleBlocco(`e:${slot.id}`)}
                          t={t}
                        />
                        <span className="text-[11px] font-semibold uppercase tracking-wider">
                          {slot.label}
                        </span>
                        <span className="text-[10.5px] font-normal opacity-70">
                          {slot.n} {t("cpr.fVoci")}
                        </span>
                        <span className="ml-auto text-[13.5px] font-bold tabular-nums">
                          {fmt(slot.value)}
                        </span>
                      </span>
                    </td>
                  ) : (
                    <>
                      <td
                        className={`${celN} ${tintaEntrata(e)} ${e && eManuale(e) ? TINTA_MAN : ""} ${e?.parcheggiata && !e.daAccordo ? "italic text-slate-500 line-through decoration-slate-400" : e?.parcheggiata ? "italic text-slate-600 dark:text-slate-300" : e?.attesa ? "italic text-muted-foreground" : `${TINTA.entrate.num} font-medium`}`}
                      >
                        {e && (
                          <span
                            className={
                              e.importo < 0
                                ? "text-rose-700 dark:text-rose-400"
                                : e.daSollecitare
                                  ? "text-amber-700 dark:text-amber-400"
                                  : ""
                            }
                          >
                            <Importo c={e} readOnly={readOnly} onImporto={onImporto} t={t} />
                          </span>
                        )}
                      </td>
                      {/* "Entra ora": l'accordo sugli entranti, per cliente */}
                      <td className={`${celN} ${tintaEntrata(e)} px-1.5 py-1`}>
                        {e &&
                          !figlio &&
                          e.tipo === "attiva" &&
                          e.chiaveControparte &&
                          !e.sceltaFattura &&
                          !e.oltrePeriodo &&
                          (e.accordo || e.daAccordo || (e.attesa && !e.parcheggiata)) && (
                            <CampoAccordo
                              c={e}
                              valore={accordi?.[e.chiaveControparte]}
                              readOnly={readOnly}
                              onAccordo={onAccordo}
                              t={t}
                            />
                          )}
                      </td>
                      <td
                        className={`${cel} ${tintaEntrata(e)} ${e && eManuale(e) ? TINTA_MAN : ""} ${e?.attesa ? "text-muted-foreground" : "text-foreground"}`}
                      >
                        {e && (
                          <>
                            <span className={`flex items-center gap-1.5 ${rientroCls}`}>
                              {padre && (
                                <button
                                  type="button"
                                  onClick={() => toggleCliente(e.chiave)}
                                  title={t(
                                    padre.aperto ? "cpr.chiudiCliente" : "cpr.espandiCliente",
                                  )}
                                  className="inline-flex h-4 w-4 shrink-0 items-center justify-center rounded border border-border text-[11px] leading-none text-muted-foreground hover:bg-muted hover:text-foreground"
                                >
                                  {padre.aperto ? "−" : "+"}
                                </button>
                              )}
                              {gruppoE ? (
                                <span
                                  className="max-w-[200px] truncate font-semibold text-foreground"
                                  title={e.dettaglio}
                                >
                                  {e.nome}
                                </span>
                              ) : e.tipo === "attiva" || e.tipo === "incasso" ? (
                                <button
                                  type="button"
                                  onClick={() => onApriCliente(e.nome)}
                                  title={t("cpr.apriCliente")}
                                  className={`max-w-[200px] truncate ${LINK_CLS}`}
                                >
                                  {e.nome}
                                </button>
                              ) : e.tipo === "compensazione" && onApriFornitore ? (
                                <button
                                  type="button"
                                  onClick={() => onApriFornitore(e.nome)}
                                  title={t("cpr.apriFornitore")}
                                  className={`max-w-[200px] truncate ${LINK_CLS}`}
                                >
                                  {e.nome}
                                </button>
                              ) : (
                                <NomeRiga
                                  c={e}
                                  readOnly={readOnly}
                                  onRinomina={onRinomina}
                                  t={t}
                                  className={`max-w-[200px] truncate ${eManuale(e) ? "italic" : ""}`}
                                />
                              )}
                              {eManuale(e) && (
                                <span
                                  className={`inline-flex shrink-0 items-center gap-0.5 rounded px-1 text-[9px] font-bold uppercase ${PILL_MAN}`}
                                  title={t("cpr.legendaManuale")}
                                >
                                  <Pencil className="h-2.5 w-2.5" /> {t("cpr.manuale")}
                                </span>
                              )}
                              {e.tipo === "compensazione" && (
                                <span
                                  className={`inline-flex shrink-0 items-center rounded px-1 text-[9px] font-bold uppercase ${PILL_COMP}`}
                                  title={e.dettaglio}
                                >
                                  {t("cpr.compensazione")}
                                </span>
                              )}
                              {compE > 0.005 && (
                                <span
                                  className="inline-flex shrink-0 items-center rounded border border-rose-400 px-1 text-[9px] font-bold uppercase text-rose-700 dark:text-rose-300"
                                  title={
                                    !figlio && posE
                                      ? catenaPosizione(posE, t)
                                      : `${t("cpr.alNettoTip")} ${fmt(compE)} €`
                                  }
                                >
                                  {t("cpr.alNetto")}
                                  {/* Senza il conto sotto (singola fattura): quanto
                                    e' stato tolto si legge nella pillola. */}
                                  {!catenaE && ` ${t("cpr.alNettoDi")} ${fmt(compE)}`}
                                </span>
                              )}
                              {e.sceltaFattura && (
                                <span
                                  className="inline-flex shrink-0 items-center rounded border border-slate-500 px-1 text-[9px] font-bold uppercase text-slate-700 dark:text-slate-200"
                                  title={t("cpr.sceltaFatturaTip")}
                                >
                                  {t("cpr.sceltaFattura")}
                                </span>
                              )}
                              {!gruppoE && (e.accordo || (e.daAccordo && !e.sceltaFattura)) && (
                                <span
                                  className={`inline-flex shrink-0 items-center rounded px-1 text-[9px] font-bold uppercase ${e.accordo ? "bg-sky-600 text-white" : "border border-sky-500 text-sky-700 dark:text-sky-300"}`}
                                  title={
                                    e.accordo
                                      ? e.dettaglio
                                      : e.tipo === "compensazione"
                                        ? t("cpr.compAccordoTip")
                                        : t("cpr.daAccordoTip")
                                  }
                                >
                                  {t("cpr.accordo")}
                                </span>
                              )}
                              {e.tipo === "attiva" &&
                                e.attesa &&
                                !e.accordo &&
                                !readOnly &&
                                !gruppoE && (
                                  <button
                                    type="button"
                                    onClick={() => onApriCliente(e.nome)}
                                    title={t("cpr.scegliFattureTip")}
                                    className="inline-flex h-4 w-4 shrink-0 items-center justify-center rounded border border-border text-muted-foreground hover:bg-muted hover:text-foreground"
                                  >
                                    <ListChecks className="h-3 w-3" />
                                  </button>
                                )}
                              {padre ? (
                                <span className="shrink-0 text-[10.5px] text-muted-foreground">
                                  {gruppoE ? `${gruppoE} ${t("cpr.gruppoSocieta")} · ` : ""}
                                  {t("cpr.dal")} {ddmmyy(e.data)} · {padre.figli.length}{" "}
                                  {t(gruppoE ? "cpr.gruppoRighe" : "cpr.fattureBreve")}
                                </span>
                              ) : e.attesa ? (
                                <DataAttesa c={e} readOnly={readOnly} onData={onData} t={t} />
                              ) : (
                                <span className="shrink-0 text-[10.5px] text-muted-foreground">
                                  {ddmm(e.data)}
                                </span>
                              )}
                              {/* Riga mandata in Standby fattura per fattura: oltre al
                                pulsante per lo Standby 2 serve quello per
                                riportarla tra le entranti (1.124.1). */}
                              {!padre && e.sceltaFattura === "standby" && !readOnly && (
                                <button
                                  type="button"
                                  onClick={() => onParcheggia(e, false)}
                                  title={t("cpr.riattivaEntrata")}
                                  className="shrink-0 rounded border border-emerald-500 bg-emerald-500/10 px-1.5 text-[9px] font-bold uppercase text-emerald-700 hover:bg-emerald-500/20 dark:text-emerald-300"
                                >
                                  ↩ {t("cpr.entranti")}
                                </button>
                              )}
                              {!padre && e.attesa && !e.accordo && !readOnly && (
                                <ToggleStandby c={e} onParcheggia={onParcheggia} t={t} />
                              )}
                              {!padre && !e.accordo && !readOnly && (
                                <Togli onClick={() => onTogli(e)} t={t} />
                              )}
                            </span>
                            {/* DA INCASSARE, COMPENSAZIONE E NETTO, SEMPRE IN VISTA
                              (1.126.0, Simone 20/11/2026: "la compensazione
                              mettila vicino, in maniera tale che so sempre
                              qual e' il totale da incassare reale e quello al
                              netto della compensazione"). Il conto e' della
                              societa' intera: lo stesso del riquadro "Acconti
                              e compensazioni". */}
                            {catenaE && (
                              <span
                                className={`mt-1 block text-[11px] leading-tight text-muted-foreground ${rientroCls} ${padre ? "ml-[22px]" : ""}`}
                                title={catenaPosizione(catenaE, t)}
                              >
                                {t("cpr.nettoLordo")}{" "}
                                <b className="text-[12.5px] font-semibold text-foreground tabular-nums">
                                  {fmt(catenaE.fatture)}
                                </b>
                                {" − "}
                                {t("cpr.compensazione")}{" "}
                                <b className="text-[12.5px] font-semibold text-rose-700 tabular-nums dark:text-rose-300">
                                  {fmt(catenaE.compensazione)}
                                </b>
                                {" = "}
                                {t("cpr.nettoNetto")}{" "}
                                <b className="text-[12.5px] font-semibold text-foreground tabular-nums">
                                  {fmt(catenaE.residuo)}
                                </b>
                              </span>
                            )}
                          </>
                        )}
                      </td>
                    </>
                  )}
                  <td className={LINEA_EU} aria-hidden />
                  {testaU ? (
                    <>
                      {COLONNE_USCITE.map((col) => (
                        <td
                          key={col}
                          className={`${celN} ${TESTA_USCITE[testaU.col]} text-[13.5px] font-bold`}
                        >
                          {col === testaU.col ? fmt(testaU.value) : ""}
                        </td>
                      ))}
                      <td colSpan={2} className={`${cel} ${TESTA_USCITE[testaU.col]}`}>
                        <span className="flex items-center gap-2">
                          <PiuMeno
                            aperto={!testaU.chiuso}
                            onClick={() => toggleBlocco(`u:${testaU.col}`)}
                            t={t}
                          />
                          <span className="text-[11px] font-semibold uppercase tracking-wider">
                            {testaU.label}
                          </span>
                          <span className="text-[10.5px] font-normal opacity-70">
                            {testaU.n} {t("cpr.fVoci")}
                          </span>
                        </span>
                      </td>
                    </>
                  ) : voceU ? (
                    <>
                      {COLONNE_USCITE.map((col) => (
                        <td
                          key={col}
                          className={`${celN} ${TINTA[col].col} text-[12.5px] italic text-muted-foreground`}
                        >
                          {col === voceU.padre.secchio ? fmt(voceU.v.importo) : ""}
                        </td>
                      ))}
                      <td className={`${cel} py-1 pl-9 text-[12.5px] text-muted-foreground`}>
                        {voceU.v.nome}
                      </td>
                      <td className={`${cel} py-1 text-[11px] text-muted-foreground`}>
                        {voceU.v.extra ?? ""}
                      </td>
                    </>
                  ) : (
                    <>
                      {cellaUscita(u, "ora")}
                      {cellaUscita(u, "prossimi")}
                      {cellaUscita(u, "standby")}
                      {cellaUscita(u, "standby2")}
                      <td className={`${cel} text-foreground ${u && eManuale(u) ? TINTA_MAN : ""}`}>
                        {u && (
                          <span className="flex items-center gap-1.5">
                            {haVoci(u) && (
                              <button
                                type="button"
                                onClick={() => toggleCliente(u.chiave)}
                                title={t(uAperta ? "cpr.chiudiCliente" : "cpr.apriVoci")}
                                aria-expanded={uAperta}
                                className="inline-flex h-4 w-4 shrink-0 items-center justify-center rounded border border-border text-[11px] leading-none text-muted-foreground hover:bg-muted hover:text-foreground"
                              >
                                {uAperta ? "−" : "+"}
                              </button>
                            )}
                            {u.tipo === "fiscale" && u.voci?.length ? (
                              <button
                                type="button"
                                onClick={() => onApriFiscale(u)}
                                title={t("cpr.apriFiscale")}
                                className={`truncate font-medium ${LINK_CLS}`}
                              >
                                {u.nome}
                              </button>
                            ) : u.tipo === "passiva" && onApriFornitore && !eGruppo(u) ? (
                              <button
                                type="button"
                                onClick={() => onApriFornitore(u.nome)}
                                title={t("cpr.apriFornitore")}
                                className="truncate text-left font-medium underline decoration-dotted decoration-border underline-offset-4 hover:text-primary hover:decoration-primary"
                              >
                                {u.nome}
                              </button>
                            ) : eGruppo(u) ? (
                              <button
                                type="button"
                                onClick={() => onApriGruppo(u)}
                                title={t("cpr.apriGruppo")}
                                className={`truncate font-medium ${LINK_CLS}`}
                              >
                                {u.nome}
                              </button>
                            ) : (
                              <NomeRiga
                                c={u}
                                readOnly={readOnly}
                                onRinomina={onRinomina}
                                t={t}
                                className={`truncate font-medium ${eManuale(u) ? "italic" : ""}`}
                              />
                            )}
                            {u.promemoria && (
                              <span
                                className="shrink-0 cursor-help text-amber-600"
                                title={u.promemoria}
                              >
                                <StickyNote className="h-3 w-3" />
                              </span>
                            )}
                            {u.documenti > 1 && u.tipo !== "stipendi" && (
                              <span className="shrink-0 text-[10.5px] text-muted-foreground">
                                ×{u.documenti}
                              </span>
                            )}
                            {u.tipo === "passiva" && u.certa && (
                              <span
                                className={`inline-flex shrink-0 items-center gap-0.5 rounded px-1 text-[9px] font-bold uppercase ${PILL_AUTO}`}
                                title={t("cpr.nonParcheggiabile")}
                              >
                                <Lock className="h-2.5 w-2.5" /> {u.modalita || "AUTO"}
                              </span>
                            )}
                            {eManuale(u) && (
                              <span
                                className={`inline-flex shrink-0 items-center gap-0.5 rounded px-1 text-[9px] font-bold uppercase ${PILL_MAN}`}
                                title={t("cpr.legendaManuale")}
                              >
                                <Pencil className="h-2.5 w-2.5" /> {t("cpr.manuale")}
                              </span>
                            )}
                            {u.dettaglio === "ogni mese" && (
                              <span className="shrink-0 rounded border border-violet-400 px-1 text-[9px] uppercase text-violet-700 dark:text-violet-300">
                                {t("cpr.ricorrente")}
                              </span>
                            )}
                            {u.stima && (
                              <span
                                className={`shrink-0 rounded px-1 text-[9px] font-bold uppercase ${PILL_STIMA}`}
                                title={t("cpr.legendaStima")}
                              >
                                {t("cpr.stima")}
                              </span>
                            )}
                            {/* Stima ad addebito automatico (1.131.0): quando è
                                previsto e l'ultimo che la banca ha già preso,
                                per non scambiarla col RID appena passato. */}
                            {u.tipo === "passiva" && u.stima && u.addebito && (
                              <span
                                className="shrink-0 truncate text-[10.5px] text-muted-foreground"
                                title={u.dettaglio}
                              >
                                {u.addebito.attesaDal
                                  ? `${t("cpr.fatturaNonArrivata").replace("{d}", ddmm(u.addebito.attesaDal))} · `
                                  : ""}
                                {t("cpr.addebitoPrevisto")} {ddmm(u.addebito.previsto)}
                                {u.addebito.ultimo
                                  ? ` · ${t("cpr.ultimoAddebito")} ${ddmm(u.addebito.ultimo.data)}: ${fmt(u.addebito.ultimo.importo)}`
                                  : ""}
                              </span>
                            )}
                            {(u.tipo === "stipendi" ||
                              u.tipo === "fisso" ||
                              u.tipo === "altre" ||
                              u.tipo === "fiscale") && (
                              <span className="shrink-0 truncate text-[10.5px] text-muted-foreground">
                                {u.dettaglio.replace(/^stima · /, "")}
                              </span>
                            )}
                            {/* Riga divisa tra le colonne (1.132.0): l'etichetta,
                                il totale e, se il totale è cambiato dopo la
                                divisione, l'avviso di ricontrollarla. */}
                            {u.divisa && div?.k !== u.chiave && (
                              <>
                                <span
                                  className={`inline-flex shrink-0 items-center rounded px-1 text-[9px] font-bold uppercase ${PILL_DIV}`}
                                  title={t("cpr.divPillTip")}
                                >
                                  {t("cpr.divPill")}
                                </span>
                                <span className="shrink-0 text-[10.5px] tabular-nums text-muted-foreground">
                                  {t("cpr.divTot")} {fmt(u.divisa.totale)}
                                </span>
                                {u.divisa.eraTotale != null && (
                                  <span
                                    className={`inline-flex shrink-0 items-center rounded px-1 text-[9px] font-bold uppercase ${PILL_STIMA}`}
                                    title={`${t("cpr.divRivedereTip1")} ${fmt(u.divisa.eraTotale)}, ${t("cpr.divRivedereTip2")} ${fmt(u.divisa.totale)}. ${t("cpr.divRivedereTip3")}`}
                                  >
                                    {t("cpr.divRivedere")}
                                  </span>
                                )}
                              </>
                            )}
                            {div?.k === u.chiave
                              ? (() => {
                                  const resto = restoDiv(u);
                                  return (
                                    <span className="ml-auto flex shrink-0 items-center gap-1.5 text-[11px]">
                                      <span className="text-muted-foreground">
                                        {t("cpr.divTotale")}{" "}
                                        <b className="tabular-nums text-foreground">
                                          {fmt(totaleRiga(u))}
                                        </b>
                                      </span>
                                      {resto == null ? (
                                        <span className="font-semibold text-rose-700 dark:text-rose-400">
                                          {t("cpr.divNonValido")}
                                        </span>
                                      ) : resto === 0 ? (
                                        <span className="font-semibold text-emerald-700 dark:text-emerald-400">
                                          {t("cpr.divTorna")}
                                        </span>
                                      ) : (
                                        <span
                                          className={`font-semibold tabular-nums ${resto > 0 ? "text-amber-700 dark:text-amber-400" : "text-rose-700 dark:text-rose-400"}`}
                                        >
                                          {t(resto > 0 ? "cpr.divDaAssegnare" : "cpr.divTroppo")}{" "}
                                          {fmt(Math.abs(resto) / 100)}
                                        </span>
                                      )}
                                    </span>
                                  );
                                })()
                              : divisibile(u) && (
                                  <button
                                    type="button"
                                    onClick={() => apriDiv(u)}
                                    title={t("cpr.divApri")}
                                    className={`ml-auto inline-flex h-4 w-4 shrink-0 items-center justify-center rounded border border-border text-[12px] font-semibold leading-none text-muted-foreground hover:bg-primary/10 hover:text-primary ${u.divisa ? "" : "opacity-0 group-hover/r:opacity-100"}`}
                                  >
                                    ÷
                                  </button>
                                )}
                          </span>
                        )}
                      </td>
                      <td className={`${cel} p-0 ${u && eManuale(u) ? TINTA_MAN : ""}`}>
                        {u && div?.k === u.chiave && (
                          <span className="flex items-center gap-2 px-3 py-1">
                            <Ok onOk={() => salvaDiv(u)} onNo={() => setDiv(null)} t={t} />
                            <span className="truncate text-[11px] text-muted-foreground">
                              {t("cpr.divAiuto")}
                            </span>
                          </span>
                        )}
                        {u && !eGruppo(u) && div?.k !== u.chiave && (
                          <span className="flex items-center">
                            {u.dettaglio === "CDC" && (
                              <span className="pl-3 text-[11px] font-semibold text-muted-foreground">
                                CDC
                              </span>
                            )}
                            <Nota c={u} readOnly={readOnly} onNota={onNota} />
                            <Priorita c={u} readOnly={readOnly} onPriorita={onPriorita} t={t} />
                            {!readOnly && (
                              <span className="pr-2">
                                <Togli onClick={() => onTogli(u)} t={t} />
                              </span>
                            )}
                          </span>
                        )}
                      </td>
                    </>
                  )}
                </tr>
              );
            })}
            {/* riga per aggiungere */}
            {!readOnly && (
              <tr className="bg-muted/10">
                {nuova?.entrata ? (
                  <>
                    <td className={`${celN} ${TINTA.entrate.col} p-1`}>
                      <input
                        autoFocus
                        value={nuova.importo}
                        onChange={(e) => setNuova({ ...nuova, importo: e.target.value })}
                        onKeyDown={(e) => e.key === "Enter" && conferma()}
                        placeholder={t("cpr.importo")}
                        className={`${inputCls} w-full text-right`}
                      />
                    </td>
                    <td className={`${cel} ${TINTA.entrate.col}`} />
                    <td className={`${cel} ${TINTA.entrate.col} p-1`}>
                      <span className="flex items-center gap-1">
                        <input
                          value={nuova.descrizione}
                          onChange={(e) => setNuova({ ...nuova, descrizione: e.target.value })}
                          onKeyDown={(e) => e.key === "Enter" && conferma()}
                          placeholder={t("cpr.descrizione")}
                          className={`${inputCls} w-full`}
                        />
                        <input
                          type="date"
                          value={nuova.data}
                          onChange={(e) => setNuova({ ...nuova, data: e.target.value })}
                          title={t("cpr.dataAttesa")}
                          className={inputCls}
                        />
                        <label className="flex shrink-0 items-center gap-1 text-[12px] text-muted-foreground">
                          <input
                            type="checkbox"
                            checked={nuova.ricorrente}
                            onChange={(e) => setNuova({ ...nuova, ricorrente: e.target.checked })}
                          />
                          {t("cpr.ricorrente")}
                        </label>
                        <Ok onOk={conferma} onNo={() => setNuova(null)} t={t} />
                      </span>
                    </td>
                  </>
                ) : (
                  <>
                    <td className={`${cel} ${TINTA.entrate.col}`} />
                    <td className={`${cel} ${TINTA.entrate.col}`} />
                    <td className={`${cel} ${TINTA.entrate.col} py-1`}>
                      <Aggiungi onClick={() => apri(true)} t={t} />
                    </td>
                  </>
                )}
                <td className={LINEA_EU} aria-hidden />
                {nuova && !nuova.entrata ? (
                  <>
                    <td className={`${celN} p-1`} colSpan={4}>
                      <span className="flex items-center gap-1">
                        <input
                          autoFocus
                          value={nuova.importo}
                          onChange={(e) => setNuova({ ...nuova, importo: e.target.value })}
                          onKeyDown={(e) => e.key === "Enter" && conferma()}
                          placeholder={t("cpr.importo")}
                          className={`${inputCls} w-28 text-right`}
                        />
                        <select
                          value={nuova.secchio}
                          onChange={(e) =>
                            setNuova({ ...nuova, secchio: e.target.value as SecchioCassa })
                          }
                          className={inputCls}
                        >
                          <option value="ora">{t("cpr.colUscite")}</option>
                          <option value="prossimi">{breve}</option>
                          <option value="standby">{t("cpr.colStandby")}</option>
                          <option value="standby2">{t("cpr.colStandby2")}</option>
                        </select>
                        <input
                          type="date"
                          value={nuova.data}
                          onChange={(e) => setNuova({ ...nuova, data: e.target.value })}
                          className={inputCls}
                        />
                      </span>
                    </td>
                    <td className={`${cel} p-1`}>
                      <input
                        value={nuova.descrizione}
                        onChange={(e) => setNuova({ ...nuova, descrizione: e.target.value })}
                        onKeyDown={(e) => e.key === "Enter" && conferma()}
                        placeholder={t("cpr.descrizione")}
                        className={`${inputCls} w-full`}
                      />
                    </td>
                    <td className={`${cel} p-1`}>
                      <span className="flex items-center gap-2">
                        <label className="flex items-center gap-1 text-[12px] text-muted-foreground">
                          <input
                            type="checkbox"
                            checked={nuova.amex}
                            onChange={(e) => setNuova({ ...nuova, amex: e.target.checked })}
                          />
                          CDC
                        </label>
                        <label className="flex items-center gap-1 text-[12px] text-muted-foreground">
                          <input
                            type="checkbox"
                            checked={nuova.ricorrente}
                            onChange={(e) => setNuova({ ...nuova, ricorrente: e.target.checked })}
                          />
                          {t("cpr.ricorrente")}
                        </label>
                        <Ok onOk={conferma} onNo={() => setNuova(null)} t={t} />
                      </span>
                    </td>
                  </>
                ) : (
                  <>
                    <td className={`${cel} ${TINTA.ora.col}`} />
                    <td className={`${cel} ${TINTA.prossimi.col}`} />
                    <td className={`${cel} ${TINTA.standby.col}`} />
                    <td className={`${cel} ${TINTA.standby2.col}`} />
                    <td className={`${cel} py-1`}>
                      <Aggiungi onClick={() => apri(false)} t={t} />
                    </td>
                    <td className={cel} />
                  </>
                )}
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}

const filtroCls =
  "h-7 rounded-md border bg-background px-2 text-[12px] text-foreground focus:outline-none focus:ring-2 focus:ring-primary/40";
const filtroOn = "border-primary ring-1 ring-primary/40";
const filtroOff = "border-border";

/** Campo di ricerca della barra dei filtri, con la × per svuotarlo. */
function CercaVoce({
  value,
  onChange,
  placeholder,
  t,
}: {
  value: string;
  onChange: (v: string) => void;
  placeholder: string;
  t: TFn;
}) {
  return (
    <span className="relative inline-flex items-center">
      <Search className="pointer-events-none absolute left-2 h-3.5 w-3.5 text-muted-foreground" />
      <input
        value={value}
        onChange={(e) => onChange(e.target.value)}
        placeholder={placeholder}
        className={`${filtroCls} w-56 pl-7 pr-6 ${value ? filtroOn : filtroOff}`}
      />
      {value && (
        <button
          type="button"
          onClick={() => onChange("")}
          title={t("cpr.fSvuota")}
          className="absolute right-1.5 text-muted-foreground hover:text-foreground"
        >
          <X className="h-3 w-3" />
        </button>
      )}
    </span>
  );
}

/** Barra dei filtri sopra il foglio (Simone 11/11/2026): entrate per testo e
 *  blocco; uscite per testo, colonna, tipologia, cliente/appalto, priorità e
 *  nota. Con un filtro acceso, la riga sotto dice quante voci restano e
 *  quanto sommano; i totali in fondo al foglio restano quelli di tutto. */
function BarraFiltri({
  t,
  filtri,
  onFiltri,
  entrateTutte,
  usciteTutte,
  limite,
  onApriTutti,
  onChiudiTutti,
}: {
  t: TFn;
  filtri: FiltriFoglio;
  onFiltri: (f: FiltriFoglio) => void;
  entrateTutte: readonly Cella[];
  usciteTutte: readonly Cella[];
  limite: string;
  /** Apre / richiude tutti i blocchi del foglio in un colpo. */
  onApriTutti: () => void;
  onChiudiTutti: () => void;
}) {
  const set = (p: Partial<FiltriFoglio>) => onFiltri({ ...filtri, ...p });
  const fE = filtroEntrateAttivo(filtri);
  const fU = filtroUsciteAttivo(filtri);
  const tipologie = distinti(usciteTutte.map(tipologiaDi));
  const clienti = distinti(usciteTutte.flatMap(clientiDi));
  const eFil = fE ? filtraEntrate(entrateTutte, filtri) : [];
  const uFil = fU ? filtraUscite(usciteTutte, filtri) : [];
  const nomeColonna: Record<SecchioCassa, string> = {
    ora: t("cpr.colUscite"),
    prossimi: etichettaProssimiBreve(limite),
    standby: t("cpr.colStandby"),
    standby2: t("cpr.colStandby2"),
  };
  const etichetta =
    "inline-flex h-7 items-center gap-1 rounded-md px-2 text-[11px] font-semibold uppercase tracking-wide";
  return (
    <div className="border-b border-border bg-muted/20 px-3 py-2">
      <div className="flex flex-wrap items-center gap-x-5 gap-y-2">
        {/* Entrate */}
        <div className="flex flex-wrap items-center gap-1.5">
          <span className={`${etichetta} ${TINTA.entrate.testa}`}>
            <Filter className="h-3 w-3" /> {t("cpr.colEntrate")}
          </span>
          <CercaVoce
            value={filtri.eTesto}
            onChange={(v) => set({ eTesto: v })}
            placeholder={t("cpr.fCercaEntrate")}
            t={t}
          />
          <select
            value={filtri.eBlocco}
            onChange={(e) => set({ eBlocco: e.target.value as FiltriFoglio["eBlocco"] })}
            className={`${filtroCls} ${filtri.eBlocco ? filtroOn : filtroOff}`}
          >
            <option value="">{t("cpr.fBlocchiTutti")}</option>
            <option value="gia">{t("cpr.giaEntrate")}</option>
            <option value="entranti">{t("cpr.entranti")}</option>
            <option value="periodo">
              {t("cpr.incassiPeriodo")} {etichettaProssimiBreve(limite)}
            </option>
            <option value="standby">{t("cpr.colStandby")}</option>
            <option value="standby2">{t("cpr.colStandby2")}</option>
            <option value="futuro">{t("cpr.fattureFuture")}</option>
          </select>
        </div>
        {/* Uscite */}
        <div className="flex flex-wrap items-center gap-1.5">
          <span className={`${etichetta} bg-primary text-primary-foreground`}>
            <Filter className="h-3 w-3" /> {t("cpr.colUscite")}
          </span>
          <CercaVoce
            value={filtri.uTesto}
            onChange={(v) => set({ uTesto: v })}
            placeholder={t("cpr.fCercaUscite")}
            t={t}
          />
          {COLONNE_USCITE.map((col) => {
            const on = filtri.uColonne.includes(col);
            return (
              <button
                key={col}
                type="button"
                aria-pressed={on}
                title={t("cpr.fColonnaTip")}
                onClick={() =>
                  set({
                    uColonne: on
                      ? filtri.uColonne.filter((x) => x !== col)
                      : [...filtri.uColonne, col],
                  })
                }
                className={`h-7 rounded-md border px-2 text-[11px] font-semibold ${on ? `${TINTA[col].testa} border-transparent` : "border-border bg-background text-muted-foreground hover:bg-muted"}`}
              >
                {nomeColonna[col]}
              </button>
            );
          })}
          {tipologie.length > 1 && (
            <select
              value={filtri.uTipologia}
              onChange={(e) => set({ uTipologia: e.target.value })}
              className={`${filtroCls} max-w-44 ${filtri.uTipologia ? filtroOn : filtroOff}`}
            >
              <option value="">{t("cpr.fTipologieTutte")}</option>
              {tipologie.map((x) => (
                <option key={x} value={x}>
                  {x === SENZA ? t("cpr.senzaTipologia") : x}
                </option>
              ))}
            </select>
          )}
          {clienti.length > 1 && (
            <select
              value={filtri.uCliente}
              onChange={(e) => set({ uCliente: e.target.value })}
              className={`${filtroCls} max-w-44 ${filtri.uCliente ? filtroOn : filtroOff}`}
            >
              <option value="">{t("cpr.fClientiTutti")}</option>
              {clienti.map((x) => (
                <option key={x} value={x}>
                  {x === SENZA ? t("cpr.senzaCliente") : x}
                </option>
              ))}
            </select>
          )}
          <select
            value={filtri.uPriorita}
            onChange={(e) => set({ uPriorita: e.target.value as FiltriFoglio["uPriorita"] })}
            className={`${filtroCls} ${filtri.uPriorita ? filtroOn : filtroOff}`}
          >
            <option value="">{t("cpr.fPrioritaTutte")}</option>
            <option value="con">{t("cpr.fPrioritaCon")}</option>
            <option value="h">
              {t("cpr.fPriorita")} {t("cpr.prioH")}
            </option>
            <option value="m">
              {t("cpr.fPriorita")} {t("cpr.prioM")}
            </option>
            <option value="l">
              {t("cpr.fPriorita")} {t("cpr.prioL")}
            </option>
          </select>
          <label
            className={`inline-flex h-7 cursor-pointer items-center gap-1.5 rounded-md border bg-background px-2 text-[12px] ${filtri.uNota ? `${filtroOn} text-foreground` : `${filtroOff} text-muted-foreground`}`}
          >
            <input
              type="checkbox"
              checked={filtri.uNota}
              onChange={(e) => set({ uNota: e.target.checked })}
            />
            {t("cpr.fConNota")}
          </label>
        </div>
        {(fE || fU) && (
          <button
            type="button"
            onClick={() => onFiltri(FILTRI_VUOTI)}
            className="inline-flex h-7 items-center gap-1 rounded-md border border-amber-500 bg-amber-500/10 px-2 text-[12px] font-semibold text-amber-800 hover:bg-amber-500/20 dark:text-amber-300"
          >
            <X className="h-3 w-3" /> {t("cpr.fTogli")}
          </button>
        )}
        <span className="ml-auto flex items-center gap-1.5 text-[12px] text-muted-foreground">
          {t("cpr.bBlocchi")}
          <button
            type="button"
            onClick={onApriTutti}
            title={t("cpr.bApriTuttiTip")}
            className="inline-flex h-7 items-center gap-1 rounded-md border border-border bg-background px-2 font-semibold text-foreground hover:bg-muted"
          >
            + {t("cpr.bApriTutti")}
          </button>
          <button
            type="button"
            onClick={onChiudiTutti}
            title={t("cpr.bChiudiTuttiTip")}
            className="inline-flex h-7 items-center gap-1 rounded-md border border-border bg-background px-2 font-semibold text-foreground hover:bg-muted"
          >
            − {t("cpr.bChiudiTutti")}
          </button>
        </span>
      </div>
      {(fE || fU) && (
        <div className="mt-2 flex flex-wrap items-center gap-x-5 gap-y-1 rounded-lg border border-amber-300/70 bg-amber-50 px-3 py-1.5 text-[12px] text-foreground dark:border-amber-700/50 dark:bg-amber-950/30">
          {fE && (
            <span>
              <span className={`font-semibold ${TINTA.entrate.num}`}>
                {t("cpr.fEntrateFiltrate")}
              </span>{" "}
              <b className="tabular-nums">{eFil.length}</b> {t("cpr.fVociDi")} {entrateTutte.length}{" "}
              · <b className="tabular-nums">{fmt(sommaCelle(eFil))}</b>
            </span>
          )}
          {fU && (
            <span className="flex flex-wrap items-center gap-x-3">
              <span>
                <span className="font-semibold text-primary">{t("cpr.fUsciteFiltrate")}</span>{" "}
                <b className="tabular-nums">{uFil.length}</b> {t("cpr.fVociDi")}{" "}
                {usciteTutte.length} · <b className="tabular-nums">{fmt(sommaCelle(uFil))}</b>
              </span>
              {COLONNE_USCITE.map((col) => {
                const s = sommaCelle(uFil.filter((u) => u.secchio === col));
                return s !== 0 ? (
                  <span key={col} className={`tabular-nums ${TINTA[col].num}`}>
                    {nomeColonna[col]} {fmt(s)}
                  </span>
                ) : null;
              })}
            </span>
          )}
          <span className="text-[11px] text-muted-foreground">{t("cpr.fNota")}</span>
        </div>
      )}
    </div>
  );
}

/** Pallino colorato di ogni sezione, come le colonne del foglio. */
const PUNTO_SEZIONE: Record<SezioneCassaId, string> = {
  uscite_ora: "bg-rose-600",
  uscite_prossimi: "bg-amber-500",
  entrati: "bg-emerald-700",
  entranti: "bg-emerald-500",
  incassi_periodo: "bg-amber-400",
  incassi_futuri: "bg-sky-500",
  standby_entrate: "bg-slate-400",
  standby2_entrate: "bg-slate-600",
  standby_uscite: "bg-slate-500",
  standby2_uscite: "bg-slate-700",
};

/** "Stampa / esporta voci" (Simone 11/11/2026): le sette sezioni del foglio,
 *  ognuna col numero di voci e il totale, da esportare in CSV o da stampare
 *  (dal riquadro di stampa si salva in PDF); in fondo, tutte insieme. Con i
 *  filtri accesi escono solo le voci filtrate, e la stampa lo scrive. Le
 *  uscite escono sempre fornitore per fornitore, anche con la vista
 *  raggruppata per tipologia o cliente. */
function MenuVoci({
  t,
  entrate,
  uscite,
  limite,
  data,
  filtrate,
}: {
  t: TFn;
  entrate: readonly Cella[];
  uscite: readonly Cella[];
  limite: string;
  data: string;
  filtrate: boolean;
}) {
  const [aperto, setAperto] = useState(false);
  const titoli: Record<SezioneCassaId, string> = {
    uscite_ora: t("cpr.vUsciteOra"),
    uscite_prossimi: `${t("cpr.colUscite")} ${etichettaProssimi(limite)}`,
    entrati: t("cpr.vEntrati"),
    entranti: t("cpr.entranti"),
    incassi_periodo: `${t("cpr.incassiPeriodo")} ${etichettaProssimi(limite)}`,
    incassi_futuri: t("cpr.fattureFuture"),
    standby_entrate: t("cpr.vStandbyEntrate"),
    standby2_entrate: t("cpr.vStandby2Entrate"),
    standby_uscite: t("cpr.vStandbyUscite"),
    standby2_uscite: t("cpr.vStandby2Uscite"),
  };
  const etichette = (): EtichetteStampa => ({
    titolo: t("cpr.vTitolo"),
    sottotitolo: `DR Logistica · ${t("cpr.vSituazione")} ${fmtData(data)} · ${t("cpr.vStampato")} ${new Date().toLocaleString(
      "it-IT",
      { dateStyle: "short", timeStyle: "short" },
    )}${filtrate ? ` · ${t("cpr.vFiltrate")}` : ""}`,
    sezioni: titoli,
    colSezione: t("cpr.vColSezione"),
    colVoce: t("cpr.vColVoce"),
    colDettaglio: t("cpr.vColDettaglio"),
    colData: t("cpr.vColData"),
    colImporto: t("cpr.vColImporto"),
    colTipologia: t("cpr.vColTipologia"),
    colCliente: t("cpr.vColCliente"),
    colPriorita: t("cpr.fPriorita"),
    colNota: t("cpr.vColNota"),
    totale: t("cpr.vTotale"),
    voci: t("cpr.fVoci"),
    si: t("cpr.vSi"),
    nessuna: t("cpr.vNessuna"),
    priorita: { h: t("cpr.prioH"), m: t("cpr.prioM"), l: t("cpr.prioL") },
    logo: `${window.location.origin}/favicon.png`,
  });
  const sezioni: SezioneCassa<Cella>[] = aperto ? sezioniCassa(entrate, uscite) : [];
  const stampa = (lista: readonly SezioneCassa[]) => {
    if (!apriStampa(htmlStampaSezioni(lista, etichette()))) toast.error(t("cpr.vPopup"));
    setAperto(false);
  };
  const csv = (lista: readonly SezioneCassa[], nome: string) => {
    const { testata, righe } = csvSezioni(lista, etichette());
    esportaCsvFile(`cassa-proprieta-${nome}-${data}`, testata, righe);
    setAperto(false);
  };
  const icona =
    "inline-flex h-7 w-7 items-center justify-center rounded-md border border-border text-muted-foreground hover:border-primary hover:bg-primary hover:text-primary-foreground disabled:pointer-events-none disabled:opacity-30";
  const conVoci = sezioni.filter((s) => s.voci.length > 0);
  return (
    <span className="no-print relative">
      <button
        type="button"
        onClick={() => setAperto((v) => !v)}
        aria-expanded={aperto}
        className={`inline-flex items-center gap-2 rounded-lg border px-3 py-1.5 text-sm transition-colors ${aperto ? "border-primary bg-primary text-primary-foreground" : "border-border bg-background text-foreground hover:bg-secondary"}`}
      >
        <Printer className="h-4 w-4" /> {t("cpr.vBottone")}
      </button>
      {aperto && (
        <>
          {/* un clic fuori dal riquadro lo chiude */}
          <div className="fixed inset-0 z-30" onClick={() => setAperto(false)} />
          <div className="absolute right-0 top-full z-40 mt-1.5 w-[460px] max-w-[92vw] rounded-xl border border-border bg-card p-2 text-left shadow-xl">
            <div className="px-2 pb-1.5 pt-1 text-[11px] text-muted-foreground">
              {t("cpr.vIntro")}
              {filtrate && (
                <span className="ml-1 rounded bg-amber-500/15 px-1.5 py-0.5 font-semibold text-amber-800 dark:text-amber-300">
                  {t("cpr.vFiltrate")}
                </span>
              )}
            </div>
            {sezioni.map((s) => (
              <div
                key={s.id}
                className="flex items-center gap-2 rounded-lg px-2 py-1.5 hover:bg-muted/60"
              >
                <span className={`h-2.5 w-2.5 shrink-0 rounded-full ${PUNTO_SEZIONE[s.id]}`} />
                <span className="min-w-0 flex-1 truncate text-[13px] font-medium text-foreground">
                  {titoli[s.id]}
                </span>
                <span className="shrink-0 text-[11.5px] tabular-nums text-muted-foreground">
                  {s.voci.length} {t("cpr.fVoci")} ·{" "}
                  <b className="text-foreground">{fmt(s.totale)}</b>
                </span>
                <button
                  type="button"
                  disabled={!s.voci.length}
                  onClick={() => csv([s], s.id.replace(/_/g, "-"))}
                  title={t("cpr.vCsvTip")}
                  className={icona}
                >
                  <Download className="h-3.5 w-3.5" />
                </button>
                <button
                  type="button"
                  disabled={!s.voci.length}
                  onClick={() => stampa([s])}
                  title={t("cpr.vStampaTip")}
                  className={icona}
                >
                  <Printer className="h-3.5 w-3.5" />
                </button>
              </div>
            ))}
            <div className="mt-1 flex items-center gap-2 border-t border-border px-2 pb-0.5 pt-2">
              <span className="flex-1 text-[13px] font-semibold text-foreground">
                {t("cpr.vTutte")}
              </span>
              <button
                type="button"
                disabled={!conVoci.length}
                onClick={() => csv(conVoci, "voci")}
                title={t("cpr.vCsvTip")}
                className={icona}
              >
                <Download className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                disabled={!conVoci.length}
                onClick={() => stampa(conVoci)}
                title={t("cpr.vStampaTip")}
                className={icona}
              >
                <Printer className="h-3.5 w-3.5" />
              </button>
            </div>
          </div>
        </>
      )}
    </span>
  );
}

function Importo({
  c,
  readOnly,
  onImporto,
  t,
}: {
  c: Cella;
  readOnly: boolean;
  onImporto: (c: Cella, importo: number) => void;
  t: TFn;
}) {
  const [v, setV] = useState<string | null>(null);
  const corretto = Math.abs(c.importo - c.importoOrigine) > 0.005;
  const titolo = corretto ? `${t("cpr.importoOrigine")} ${fmt(c.importoOrigine)}` : c.dettaglio;
  if (readOnly || !c.editabile)
    return (
      <span title={titolo}>
        {fmt(c.importo)}
        {corretto && <span className="ml-0.5 text-[10px] text-muted-foreground">*</span>}
      </span>
    );
  if (v == null)
    return (
      <button
        type="button"
        onClick={() => setV(fmt(c.importo))}
        title={titolo}
        className="w-full text-right underline decoration-dotted decoration-border underline-offset-4 hover:decoration-foreground"
      >
        {fmt(c.importo)}
        {corretto && <span className="ml-0.5 text-[10px] text-muted-foreground">*</span>}
      </button>
    );
  const commit = () => {
    const n = parseNum(v);
    setV(null);
    if (n != null && n >= 0 && Math.abs(n - c.importo) > 0.005)
      onImporto(c, Math.round(n * 100) / 100);
  };
  return (
    <input
      autoFocus
      value={v}
      onChange={(e) => setV(e.target.value)}
      onBlur={commit}
      onKeyDown={(e) => {
        if (e.key === "Enter") commit();
        if (e.key === "Escape") setV(null);
      }}
      className={`${inputCls} w-full text-right`}
    />
  );
}

function Nota({
  c,
  readOnly,
  onNota,
}: {
  c: Cella;
  readOnly: boolean;
  onNota: (c: Cella, nota: string) => void;
}) {
  const [v, setV] = useState<string | null>(null);
  if (readOnly) return <span className="px-3 py-1.5 text-foreground">{c.nota}</span>;
  return (
    <input
      value={v ?? c.nota}
      onChange={(e) => setV(e.target.value)}
      onBlur={() => {
        if (v != null && v.trim() !== c.nota) onNota(c, v.trim());
        setV(null);
      }}
      onKeyDown={(e) => e.key === "Enter" && (e.target as HTMLInputElement).blur()}
      className="w-full bg-transparent px-3 py-1.5 text-[13px] text-foreground focus:bg-background focus:outline-none"
    />
  );
}

function Togli({ onClick, t }: { onClick: () => void; t: TFn }) {
  return (
    <button
      type="button"
      onClick={onClick}
      title={t("cpr.togliTip")}
      className="ml-auto shrink-0 text-muted-foreground opacity-0 group-hover/r:opacity-100 hover:text-status-absent"
    >
      <X className="h-3.5 w-3.5" />
    </button>
  );
}

function Aggiungi({ onClick, t }: { onClick: () => void; t: TFn }) {
  return (
    <button
      type="button"
      onClick={onClick}
      className="inline-flex items-center gap-1 text-[12px] text-muted-foreground hover:text-primary"
    >
      <Plus className="h-3.5 w-3.5" /> {t("cpr.aggiungi")}
    </button>
  );
}

function Ok({ onOk, onNo, t }: { onOk: () => void; onNo: () => void; t: TFn }): ReactNode {
  return (
    <span className="flex shrink-0 items-center gap-1">
      <button
        type="button"
        onClick={onOk}
        className="rounded border border-primary bg-primary px-2 py-0.5 text-[12px] text-primary-foreground"
      >
        {t("common.save")}
      </button>
      <button
        type="button"
        onClick={onNo}
        className="rounded border border-border px-2 py-0.5 text-[12px] hover:bg-muted"
      >
        {t("common.cancel")}
      </button>
    </span>
  );
}

// --- data attesa, priorità, agenda ------------------------------------------
const PRIO_CLS: Record<PrioritaCassa, string> = {
  h: "bg-rose-500 text-white",
  m: "bg-amber-500 text-white",
  l: "bg-emerald-500 text-white",
};
const PRIO_TXT: Record<PrioritaCassa, string> = {
  h: "text-rose-600 dark:text-rose-400",
  m: "text-amber-600 dark:text-amber-400",
  l: "text-emerald-600 dark:text-emerald-400",
};
function etichettaPriorita(p: PrioritaCassa | undefined, t: TFn): string {
  return p === "h"
    ? t("cpr.prioH")
    : p === "m"
      ? t("cpr.prioM")
      : p === "l"
        ? t("cpr.prioL")
        : t("cpr.senzaPriorita");
}

/** "attesa · 31/10": la data in cui il cliente ha detto che paga, cliccabile. */
function DataAttesa({
  c,
  readOnly,
  onData,
  t,
}: {
  c: Cella;
  readOnly: boolean;
  onData: (c: Cella, d: string) => void;
  t: TFn;
}) {
  const [edit, setEdit] = useState(false);
  const base =
    "shrink-0 whitespace-nowrap rounded-full border px-1.5 text-[10px] " +
    (c.dataScelta
      ? "border-emerald-500 bg-emerald-500/10 font-semibold text-emerald-800 dark:text-emerald-200"
      : "border-emerald-300 text-emerald-700 dark:border-emerald-700 dark:text-emerald-300");
  if (readOnly)
    return (
      <span className={base}>
        {t("cpr.attesa")} · {ddmmyy(c.data)}
      </span>
    );
  if (edit)
    return (
      <input
        type="date"
        autoFocus
        defaultValue={c.data}
        onBlur={(e) => {
          setEdit(false);
          if (e.target.value && e.target.value !== c.data) onData(c, e.target.value);
        }}
        onKeyDown={(e) => {
          if (e.key === "Escape") setEdit(false);
          if (e.key === "Enter") (e.target as HTMLInputElement).blur();
        }}
        className={`${inputCls} py-0 text-[11px]`}
      />
    );
  return (
    <button
      type="button"
      onClick={() => setEdit(true)}
      title={t("cpr.dataAttesa")}
      className={base}
    >
      {t("cpr.attesa")} · {ddmmyy(c.data)}
    </button>
  );
}

/** Acconti già incassati sugli entranti del mese: campo sotto il "reale",
 *  nella colonna Reale (Simone 02/11/2026: "possibilità di inserire un
 *  acconto di entrata, che me lo va a scalare dal totale entrante"). */
function Acconti({
  importo,
  readOnly,
  onAcconti,
  t,
}: {
  importo: number;
  readOnly: boolean;
  onAcconti: (importo: number) => void;
  t: TFn;
}) {
  const [testo, setTesto] = useState<string | null>(null);
  if (readOnly)
    return importo > 0 ? (
      <div className="text-[10.5px] text-muted-foreground">
        {t("cpr.acconti")}: −{fmt(importo)}
      </div>
    ) : null;
  return (
    <label
      className="flex items-center justify-end gap-1 text-[10px] uppercase tracking-wider text-muted-foreground"
      title={t("cpr.accontiTip")}
    >
      {t("cpr.acconti")} −
      <input
        value={testo ?? (importo > 0 ? fmt(importo) : "")}
        onChange={(e) => setTesto(e.target.value)}
        onBlur={() => {
          if (testo == null) return;
          const n = testo.trim() ? parseNum(testo) : 0;
          setTesto(null);
          if (n != null && Math.abs(n - importo) > 0.005) onAcconti(Math.abs(n));
        }}
        onKeyDown={(e) => {
          if (e.key === "Enter") (e.target as HTMLInputElement).blur();
          if (e.key === "Escape") setTesto(null);
        }}
        placeholder="0,00"
        className={`${inputCls} w-24 py-0 text-right text-[12px] normal-case tracking-normal`}
      />
    </label>
  );
}

/** Nome della riga: per le righe scritte a mano si rinomina con un clic. */
function NomeRiga({
  c,
  readOnly,
  onRinomina,
  t,
  className,
}: {
  c: Cella;
  readOnly: boolean;
  onRinomina: (c: Cella, nome: string) => void;
  t: TFn;
  className: string;
}) {
  const [edit, setEdit] = useState(false);
  if (!eManuale(c) || readOnly || c.chiave.startsWith("grp|"))
    return (
      <span className={className} title={c.dettaglio}>
        {c.nome}
      </span>
    );
  if (edit)
    return (
      <input
        autoFocus
        defaultValue={c.nome}
        onBlur={(e) => {
          setEdit(false);
          const v = e.target.value.trim();
          if (v && v !== c.nome) onRinomina(c, v);
        }}
        onKeyDown={(e) => {
          if (e.key === "Escape") setEdit(false);
          if (e.key === "Enter") (e.target as HTMLInputElement).blur();
        }}
        className={`${inputCls} w-full py-0 text-[12px]`}
      />
    );
  return (
    <button
      type="button"
      onClick={() => setEdit(true)}
      title={t("cpr.rinomina")}
      className={`${className} text-left underline decoration-dotted decoration-border underline-offset-4 hover:text-primary hover:decoration-primary`}
    >
      {c.nome}
    </button>
  );
}

/** "Entra ora": l'accordo sugli entranti di un cliente (Simone 12/11/2026).
 *  Vuoto = entra tutto; un importo = entra quello e il resto delle sue
 *  fatture attese va in standby; 0 = non entra nulla, tutto in standby. */
function CampoAccordo({
  c,
  valore,
  readOnly,
  onAccordo,
  t,
}: {
  c: Cella;
  valore: number | undefined;
  readOnly: boolean;
  onAccordo: (c: Cella, importo: number | null) => void;
  t: TFn;
}) {
  const [testo, setTesto] = useState<string | null>(null);
  if (readOnly)
    return valore != null ? (
      <span className="text-[12px] tabular-nums text-sky-700 dark:text-sky-300">{fmt(valore)}</span>
    ) : null;
  return (
    <input
      value={testo ?? (valore != null ? fmt(valore) : "")}
      onChange={(e) => setTesto(e.target.value)}
      onBlur={() => {
        if (testo == null) return;
        const pulito = testo.trim();
        setTesto(null);
        if (!pulito) {
          if (valore != null) onAccordo(c, null);
          return;
        }
        const n = parseNum(pulito);
        if (n != null && n >= 0 && (valore == null || Math.abs(n - valore) > 0.005))
          onAccordo(c, n);
      }}
      onKeyDown={(e) => {
        if (e.key === "Enter") (e.target as HTMLInputElement).blur();
        if (e.key === "Escape") setTesto(null);
      }}
      placeholder={t("cpr.accordoTutto")}
      title={t("cpr.accordoTip")}
      className={`h-8 w-full min-w-[124px] rounded-md border bg-background px-2 text-right text-[14px] tabular-nums focus:outline-none focus:ring-2 focus:ring-primary/40 ${valore != null ? "border-sky-500 font-semibold text-sky-700 dark:text-sky-300" : "border-border/70 text-foreground placeholder:text-muted-foreground/50"}`}
    />
  );
}

/** Entrata attesa: in "Standby 2" (messa da parte a mano: non la
 *  incasseremo, non conta) o di nuovo tra le entranti. Sulle righe dello
 *  Standby (il resto di un accordo) il pulsante manda nello Standby 2. */
function ToggleStandby({
  c,
  onParcheggia,
  t,
}: {
  c: Cella;
  onParcheggia: (c: Cella, on: boolean) => void;
  t: TFn;
}) {
  const inStandby2 = c.parcheggiata && !c.daAccordo;
  return (
    <button
      type="button"
      onClick={() => onParcheggia(c, !inStandby2)}
      title={inStandby2 ? t("cpr.riattivaEntrata") : t("cpr.parcheggiaEntrata")}
      className={`shrink-0 rounded border px-1.5 text-[9px] font-bold uppercase ${inStandby2 ? "border-emerald-500 bg-emerald-500/10 text-emerald-700 hover:bg-emerald-500/20 dark:text-emerald-300" : "border-slate-400 bg-slate-500/10 text-slate-700 hover:bg-slate-500/20 dark:text-slate-200"}`}
    >
      {inStandby2 ? `↩ ${t("cpr.entranti")}` : `⏸ ${t("cpr.colStandby2")}`}
    </button>
  );
}

/** Pallino di priorità in Note2: clic per passare bassa → media → alta → nessuna. */
function Priorita({
  c,
  readOnly,
  onPriorita,
  t,
}: {
  c: Cella;
  readOnly: boolean;
  onPriorita: (c: Cella, p: PrioritaCassa | undefined) => void;
  t: TFn;
}) {
  const p = c.priorita;
  const next: PrioritaCassa | undefined =
    p === undefined ? "l" : p === "l" ? "m" : p === "m" ? "h" : undefined;
  const cls = p
    ? PRIO_CLS[p]
    : "border border-dashed border-border text-muted-foreground opacity-0 group-hover/r:opacity-100";
  if (readOnly)
    return p ? (
      <span className={`mr-1 rounded px-1 text-[10px] font-bold uppercase ${PRIO_CLS[p]}`}>
        {p}
      </span>
    ) : null;
  return (
    <button
      type="button"
      onClick={() => onPriorita(c, next)}
      title={`${t("cpr.priorita")}: ${etichettaPriorita(p, t)}`}
      className={`mr-1 h-5 w-5 shrink-0 rounded text-[10px] font-bold uppercase ${cls}`}
    >
      {p ?? "·"}
    </button>
  );
}

function AgendaBox({
  t,
  voci,
  onAggiungi,
  onToggle,
  onElimina,
  onTogliRiga,
}: {
  t: TFn;
  voci: readonly VoceAgendaVista[];
  onAggiungi: (testo: string, p: PrioritaCassa, scad?: string) => void;
  onToggle: (id: string) => void;
  onElimina: (id: string) => void;
  onTogliRiga: (chiave: string) => void;
}) {
  const [testo, setTesto] = useState("");
  const [p, setP] = useState<PrioritaCassa>("m");
  const [scad, setScad] = useState("");
  const invia = () => {
    if (!testo.trim()) return;
    onAggiungi(testo.trim(), p, scad || undefined);
    setTesto("");
    setScad("");
  };
  const aperte = voci.filter((v) => !v.fatta);
  const conta = (q: PrioritaCassa) => aperte.filter((v) => v.p === q).length;
  return (
    <div className="rounded-2xl border border-border bg-card p-4 shadow-[var(--shadow-card)]">
      <div className="mb-2 flex items-center gap-2 text-[13px] font-semibold text-foreground">
        <ListTodo className="h-4 w-4 text-primary" /> {t("cpr.agenda")}
        <span className="ml-auto flex items-center gap-1 text-[11px] font-normal">
          {(["h", "m", "l"] as const).map((q) => (
            <span key={q} className={`rounded px-1.5 ${PRIO_CLS[q]}`}>
              {q.toUpperCase()} {conta(q)}
            </span>
          ))}
        </span>
      </div>
      <div className="mb-3 flex flex-wrap items-center gap-2">
        <input
          value={testo}
          onChange={(e) => setTesto(e.target.value)}
          onKeyDown={(e) => e.key === "Enter" && invia()}
          placeholder={t("cpr.nuovaVoce")}
          className={`${inputCls} min-w-[180px] flex-1`}
        />
        <span className="flex overflow-hidden rounded-lg border border-border text-[11px] font-bold uppercase">
          {(["l", "m", "h"] as const).map((q) => (
            <button
              key={q}
              type="button"
              onClick={() => setP(q)}
              title={etichettaPriorita(q, t)}
              className={`px-2 py-1 ${p === q ? PRIO_CLS[q] : "text-muted-foreground hover:bg-muted"}`}
            >
              {q}
            </button>
          ))}
        </span>
        <input
          type="date"
          value={scad}
          onChange={(e) => setScad(e.target.value)}
          className={inputCls}
        />
        <button
          type="button"
          onClick={invia}
          className="inline-flex items-center gap-1 rounded-lg border border-primary bg-primary px-2.5 py-1 text-[12px] text-primary-foreground"
        >
          <Plus className="h-3.5 w-3.5" /> {t("cpr.aggiungi")}
        </button>
      </div>
      {voci.length === 0 ? (
        <p className="text-[12px] text-muted-foreground">{t("cpr.agendaVuota")}</p>
      ) : (
        <ul className="space-y-1">
          {voci.map((v) => (
            <li
              key={v.id}
              className={`group/a flex items-start gap-2 rounded-lg border-l-4 px-2 py-1 text-[13px] ${
                v.p === "h"
                  ? "border-rose-500 bg-rose-500/5"
                  : v.p === "m"
                    ? "border-amber-500 bg-amber-500/5"
                    : "border-emerald-500 bg-emerald-500/5"
              } ${v.fatta ? "opacity-50" : ""}`}
            >
              {v.rigaChiave ? (
                <span
                  className={`mt-0.5 rounded px-1 text-[10px] font-bold uppercase ${PRIO_CLS[v.p]}`}
                >
                  {v.p}
                </span>
              ) : (
                <input
                  type="checkbox"
                  checked={v.fatta}
                  onChange={() => onToggle(v.id)}
                  title={t("cpr.fatta")}
                  className="mt-1"
                />
              )}
              <span className={`flex-1 ${v.fatta ? "line-through" : "text-foreground"}`}>
                {v.testo}
                {v.riga && (
                  <span className="ml-1 text-[11px] text-muted-foreground">
                    · {v.riga} · {t("cpr.rigaAgenda")}
                  </span>
                )}
                {v.data && (
                  <span
                    className={`ml-1 text-[11px] ${!v.fatta && v.data < oggiISO() ? PRIO_TXT.h : "text-muted-foreground"}`}
                  >
                    {ddmm(v.data)}
                  </span>
                )}
              </span>
              <button
                type="button"
                onClick={() => (v.rigaChiave ? onTogliRiga(v.rigaChiave) : onElimina(v.id))}
                className="text-muted-foreground opacity-0 hover:text-status-absent group-hover/a:opacity-100"
                title={t("common.delete")}
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}

/** Come sono state scelte le fatture di un incasso riconosciuto dalla banca. */
/** Il nome di una riga come va scritto nel registro delle modifiche. */
function nomeRegistro(r: RigaCassa): string {
  const nome = r.controparte;
  if (r.tipo === "stipendi")
    return `${nome} · ${r.descrizione.replace(/^stima · /, "").split(" · ")[0]}`;
  if (r.tipo === "attiva") return `${nome} · scad. ${ddmm(r.scadenza)}`;
  if (r.tipo === "passiva" && r.stima) return `${nome} · stima`;
  if (r.tipo === "fiscale" && r.chiave.startsWith("fiscg|")) {
    const mese = r.chiave.split("|")[1] ?? "";
    return /^\d{4}-\d{2}$/.test(mese) ? `${nome} · ${etichettaMeseCassa(mese)}` : nome;
  }
  return nome;
}

const COSA_REGISTRO = {
  importo: "cpr.regImporto",
  colonna: "cpr.regColonna",
  divisione: "cpr.regDivisione",
  standby: "cpr.regStandby",
  nota: "cpr.regNota",
  nome: "cpr.regNome",
  data: "cpr.regData",
  priorita: "cpr.regPriorita",
  tolta: "cpr.regTolta",
  rimessa: "cpr.regRimessa",
  aggiunta: "cpr.regAggiunta",
  eliminata: "cpr.regEliminata",
  ogniMese: "cpr.regOgniMese",
  aggancioNo: "cpr.regAggancioNo",
  aggancioSi: "cpr.regAggancioSi",
  compensazioneNo: "cpr.regCompNo",
  compensazioneSi: "cpr.regCompSi",
  entraOra: "cpr.regEntraOra",
  periodo: "cpr.regPeriodo",
  fotoSalvata: "cpr.regFotoSalvata",
  fotoEliminata: "cpr.regFotoEliminata",
  altre: "cpr.regAltre",
} as const satisfies Record<CosaRegistroCassa, string>;
const COLONNA_REGISTRO = {
  ora: "cpr.regColOra",
  prossimi: "cpr.regColProssimi",
  standby: "cpr.regColStandby",
  standby2: "cpr.regColStandby2",
  entrata: "cpr.regColEntrata",
} as const;
const PRIORITA_REGISTRO = {
  h: "cpr.regPrioAlta",
  m: "cpr.regPrioMedia",
  l: "cpr.regPrioBassa",
} as const;
/** Le cose che nel registro portano un importo. */
const REGISTRO_IMPORTI: ReadonlySet<CosaRegistroCassa> = new Set<CosaRegistroCassa>([
  "importo",
  "entraOra",
  "tolta",
  "rimessa",
  "aggiunta",
  "eliminata",
  "aggancioNo",
  "aggancioSi",
  "compensazioneNo",
  "compensazioneSi",
]);

/** Un valore del registro, scritto come si legge nel foglio. */
function colonnaRegistro(codice: string, colProssimi: string, t: TFn): string {
  if (codice === "prossimi" && colProssimi) return colProssimi;
  return codice in COLONNA_REGISTRO
    ? t(COLONNA_REGISTRO[codice as keyof typeof COLONNA_REGISTRO])
    : codice;
}
function valoreRegistro(
  cosa: CosaRegistroCassa,
  v: string | undefined,
  colProssimi: string,
  t: TFn,
): string {
  const colonna = (codice: string) => colonnaRegistro(codice, colProssimi, t);
  if (REGISTRO_IMPORTI.has(cosa)) {
    if (!v) return cosa === "entraOra" ? t("cpr.regNessuno") : "";
    if (v.startsWith("=")) {
      const n = Number(v.slice(1));
      return v.length > 1 && Number.isFinite(n)
        ? `${fmt(n)} · ${t("cpr.regCalcolato")}`
        : t("cpr.regCalcolato");
    }
    const n = Number(v);
    return Number.isFinite(n) ? fmt(n) : v;
  }
  if (cosa === "colonna") {
    if (!v) return "";
    if (!v.startsWith("=")) return colonna(v);
    const auto = v.slice(1);
    return auto ? `${colonna(auto)} · ${t("cpr.regAutomatica")}` : t("cpr.regAutomatica");
  }
  // La divisione tra le colonne: "ora:8000|prossimi:10029.26".
  if (cosa === "divisione") {
    if (!v) return t("cpr.regIntera");
    return v
      .split("|")
      .map((pezzo) => {
        const [col, n] = pezzo.split(":");
        return `${colonna(col)} ${fmt(Number(n) || 0)}`;
      })
      .join(" · ");
  }
  if (cosa === "standby") return v ? t("cpr.regColStandby2") : t("cpr.regEntranti");
  if (cosa === "data") return v ? ddmmyy(v) : "";
  if (cosa === "priorita")
    return v && v in PRIORITA_REGISTRO
      ? t(PRIORITA_REGISTRO[v as keyof typeof PRIORITA_REGISTRO])
      : "";
  if (cosa === "ogniMese") return v ? t("cpr.regSi") : t("cpr.regNo");
  return v ?? "";
}

const quandoRegistro = (iso: string | undefined): string => {
  if (!iso) return "";
  const d = new Date(iso);
  return Number.isNaN(d.getTime())
    ? ""
    : d.toLocaleString("it-IT", {
        day: "2-digit",
        month: "2-digit",
        year: "2-digit",
        hour: "2-digit",
        minute: "2-digit",
      });
};

/** REGISTRO DELLE MODIFICHE (1.131.0, Simone 18/12/2026): chi ha cambiato
 *  cosa sul foglio, dalla più recente. Chiuso è una riga sola con l'ultimo
 *  salvataggio; aperto è una tabella, un blocco per salvataggio. */
function RegistroCassa({
  voci,
  ultimoIl,
  ultimoDa,
  colProssimi,
  t,
}: {
  voci: readonly VoceRegistroCassa[];
  ultimoIl?: string;
  ultimoDa?: string;
  /** Il nome della colonna del periodo dopo, come nel foglio ("1-15 gen"). */
  colProssimi: string;
  t: TFn;
}) {
  const [aperto, setAperto] = useState(false);
  const [tutte, setTutte] = useState(false);
  const [cerca, setCerca] = useState("");
  const filtrate = useMemo(() => {
    const q = cerca.trim().toLowerCase();
    return q ? voci.filter((v) => `${v.riga} ${v.da}`.toLowerCase().includes(q)) : [...voci];
  }, [voci, cerca]);
  const LIMITE = 80;
  const mostrate = tutte ? filtrate : filtrate.slice(0, LIMITE);
  // Un blocco per salvataggio: stessa ora e stessa persona.
  let blocco = 0;
  const righe = mostrate.map((v, i) => {
    const prec = mostrate[i - 1];
    const nuovo = !prec || prec.il !== v.il || prec.da !== v.da;
    if (nuovo) blocco++;
    return { v, nuovo, pari: blocco % 2 === 0 };
  });
  return (
    <div className="no-print border-t border-border">
      <button
        type="button"
        onClick={() => setAperto((a) => !a)}
        aria-expanded={aperto}
        className="flex w-full items-center gap-2 px-3 py-2 text-left text-[12px] hover:bg-muted/50"
      >
        <History className="h-3.5 w-3.5 shrink-0 text-indigo-600 dark:text-indigo-400" />
        <span className="font-semibold text-foreground">{t("cpr.registro")}</span>
        <span className="rounded-full bg-indigo-100 px-1.5 text-[10.5px] font-bold tabular-nums text-indigo-800 dark:bg-indigo-900/50 dark:text-indigo-200">
          {voci.length}
        </span>
        {ultimoIl && (
          <span className="truncate text-muted-foreground">
            {t("cpr.regUltimo")} {quandoRegistro(ultimoIl)}
            {ultimoDa ? ` · ${ultimoDa}` : ""}
          </span>
        )}
        <ChevronDown
          className={`ml-auto h-3.5 w-3.5 shrink-0 text-muted-foreground transition-transform ${aperto ? "rotate-180" : ""}`}
        />
      </button>
      {aperto && (
        <div className="px-3 pb-3">
          <div className="mb-2 flex flex-wrap items-center gap-x-3 gap-y-1">
            <input
              value={cerca}
              onChange={(e) => setCerca(e.target.value)}
              placeholder={t("cpr.regCerca")}
              className={`${inputCls} w-64 text-[12.5px]`}
            />
            <span className="text-[11px] text-muted-foreground">{t("cpr.regSpiega")}</span>
          </div>
          {voci.length === 0 ? (
            <p className="rounded-xl border border-dashed border-border px-3 py-4 text-[12.5px] text-muted-foreground">
              {t("cpr.regVuoto")}
            </p>
          ) : (
            <div className="overflow-x-auto rounded-xl border border-border">
              <table className="w-full min-w-[860px] border-collapse text-[12.5px]">
                <thead>
                  <tr className="bg-indigo-700 text-left text-[10.5px] uppercase tracking-wider text-white">
                    <th className="px-3 py-1.5 font-semibold">{t("cpr.regQuando")}</th>
                    <th className="px-3 py-1.5 font-semibold">{t("cpr.regChi")}</th>
                    <th className="px-3 py-1.5 font-semibold">{t("cpr.regRiga")}</th>
                    <th className="px-3 py-1.5 font-semibold">{t("cpr.regCosa")}</th>
                    <th className="px-3 py-1.5 text-right font-semibold">{t("cpr.regPrima")}</th>
                    <th className="px-3 py-1.5 text-right font-semibold">{t("cpr.regDopo")}</th>
                  </tr>
                </thead>
                <tbody>
                  {righe.map(({ v, nuovo, pari }, i) => {
                    const prima = valoreRegistro(v.cosa, v.prima, colProssimi, t);
                    const dopo = valoreRegistro(v.cosa, v.dopo, colProssimi, t);
                    const col = v.col ? colonnaRegistro(v.col, colProssimi, t) : "";
                    return (
                      <tr
                        key={`${v.il}|${i}`}
                        className={`${pari ? "bg-muted/40" : ""} ${nuovo ? "border-t border-border" : ""}`}
                      >
                        <td className="whitespace-nowrap px-3 py-1 tabular-nums text-muted-foreground">
                          {nuovo ? quandoRegistro(v.il) : ""}
                        </td>
                        <td className="whitespace-nowrap px-3 py-1 font-medium text-foreground">
                          {nuovo ? v.da : ""}
                        </td>
                        <td
                          className="max-w-[320px] truncate px-3 py-1 text-foreground"
                          title={v.riga}
                        >
                          {v.riga}
                        </td>
                        <td className="whitespace-nowrap px-3 py-1 text-muted-foreground">
                          {t(COSA_REGISTRO[v.cosa] ?? "cpr.regAltre")}
                          {col ? ` · ${col}` : ""}
                        </td>
                        <td
                          className="max-w-[240px] truncate px-3 py-1 text-right tabular-nums text-muted-foreground"
                          title={prima}
                        >
                          {prima || "—"}
                        </td>
                        <td
                          className="max-w-[240px] truncate px-3 py-1 text-right font-semibold tabular-nums text-foreground"
                          title={dopo}
                        >
                          {dopo || "—"}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}
          {!tutte && filtrate.length > LIMITE && (
            <button
              type="button"
              onClick={() => setTutte(true)}
              className="mt-2 text-[12px] text-primary underline decoration-dotted underline-offset-4"
            >
              {t("cpr.regTutte")} ({filtrate.length})
            </button>
          )}
        </div>
      )}
    </div>
  );
}

const CRITERIO_INCASSO = {
  importo: "cpr.incPerImporto",
  numero: "cpr.incPerNumero",
  competenza: "cpr.incPerCompetenza",
  vecchie: "cpr.incPerVecchie",
} as const;

/** La catena del conto di una società in una riga, per i suggerimenti. */
const catenaPosizione = (p: PosizioneCassa, t: TFn) =>
  `${t("cpr.posFatture")} ${fmt(p.fatture)} − ${t("cpr.compensazione")} ${fmt(p.compensazione)} = ${t("cpr.posResiduo")} ${fmt(p.residuo)} · ${t("cpr.colAccordo")} ${fmt(p.entra)}${p.resta > 0.005 ? ` · ${t("cpr.posResta")} ${fmt(p.resta)}` : ""}`;

/** ACCORDI E COMPENSAZIONI (1.119.0, Simone 16/11/2026: "quando metto un
 *  accordo deve ragionare sul movimento delle compensazioni e del debito
 *  residuo"). Il conto società per società, per chi ha un accordo o una
 *  compensazione: fatture attese − compensazione = debito residuo; di
 *  quello, quanto entra ora e quanto resta da incassare più avanti. Prende
 *  il posto della riga di testo: le fatture coperte da una compensazione
 *  uscivano dal foglio senza che si leggesse il perché. */
export function PannelloPosizioni({
  posizioni,
  readOnly,
  onEscludi,
  onTogliAccordo,
  onApriCliente,
  onApriFornitore,
  t,
}: {
  posizioni: readonly PosizioneCassa[];
  readOnly: boolean;
  /** La × su una compensazione: true la esclude dal conto, false la rimette. */
  onEscludi: (chiave: string, escludi: boolean) => void;
  /** Toglie un accordo rimasto senza fatture attese. */
  onTogliAccordo: (chiaveControparte: string) => void;
  onApriCliente: (nome: string) => void;
  onApriFornitore?: (nome: string) => void;
  t: TFn;
}) {
  const [aperto, setAperto] = useState(true);
  const somma = (f: (p: PosizioneCassa) => number) =>
    Math.round(posizioni.reduce((s, p) => s + f(p), 0) * 100) / 100;
  const tot = {
    fatture: somma((p) => p.fatture),
    compensazione: somma((p) => p.compensazione),
    residuo: somma((p) => p.residuo),
    entra: somma((p) => p.entra),
    resta: somma((p) => p.resta),
    daDare: somma((p) => p.daDare),
  };
  const thBase =
    "px-3 py-1.5 text-[10.5px] font-semibold uppercase tracking-wide whitespace-nowrap";
  const th = `${thBase} text-right`;
  const td = "px-3 py-1.5 text-right tabular-nums whitespace-nowrap";
  const vuoto = <span className="text-muted-foreground/50">—</span>;
  const bottoncino =
    "rounded px-1 text-muted-foreground hover:bg-muted hover:text-rose-600 focus:outline-none focus:ring-1 focus:ring-primary/40";
  return (
    <div className="border-t border-border">
      <div className="flex flex-wrap items-center gap-x-3 gap-y-1 bg-sky-50 px-3 py-2 text-sky-950 dark:bg-sky-950/40 dark:text-sky-100">
        <PiuMeno aperto={aperto} onClick={() => setAperto((v) => !v)} t={t} />
        <span className="text-[12px] font-semibold uppercase tracking-wide">
          {t("cpr.posTitolo")}
        </span>
        <span className="text-[11px] opacity-75">
          {posizioni.length} {t("cpr.posSocieta")} · {t("cpr.posDesc")}
        </span>
        {!aperto && (
          <span className="ml-auto text-[12px] tabular-nums">
            {t("cpr.colAccordo")} <b>{fmt(tot.entra)}</b> · {t("cpr.posResta")}{" "}
            <b>{fmt(tot.resta)}</b>
          </span>
        )}
      </div>
      {aperto && (
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-[12.5px]">
            <thead>
              <tr className="border-b border-border bg-muted/50 text-muted-foreground">
                <th className={`${thBase} text-left`}>{t("cpr.posColSocieta")}</th>
                <th className={th}>{t("cpr.posFatture")}</th>
                <th className={`${th} text-rose-700 dark:text-rose-300`}>− {t("cpr.posComp")}</th>
                <th className={`${th} text-foreground`}>= {t("cpr.posResiduo")}</th>
                <th className={`${th} text-sky-700 dark:text-sky-300`}>{t("cpr.colAccordo")}</th>
                <th className={`${th} text-slate-600 dark:text-slate-300`}>{t("cpr.posResta")}</th>
              </tr>
            </thead>
            <tbody>
              {posizioni.map((p) => {
                const soloComp = p.chiave.startsWith("comp:");
                const haFatture = p.fatture > 0.005;
                const senzaNulla = !haFatture && !p.compensazioni.length;
                return (
                  <tr key={p.chiave} className="border-b border-border/50 hover:bg-primary/5">
                    <td className="px-3 py-1.5">
                      <span className="flex flex-wrap items-center gap-x-2 gap-y-0.5">
                        <button
                          type="button"
                          onClick={() =>
                            soloComp ? onApriFornitore?.(p.nome) : onApriCliente(p.nome)
                          }
                          title={t(soloComp ? "cpr.apriFornitore" : "cpr.apriCliente")}
                          className={`max-w-[280px] truncate font-medium ${LINK_CLS}`}
                        >
                          {p.nome}
                        </button>
                        {p.accordo != null && (
                          <span className="rounded bg-sky-600 px-1 text-[9px] font-bold uppercase text-white">
                            {t("cpr.accordo")}
                          </span>
                        )}
                        {p.documenti > 0 && (
                          <span className="text-[10.5px] text-muted-foreground">
                            {p.documenti} {t("cpr.fattureBreve")}
                          </span>
                        )}
                        {senzaNulla && (
                          <span className="text-[10.5px] italic text-muted-foreground">
                            {t("cpr.posSenzaFatture")}
                          </span>
                        )}
                        {senzaNulla && p.accordo != null && !readOnly && (
                          <button
                            type="button"
                            onClick={() => onTogliAccordo(p.chiave)}
                            title={t("cpr.posTogliAccordo")}
                            className={bottoncino}
                          >
                            ×
                          </button>
                        )}
                        {p.daDare > 0.005 && (
                          <span
                            className="rounded border border-amber-500 bg-amber-50 px-1.5 text-[10.5px] font-semibold text-amber-800 dark:bg-amber-950/40 dark:text-amber-200"
                            title={t("cpr.posDaDareTip")}
                          >
                            {t("cpr.posDaDare")} {fmt(p.daDare)}
                          </span>
                        )}
                        {p.giaInBanca > 0.005 && (
                          <span
                            className="rounded border border-emerald-500 bg-emerald-50 px-1.5 text-[10.5px] font-semibold text-emerald-800 dark:bg-emerald-950/40 dark:text-emerald-200"
                            title={t("cpr.posInBancaTip")}
                          >
                            {t("cpr.posInBanca")} {fmt(p.giaInBanca)}
                          </span>
                        )}
                      </span>
                    </td>
                    <td className={td}>{haFatture ? fmt(p.fatture) : vuoto}</td>
                    <td className={`${td} text-rose-700 dark:text-rose-300`}>
                      <span className="inline-flex items-center justify-end gap-1">
                        {p.compensazione > 0.005
                          ? `− ${fmt(p.compensazione)}`
                          : p.compensazioni.some((c) => c.esclusa)
                            ? null
                            : vuoto}
                        {p.compensazioni.map((c) => (
                          <span
                            key={c.chiave}
                            className="inline-flex items-center gap-1"
                            title={`${c.fornitore} · ${c.documenti} ${t("cpr.fattureBreve")} ${c.numeri}`}
                          >
                            {c.esclusa && (
                              <span className="text-muted-foreground">
                                <span className="line-through">{fmt(c.importo)}</span>{" "}
                                <span className="text-[10px]">{t("cpr.compEsclusa")}</span>
                              </span>
                            )}
                            {!readOnly && (
                              <button
                                type="button"
                                onClick={() => onEscludi(c.chiave, !c.esclusa)}
                                title={t(c.esclusa ? "cpr.compRimettiTip" : "cpr.compEscludiTip")}
                                className={bottoncino}
                              >
                                {c.esclusa ? "↩" : "×"}
                              </button>
                            )}
                          </span>
                        ))}
                      </span>
                    </td>
                    <td className={`${td} font-semibold text-foreground`}>
                      {haFatture ? fmt(p.residuo) : vuoto}
                    </td>
                    <td
                      className={`${td} ${p.accordo != null ? "font-semibold text-sky-700 dark:text-sky-300" : "text-foreground"}`}
                    >
                      {haFatture && p.accordo == null && p.entra <= 0.005 ? (
                        // tutto compensato e nessun accordo: non entra nulla
                        vuoto
                      ) : haFatture ? (
                        <>
                          {fmt(p.entra)}
                          {p.accordo == null && (
                            <span className="ml-1 text-[10px] font-normal text-muted-foreground">
                              {t("cpr.accordoTutto")}
                            </span>
                          )}
                          {p.accordo != null && p.accordo > p.entra + 0.005 && (
                            <span
                              className="ml-1 text-[10px] font-normal text-muted-foreground"
                              title={t(
                                p.accordoArrivato > 0.005
                                  ? "cpr.posArrivatiTip"
                                  : "cpr.posAccordoAltoTip",
                              )}
                            >
                              ({t("cpr.accordo")} {fmt(p.accordo)}
                              {p.accordoArrivato > 0.005
                                ? ` − ${t("cpr.posArrivati")} ${fmt(p.accordoArrivato)}`
                                : ""}
                              )
                            </span>
                          )}
                        </>
                      ) : p.accordo != null ? (
                        <span className="font-normal text-muted-foreground">{fmt(p.accordo)}</span>
                      ) : (
                        vuoto
                      )}
                    </td>
                    <td className={`${td} text-slate-700 dark:text-slate-200`}>
                      {p.resta > 0.005 ? fmt(p.resta) : vuoto}
                    </td>
                  </tr>
                );
              })}
            </tbody>
            <tfoot>
              <tr className="border-t-2 border-border bg-muted/40 font-semibold">
                <td className="px-3 py-2">
                  <span className="text-[11px] uppercase tracking-wide">{t("cpr.posTotale")}</span>
                  {tot.daDare > 0.005 && (
                    <span className="ml-2 text-[11px] font-normal text-amber-800 dark:text-amber-200">
                      {t("cpr.posDaDare")} {fmt(tot.daDare)}
                    </span>
                  )}
                </td>
                <td className={td}>{fmt(tot.fatture)}</td>
                <td className={`${td} text-rose-700 dark:text-rose-300`}>
                  {tot.compensazione > 0.005 ? `− ${fmt(tot.compensazione)}` : vuoto}
                </td>
                <td className={`${td} text-[13.5px] text-foreground`}>{fmt(tot.residuo)}</td>
                <td className={`${td} text-[13.5px] text-sky-700 dark:text-sky-300`}>
                  {fmt(tot.entra)}
                </td>
                <td className={`${td} text-[13.5px] text-slate-700 dark:text-slate-200`}>
                  {fmt(tot.resta)}
                </td>
              </tr>
            </tfoot>
          </table>
          <p className="px-3 py-1.5 text-[11px] text-muted-foreground">{t("cpr.posNota")}</p>
        </div>
      )}
    </div>
  );
}
