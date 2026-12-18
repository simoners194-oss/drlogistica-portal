// DR Portal — Finanza → scheda "Utenze telefoniche" (Simone 18/12/2026:
// "mi prepari una pagina con le utenze telefoniche", da mettere sul portale).
// Il foglio Excel dell'ufficio, riga per riga e con le stesse colonne, diviso
// in quattro blocchi: linee attive, numeri non attivi che pagano solo la
// rata di attivazione, telefoni a rate, linea fissa. L'elenco si carica
// incollando la tabella copiata da Excel; da qui si correggono solo chi usa
// il numero e le note. Numeri e nomi stanno nell'archivio del sito
// (FinanzaData/utenze.json), mai nel codice.
import { useEffect, useMemo, useState, type ReactNode } from "react";
import { toast } from "sonner";
import { ClipboardPaste, Loader2, Pencil, Smartphone, TriangleAlert } from "lucide-react";
import { useLang } from "@/lib/i18n";
import { EsportaStampa } from "@/components/EsportaStampa";
import { SelectVocab } from "@/components/SchedaFornitore";
import {
  MAX_NOTA,
  MAX_PERIODO,
  MAX_SEDE,
  MAX_UTENTE,
  SEDI_UTENZE,
  emptyUtenzeDb,
  leggiIncolla,
  numeroLeggibile,
  rataFinita,
  totaliUtenze,
  type ModificaUtenze,
  type RigaUtenza,
  type TipoUtenza,
  type UtenzeDb,
} from "@/lib/utenze-logic";
import { spUtenzeGet, spUtenzeModifica } from "@/lib/utenze.functions";

const fmt = (n: number) =>
  n.toLocaleString("it-IT", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const dataOra = (iso?: string) => {
  if (!iso) return "";
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return "";
  return `${d.toLocaleDateString("it-IT", { day: "2-digit", month: "2-digit", year: "numeric" })} ${d.toLocaleTimeString("it-IT", { hour: "2-digit", minute: "2-digit" })}`;
};

/** I quattro blocchi, nell'ordine del foglio. Stesse colonne e stesse
 *  larghezze in tutti: le cifre stanno in colonna da un blocco all'altro. */
const BLOCCHI = [
  { tipo: "attiva", testa: "bg-sky-700", titolo: "ut.b.attiva", sotto: "ut.b.attivaSotto" },
  {
    tipo: "nonAttiva",
    testa: "bg-slate-600",
    titolo: "ut.b.nonAttiva",
    sotto: "ut.b.nonAttivaSotto",
  },
  { tipo: "apparati", testa: "bg-teal-700", titolo: "ut.b.apparati", sotto: "ut.b.apparatiSotto" },
  { tipo: "fisso", testa: "bg-indigo-700", titolo: "ut.b.fisso", sotto: "ut.b.fissoSotto" },
] as const satisfies readonly { tipo: TipoUtenza; testa: string; titolo: string; sotto: string }[];

const campo =
  "w-full rounded-lg border border-border bg-background px-3 py-2 text-sm text-foreground outline-none focus:border-primary";

function Finestra({
  titolo,
  sopra,
  larga,
  onChiudi,
  children,
}: {
  titolo: string;
  sopra?: string;
  larga?: boolean;
  onChiudi: () => void;
  children: ReactNode;
}) {
  const { t } = useLang();
  useEffect(() => {
    const tasto = (e: KeyboardEvent) => {
      if (e.key === "Escape") onChiudi();
    };
    window.addEventListener("keydown", tasto);
    return () => window.removeEventListener("keydown", tasto);
  }, [onChiudi]);
  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4"
      onClick={onChiudi}
    >
      <div
        className={`max-h-[90vh] w-full overflow-y-auto rounded-2xl border border-border bg-card shadow-xl ${larga ? "max-w-3xl" : "max-w-lg"}`}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center gap-3 rounded-t-2xl bg-slate-800 px-5 py-3 text-white">
          <div className="min-w-0">
            {sopra && (
              <div className="text-[10px] font-medium uppercase tracking-wider opacity-70">
                {sopra}
              </div>
            )}
            <div className="truncate text-lg font-bold leading-tight">{titolo}</div>
          </div>
          <button
            type="button"
            onClick={onChiudi}
            className="ml-auto rounded-lg border border-white/30 px-2.5 py-1 text-xs hover:bg-white/10"
          >
            {t("common.close")}
          </button>
        </div>
        <div className="p-5">{children}</div>
      </div>
    </div>
  );
}

/** Chi usa il numero, la sede e le due note: le uniche cose che si scrivono da qui. */
function RigaFinestra({
  riga,
  sedi,
  salvando,
  onSalva,
  onChiudi,
}: {
  riga: RigaUtenza;
  sedi: readonly string[];
  salvando: boolean;
  onSalva: (utente: string, sede: string, nota: string, nota2: string) => void;
  onChiudi: () => void;
}) {
  const { t } = useLang();
  const [utente, setUtente] = useState(riga.utente);
  const [sede, setSede] = useState(riga.sede);
  const [nota, setNota] = useState(riga.nota);
  const [nota2, setNota2] = useState(riga.nota2);
  const etichetta = "mb-1 block text-[11px] font-semibold uppercase text-muted-foreground";
  return (
    <Finestra titolo={numeroLeggibile(riga)} sopra={t("ut.modificaTitolo")} onChiudi={onChiudi}>
      <form
        className="space-y-3"
        onSubmit={(e) => {
          e.preventDefault();
          onSalva(utente, sede.trim(), nota, nota2);
        }}
      >
        {riga.tipo !== "apparati" && (
          <label className="block">
            <span className={etichetta}>{t("ut.colUtente")}</span>
            <input
              autoFocus
              value={utente}
              maxLength={MAX_UTENTE}
              onChange={(e) => setUtente(e.target.value)}
              placeholder={t("ut.utentePh")}
              className={campo}
            />
          </label>
        )}
        {riga.tipo !== "apparati" && (
          <div>
            <span className={etichetta}>{t("ut.colSede")}</span>
            <SelectVocab
              value={sede}
              opzioni={sedi}
              placeholder={t("ut.sedePh")}
              onSelect={setSede}
              onTesto={(v) => setSede(v.slice(0, MAX_SEDE))}
              className={campo}
            />
          </div>
        )}
        <label className="block">
          <span className={etichetta}>{t("ut.colNote")}</span>
          <textarea
            value={nota}
            maxLength={MAX_NOTA}
            rows={2}
            onChange={(e) => setNota(e.target.value)}
            className={campo}
          />
        </label>
        <label className="block">
          <span className={etichetta}>{t("ut.colNote2")}</span>
          <textarea
            value={nota2}
            maxLength={MAX_NOTA}
            rows={2}
            onChange={(e) => setNota2(e.target.value)}
            className={campo}
          />
        </label>
        <div className="flex justify-end gap-2 pt-1">
          <button
            type="button"
            onClick={onChiudi}
            className="rounded-lg border border-border px-3 py-1.5 text-sm hover:bg-secondary"
          >
            {t("common.cancel")}
          </button>
          <button
            type="submit"
            disabled={salvando}
            className="inline-flex items-center gap-2 rounded-lg bg-primary px-4 py-1.5 text-sm font-semibold text-primary-foreground disabled:opacity-50"
          >
            {salvando && <Loader2 className="h-4 w-4 animate-spin" />}
            {t("common.save")}
          </button>
        </div>
      </form>
    </Finestra>
  );
}

/** Si incolla la tabella copiata da Excel e si vede subito cosa è stato letto. */
function IncollaFinestra({
  periodoAttuale,
  righeAttuali,
  salvando,
  onCarica,
  onChiudi,
}: {
  periodoAttuale: string;
  righeAttuali: number;
  salvando: boolean;
  onCarica: (mod: ModificaUtenze) => void;
  onChiudi: () => void;
}) {
  const { t } = useLang();
  const [testo, setTesto] = useState("");
  const [periodo, setPeriodo] = useState(periodoAttuale);
  const letto = useMemo(() => leggiIncolla(testo), [testo]);
  const tot = useMemo(() => totaliUtenze(letto.righe), [letto]);
  const etichetta = "mb-1 block text-[11px] font-semibold uppercase text-muted-foreground";
  const scritto = testo.trim() !== "";
  return (
    <Finestra titolo={t("ut.in.titolo")} larga onChiudi={onChiudi}>
      <p className="text-sm text-muted-foreground">{t("ut.in.come")}</p>
      <textarea
        autoFocus
        value={testo}
        onChange={(e) => setTesto(e.target.value)}
        placeholder={t("ut.in.ph")}
        rows={8}
        spellCheck={false}
        className={`${campo} mt-3 whitespace-pre font-mono text-[11.5px] leading-snug`}
      />

      {scritto && letto.righe.length === 0 && (
        <div className="mt-3 flex items-start gap-2 rounded-xl border border-rose-200 bg-rose-50 px-3 py-2 text-sm text-rose-800">
          <TriangleAlert className="mt-0.5 h-4 w-4 shrink-0" /> {t("ut.in.niente")}
        </div>
      )}

      {letto.righe.length > 0 && (
        <div className="mt-3 rounded-xl border border-border bg-background p-3">
          <div className="text-[11px] font-semibold uppercase text-muted-foreground">
            {t("ut.in.letto")}
          </div>
          <div className="mt-2 grid grid-cols-2 gap-2 sm:grid-cols-5">
            {BLOCCHI.map((b) => (
              <div key={b.tipo} className="rounded-lg border border-border bg-card px-3 py-2">
                <div className="text-xl font-bold tabular-nums text-foreground">
                  {tot.perTipo[b.tipo].n}
                </div>
                <div className="text-[11px] leading-tight text-muted-foreground">{t(b.titolo)}</div>
              </div>
            ))}
            <div className="col-span-2 rounded-lg bg-slate-800 px-3 py-2 text-white sm:col-span-1">
              <div className="text-xl font-bold tabular-nums">{fmt(tot.tutto.totale)}</div>
              <div className="text-[11px] leading-tight opacity-80">{t("ut.totaleMese")}</div>
            </div>
          </div>
          {(letto.scartate > 0 || letto.doppioni.length > 0 || !letto.conTitoli) && (
            <ul className="mt-2 space-y-0.5 text-xs text-amber-800">
              {!letto.conTitoli && <li>{t("ut.in.senzaTitoli")}</li>}
              {letto.scartate > 0 && (
                <li>
                  {letto.scartate} {t("ut.in.scartate")}
                </li>
              )}
              {letto.doppioni.length > 0 && (
                <li>
                  {t("ut.in.doppioni")} {letto.doppioni.join(", ")}
                </li>
              )}
            </ul>
          )}
        </div>
      )}

      <label className="mt-3 block">
        <span className={etichetta}>{t("ut.in.periodo")}</span>
        <input
          value={periodo}
          maxLength={MAX_PERIODO}
          onChange={(e) => setPeriodo(e.target.value)}
          placeholder={t("ut.in.periodoPh")}
          className={campo}
        />
      </label>

      {righeAttuali > 0 && (
        <p className="mt-3 text-xs text-muted-foreground">{t("ut.in.sostituisce")}</p>
      )}

      <div className="mt-4 flex justify-end gap-2">
        <button
          type="button"
          onClick={onChiudi}
          className="rounded-lg border border-border px-3 py-1.5 text-sm hover:bg-secondary"
        >
          {t("common.cancel")}
        </button>
        <button
          type="button"
          disabled={salvando || letto.righe.length === 0}
          onClick={() =>
            onCarica({
              tipo: "carica",
              righe: letto.righe,
              periodo: periodo.trim(),
              totaleFoglio: letto.totaleFoglio,
            })
          }
          className="inline-flex items-center gap-2 rounded-lg bg-primary px-4 py-1.5 text-sm font-semibold text-primary-foreground disabled:opacity-50"
        >
          {salvando && <Loader2 className="h-4 w-4 animate-spin" />}
          {t("ut.in.conferma")}
        </button>
      </div>
    </Finestra>
  );
}

export function UtenzeTab() {
  const { t } = useLang();
  const [db, setDb] = useState<UtenzeDb | null>(null);
  const [errore, setErrore] = useState<string | null>(null);
  const [incolla, setIncolla] = useState(false);
  const [inModifica, setInModifica] = useState<RigaUtenza | null>(null);
  const [salvando, setSalvando] = useState(false);
  // La sede che si sta scrivendo a mano in una riga, prima di salvarla.
  const [sedeBozze, setSedeBozze] = useState<Record<string, string>>({});

  useEffect(() => {
    spUtenzeGet()
      .then((d) => setDb(d))
      .catch((err) => {
        setDb(emptyUtenzeDb());
        setErrore(err instanceof Error ? err.message : String(err));
      });
  }, []);

  const righe = useMemo(() => db?.righe ?? [], [db]);
  const tot = useMemo(() => totaliUtenze(righe), [righe]);
  // Tendina delle sedi: le due dell'ufficio piu quelle gia scritte nell'elenco.
  const sedi = useMemo(() => {
    const viste = new Map<string, string>();
    for (const v of [...SEDI_UTENZE, ...righe.map((r) => r.sede)]) {
      const x = (v ?? "").trim();
      if (x && !viste.has(x.toLowerCase())) viste.set(x.toLowerCase(), x);
    }
    return [...viste.values()];
  }, [righe]);

  const manda = async (mod: ModificaUtenze, fatto: string): Promise<boolean> => {
    setSalvando(true);
    try {
      setDb(await spUtenzeModifica({ data: { mod } }));
      toast.success(fatto);
      return true;
    } catch (err) {
      toast.error(t("common.error"), {
        description: err instanceof Error ? err.message : String(err),
      });
      return false;
    } finally {
      setSalvando(false);
    }
  };

  const togliBozza = (id: string) =>
    setSedeBozze((b) => {
      const { [id]: _via, ...resto } = b;
      return resto;
    });
  const salvaSede = async (r: RigaUtenza, valore: string) => {
    const sede = valore.trim().slice(0, MAX_SEDE);
    if (sede !== r.sede) await manda({ tipo: "sede", id: r.id, sede }, t("ut.salvato"));
    togliBozza(r.id);
  };

  const testataCsv = [
    t("ut.csvBlocco"),
    t("ut.colNumero"),
    t("ut.colUtente"),
    t("ut.colSede"),
    t("ut.colVoce"),
    t("ut.colImporto"),
    t("ut.colVoce2"),
    `${t("ut.colImporto")} 2`,
    t("ut.colIva"),
    t("ut.colTotale"),
    t("ut.colNote"),
    t("ut.colNote2"),
    t("ut.colRata"),
  ];
  const cifra = (n: number) => n.toFixed(2).replace(".", ",");
  const righeCsv = () =>
    BLOCCHI.flatMap((b) =>
      righe
        .filter((r) => r.tipo === b.tipo)
        .map((r) => [
          t(b.titolo),
          r.numero,
          r.utente || (r.tipo === "apparati" || r.tipo === "fisso" ? "" : t("ut.daIdentificare")),
          r.sede,
          r.voce,
          cifra(r.importo),
          r.voce2,
          cifra(r.importo2),
          cifra(r.iva),
          cifra(r.totale),
          r.nota,
          r.nota2,
          r.rata,
        ]),
    );

  const th = "px-2 py-2 text-left text-[11px] font-semibold uppercase tracking-wide";
  const thN = `${th} text-right`;
  const td = "px-2 py-1.5 align-top";
  const tdN = `${td} text-right tabular-nums whitespace-nowrap`;
  const pulsante =
    "inline-flex items-center gap-2 rounded-lg bg-primary px-3 py-1.5 text-sm font-semibold text-primary-foreground hover:opacity-90";

  if (db == null)
    return (
      <div className="flex items-center gap-2 rounded-2xl border border-border bg-card p-6 text-sm text-muted-foreground shadow-[var(--shadow-card)]">
        <Loader2 className="h-4 w-4 animate-spin" /> {t("common.loading")}
      </div>
    );

  const apparati = righe.filter((r) => r.tipo === "apparati");
  const fisso = righe.filter((r) => r.tipo === "fisso");
  const conNome = tot.perTipo.attiva.n - tot.daIdentificare;
  const foglioDiverso =
    db.totaleFoglio != null && Math.abs(db.totaleFoglio - tot.tutto.totale) >= 0.005;

  const riquadro = "rounded-xl border border-border bg-background px-4 py-3";
  const riqEtichetta = "text-[11px] font-medium uppercase text-muted-foreground";
  const riqNumero = "mt-0.5 text-2xl font-bold tabular-nums text-foreground";
  const riqSotto = "text-[11px] text-muted-foreground";

  return (
    <div className="space-y-4">
      {/* ------------------------------ Testata ------------------------------ */}
      <div className="rounded-2xl border border-border bg-card p-5 shadow-[var(--shadow-card)]">
        <div className="flex flex-wrap items-start gap-4">
          <div className="min-w-64 flex-1">
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-base font-semibold text-foreground">{t("ut.titolo")}</span>
              {db.periodo && (
                <span className="rounded-full bg-sky-100 px-2.5 py-0.5 text-xs font-semibold text-sky-800">
                  {db.periodo}
                </span>
              )}
            </div>
            <p className="mt-1 max-w-3xl text-xs text-muted-foreground">{t("ut.desc")}</p>
          </div>
          <div className="no-print flex flex-wrap items-center gap-2">
            <button type="button" onClick={() => setIncolla(true)} className={pulsante}>
              <ClipboardPaste className="h-4 w-4" /> {t("ut.incolla")}
            </button>
            <EsportaStampa
              nomeFile="utenze-telefoniche"
              testata={testataCsv}
              righe={righeCsv}
              disabled={righe.length === 0}
            />
          </div>
        </div>

        {errore && (
          <div className="mt-3 flex items-start gap-2 rounded-xl border border-rose-200 bg-rose-50 px-3 py-2 text-sm text-rose-800">
            <TriangleAlert className="mt-0.5 h-4 w-4 shrink-0" /> {errore}
          </div>
        )}

        {righe.length > 0 && (
          <div className="mt-4 grid grid-cols-2 gap-3 lg:grid-cols-5">
            <div className="col-span-2 rounded-xl bg-slate-800 px-4 py-3 text-white lg:col-span-1">
              <div className="text-[11px] font-medium uppercase opacity-70">
                {t("ut.totaleMese")}
              </div>
              <div className="mt-0.5 text-3xl font-bold tabular-nums">{fmt(tot.tutto.totale)}</div>
              <div className="text-[11px] opacity-80">
                {t("ut.ivaCompresa")} · {t("ut.senzaIva")} {fmt(tot.tutto.imponibile)}
              </div>
            </div>
            <div
              className={
                tot.daIdentificare > 0
                  ? "rounded-xl border border-amber-300 bg-amber-50 px-4 py-3"
                  : riquadro
              }
            >
              <div className={riqEtichetta}>{t("ut.b.attiva")}</div>
              <div className={riqNumero}>{tot.perTipo.attiva.n}</div>
              <div className={tot.daIdentificare > 0 ? "text-[11px] text-amber-800" : riqSotto}>
                {conNome} {t("ut.conNome")}
                {tot.daIdentificare > 0 && (
                  <>
                    {" · "}
                    <b>
                      {tot.daIdentificare} {t("ut.daIdentificare")}
                    </b>
                  </>
                )}
              </div>
            </div>
            <div className={riquadro}>
              <div className={riqEtichetta}>{t("ut.b.nonAttiva")}</div>
              <div className={riqNumero}>{tot.perTipo.nonAttiva.n}</div>
              <div className={riqSotto}>
                {t("ut.soloRata")}
                {tot.nonAttiveUltimaRata > 0 &&
                  ` · ${tot.nonAttiveUltimaRata} ${t("ut.ultimaRata")}`}
              </div>
            </div>
            <div className={riquadro}>
              <div className={riqEtichetta}>{t("ut.b.apparati")}</div>
              <div className={riqNumero}>
                {apparati.length ? fmt(tot.perTipo.apparati.totale) : "—"}
              </div>
              <div className={riqSotto}>
                {apparati.length
                  ? [apparati[0].voce, apparati[0].rata && `${t("ut.rata")} ${apparati[0].rata}`]
                      .filter(Boolean)
                      .join(" · ")
                  : t("ut.nessuno")}
              </div>
            </div>
            <div className={riquadro}>
              <div className={riqEtichetta}>{t("ut.b.fisso")}</div>
              <div className={riqNumero}>{fisso.length ? fmt(tot.perTipo.fisso.totale) : "—"}</div>
              <div className={riqSotto}>
                {fisso.length ? fisso.map((r) => numeroLeggibile(r)).join(", ") : t("ut.nessuno")}
              </div>
            </div>
          </div>
        )}
      </div>

      {/* ------------------------------ Vuoto --------------------------------- */}
      {righe.length === 0 && (
        <div className="flex flex-col items-center gap-3 rounded-2xl border border-dashed border-border bg-card px-6 py-12 text-center shadow-[var(--shadow-card)]">
          <span className="flex h-12 w-12 items-center justify-center rounded-full bg-sky-100 text-sky-700">
            <Smartphone className="h-6 w-6" />
          </span>
          <div className="text-base font-semibold text-foreground">{t("ut.vuotoTitolo")}</div>
          <p className="max-w-md text-sm text-muted-foreground">{t("ut.vuotoTesto")}</p>
          <button type="button" onClick={() => setIncolla(true)} className={`no-print ${pulsante}`}>
            <ClipboardPaste className="h-4 w-4" /> {t("ut.incolla")}
          </button>
        </div>
      )}

      {/* ------------------------------ Blocchi ------------------------------- */}
      {BLOCCHI.map((b) => {
        const lista = righe.filter((r) => r.tipo === b.tipo);
        if (!lista.length) return null;
        const tb = tot.perTipo[b.tipo];
        const conContatore = b.tipo === "attiva";
        return (
          <div
            key={b.tipo}
            className="overflow-hidden rounded-2xl border border-border bg-card shadow-[var(--shadow-card)]"
          >
            <div
              className={`flex flex-wrap items-baseline gap-x-3 px-4 py-2.5 text-white ${b.testa}`}
            >
              <span className="text-sm font-bold">{t(b.titolo)}</span>
              <span className="text-xs opacity-85">{t(b.sotto)}</span>
              <span className="ml-auto text-xs tabular-nums opacity-95">
                {lista.length} · {t("ut.senzaIva")} <b className="text-sm">{fmt(tb.imponibile)}</b>
              </span>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full min-w-[1160px] table-fixed text-[13px]">
                <colgroup>
                  <col className="w-[3%]" />
                  <col className="w-[9%]" />
                  <col className="w-[10%]" />
                  <col className="w-[12%]" />
                  <col className="w-[5%]" />
                  <col className="w-[6%]" />
                  <col className="w-[11%]" />
                  <col className="w-[6%]" />
                  <col className="w-[5%]" />
                  <col className="w-[6%]" />
                  <col className="w-[6%]" />
                  <col />
                  <col className="w-10" />
                </colgroup>
                <thead>
                  <tr className="border-b border-border bg-muted/40 text-muted-foreground">
                    <th className={th} />
                    <th className={th} colSpan={b.tipo === "apparati" ? 2 : 1}>
                      {b.tipo === "apparati" ? t("ut.colDescrizione") : t("ut.colNumero")}
                    </th>
                    {b.tipo !== "apparati" && <th className={th}>{t("ut.colUtente")}</th>}
                    <th className={th}>{b.tipo !== "apparati" && t("ut.colSede")}</th>
                    <th className={th}>{t("ut.colVoce")}</th>
                    <th className={thN}>{t("ut.colImporto")}</th>
                    <th className={th}>{t("ut.colVoce2")}</th>
                    <th className={thN}>{t("ut.colImporto")}</th>
                    <th className={thN}>{t("ut.colIva")}</th>
                    <th className={thN}>{t("ut.colTotale")}</th>
                    <th className={`${th} text-center`}>{t("ut.colRata")}</th>
                    <th className={th}>{t("ut.colNote")}</th>
                    <th className={`${th} no-print`} />
                  </tr>
                </thead>
                <tbody>
                  {lista.map((r, i) => {
                    const ignota = r.tipo !== "apparati" && !r.utente;
                    const daGuardare = ignota && r.tipo === "attiva";
                    return (
                      <tr
                        key={r.id}
                        className={`border-b border-border/50 last:border-b-0 ${daGuardare ? "bg-amber-50/70" : i % 2 ? "bg-muted/20" : ""}`}
                      >
                        <td className={`${td} text-xs tabular-nums text-muted-foreground`}>
                          {conContatore ? i + 1 : ""}
                        </td>
                        <td
                          className={`${td} font-semibold tabular-nums text-foreground ${r.tipo === "apparati" ? "" : "whitespace-nowrap"}`}
                          colSpan={r.tipo === "apparati" ? 2 : 1}
                        >
                          {numeroLeggibile(r)}
                        </td>
                        {r.tipo !== "apparati" && (
                          <td className={td}>
                            {r.utente ? (
                              <span className="font-medium text-foreground">{r.utente}</span>
                            ) : r.tipo === "fisso" ? (
                              <span className="text-muted-foreground">—</span>
                            ) : (
                              <button
                                type="button"
                                onClick={() => setInModifica(r)}
                                title={t("ut.modificaTitolo")}
                                className={`rounded-full px-2 py-0.5 text-[11px] font-semibold ${daGuardare ? "bg-amber-200 text-amber-900" : "bg-slate-100 text-slate-600"}`}
                              >
                                {t("ut.daIdentificare")}
                              </button>
                            )}
                          </td>
                        )}
                        <td className={td}>
                          {r.tipo !== "apparati" && (
                            <>
                              <span className="no-print">
                                <SelectVocab
                                  value={sedeBozze[r.id] ?? r.sede}
                                  opzioni={sedi}
                                  placeholder={t("ut.sedePh")}
                                  disabled={salvando}
                                  onSelect={(v) => void salvaSede(r, v)}
                                  onTesto={(v) =>
                                    setSedeBozze((b) => ({ ...b, [r.id]: v.slice(0, MAX_SEDE) }))
                                  }
                                  onBlur={() => void salvaSede(r, sedeBozze[r.id] ?? r.sede)}
                                />
                              </span>
                              <span className="print-only hidden">{r.sede}</span>
                            </>
                          )}
                        </td>
                        <td className={`${td} text-muted-foreground`}>{r.voce}</td>
                        <td className={tdN}>{r.voce || r.importo ? fmt(r.importo) : ""}</td>
                        <td className={`${td} text-muted-foreground`}>{r.voce2}</td>
                        <td className={tdN}>{r.voce2 || r.importo2 ? fmt(r.importo2) : ""}</td>
                        <td className={`${tdN} text-muted-foreground`}>
                          {r.iva ? fmt(r.iva) : "—"}
                        </td>
                        <td className={`${tdN} font-semibold text-foreground`}>{fmt(r.totale)}</td>
                        <td className={`${td} whitespace-nowrap text-center`}>
                          {rataFinita(r.rata) ? (
                            <span
                              title={t("ut.rataUltimaTip")}
                              className="rounded-full bg-emerald-100 px-2 py-0.5 text-[11px] font-semibold text-emerald-800"
                            >
                              {r.rata}
                            </span>
                          ) : (
                            <span className="text-xs tabular-nums text-muted-foreground">
                              {r.rata}
                            </span>
                          )}
                        </td>
                        <td className={`${td} text-xs leading-snug`}>
                          {r.nota2 && (
                            <div
                              className={
                                daGuardare
                                  ? "font-medium text-amber-900"
                                  : "font-medium text-foreground"
                              }
                            >
                              {r.nota2}
                            </div>
                          )}
                          {r.nota && <div className="text-muted-foreground">{r.nota}</div>}
                        </td>
                        <td className={`${td} no-print text-right`}>
                          <button
                            type="button"
                            onClick={() => setInModifica(r)}
                            title={t("ut.modificaTitolo")}
                            className="rounded-md p-1 text-muted-foreground hover:bg-secondary hover:text-foreground"
                          >
                            <Pencil className="h-3.5 w-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
                {lista.length > 1 && (
                  <tfoot>
                    <tr className="border-t border-border bg-muted/40 font-semibold text-foreground">
                      <td className={td} />
                      <td className={`${td} text-[11px] uppercase tracking-wide`} colSpan={4}>
                        {t("ut.totaleBlocco")} · {lista.length}
                      </td>
                      <td className={tdN}>{tb.importo ? fmt(tb.importo) : ""}</td>
                      <td className={td} />
                      <td className={tdN}>{tb.importo2 ? fmt(tb.importo2) : ""}</td>
                      <td className={tdN}>{fmt(tb.iva)}</td>
                      <td className={tdN}>{fmt(tb.totale)}</td>
                      <td className={td} colSpan={2} />
                      <td className={`${td} no-print`} />
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </div>
        );
      })}

      {/* ------------------------------ Totale -------------------------------- */}
      {righe.length > 0 && (
        <div className="overflow-hidden rounded-2xl bg-slate-800 text-white shadow-[var(--shadow-card)]">
          <div className="grid grid-cols-1 sm:grid-cols-4">
            <div className="px-5 py-3">
              <div className="text-[11px] font-medium uppercase opacity-70">{t("ut.totVoci")}</div>
              <div className="mt-0.5 text-xl font-bold tabular-nums">
                {fmt(tot.tutto.importo)}{" "}
                <span className="text-sm font-medium opacity-70">+ {fmt(tot.tutto.importo2)}</span>
              </div>
            </div>
            <div className="border-t border-white/15 px-5 py-3 sm:border-l sm:border-t-0">
              <div className="text-[11px] font-medium uppercase opacity-70">
                {t("ut.totSenzaIva")}
              </div>
              <div className="mt-0.5 text-xl font-bold tabular-nums">
                {fmt(tot.tutto.imponibile)}
              </div>
            </div>
            <div className="border-t border-white/15 px-5 py-3 sm:border-l sm:border-t-0">
              <div className="text-[11px] font-medium uppercase opacity-70">{t("ut.colIva")}</div>
              <div className="mt-0.5 text-xl font-bold tabular-nums">{fmt(tot.tutto.iva)}</div>
            </div>
            <div className="bg-sky-700 px-5 py-3">
              <div className="text-[11px] font-medium uppercase opacity-80">
                {t("ut.totTotale")}
              </div>
              <div className="mt-0.5 text-2xl font-bold tabular-nums">{fmt(tot.tutto.totale)}</div>
            </div>
          </div>
        </div>
      )}

      {righe.length > 0 && (
        <p className="px-1 text-[11px] leading-relaxed text-muted-foreground">
          {foglioDiverso && db.totaleFoglio != null && (
            <>
              {t("ut.foglioDiverso1")} <b>{fmt(db.totaleFoglio)}</b>
              {t("ut.foglioDiverso2")} <b>{fmt(Math.abs(tot.tutto.totale - db.totaleFoglio))}</b>{" "}
              {t("ut.foglioDiverso3")}{" "}
            </>
          )}
          {db.caricatoIl && (
            <>
              {t("ut.caricato")} {dataOra(db.caricatoIl)}
              {db.caricatoDa ? ` ${t("ut.da")} ${db.caricatoDa}` : ""}.
            </>
          )}
          {db.aggiornatoIl && db.aggiornatoIl !== db.caricatoIl && (
            <>
              {" "}
              {t("ut.modificato")} {dataOra(db.aggiornatoIl)}
              {db.aggiornatoDa ? ` ${t("ut.da")} ${db.aggiornatoDa}` : ""}.
            </>
          )}
        </p>
      )}

      {incolla && (
        <IncollaFinestra
          periodoAttuale={db.periodo}
          righeAttuali={righe.length}
          salvando={salvando}
          onChiudi={() => setIncolla(false)}
          onCarica={async (mod) => {
            if (await manda(mod, t("ut.caricatoOk"))) setIncolla(false);
          }}
        />
      )}
      {inModifica && (
        <RigaFinestra
          riga={inModifica}
          sedi={sedi}
          salvando={salvando}
          onChiudi={() => setInModifica(null)}
          onSalva={async (utente, sede, nota, nota2) => {
            const ok = await manda(
              { tipo: "riga", id: inModifica.id, utente, sede, nota, nota2 },
              t("ut.salvato"),
            );
            if (ok) setInModifica(null);
          }}
        />
      )}
    </div>
  );
}
