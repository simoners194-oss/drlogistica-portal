// DR Portal — Finanza → scheda "Attività in fatturazione" (Simone 09/12/2026).
// Le attività che si fatturano a mano ogni mese, divise per capo progetto.
// La spunta si mette DA SOLA quando la fattura è in archivio; dove manca la
// mette il capo progetto, e senza una nota che dice perché la fattura non
// c'è non si salva. Le attività non si scrivono: si ricostruiscono dalle
// fatture attive (vedi fatturazione-logic). Il capo progetto parte dal
// referente della scheda Fornitori e si cambia da qui. Il nome del cliente
// apre le sue ultime fatture presenti su Aruba (Simone 09/12/2026).
import { Fragment, useEffect, useMemo, useState } from "react";
import { toast } from "sonner";
import { Check, ChevronLeft, ChevronRight, Loader2, RotateCcw, TriangleAlert } from "lucide-react";
import { useLang } from "@/lib/i18n";
import { EsportaStampa } from "@/components/EsportaStampa";
import { SelectVocab } from "@/components/SchedaFornitore";
import { REFERENTI_DR, parseFornitoreInfo } from "@/lib/flussi-logic";
import {
  NOTA_MAX,
  NOTA_MIN,
  capiDaFornitori,
  costruisciAttivita,
  emptyFatturazioneDb,
  etichettaMese,
  fattureDelCliente,
  gruppiPerCapo,
  meseAdd,
  meseBreve,
  righeDelMese,
  type DocAttivita,
  type FatturaDiCliente,
  type FatturazioneDb,
  type ModificaFatturazione,
  type RigaFatturazione,
  type StatoStoria,
} from "@/lib/fatturazione-logic";
import { spGetFatture, spGetFlussiCassa } from "@/lib/sharepoint.functions";
import { spFatturazioneGet, spFatturazioneModifica } from "@/lib/fatturazione.functions";
import type { FlussoCassaRiga, SpFattura } from "@/lib/sharepoint.server";

const fmt = (n: number) =>
  n.toLocaleString("it-IT", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const dataIt = (iso: string) =>
  /^\d{4}-\d{2}-\d{2}/.test(iso) ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}` : "";
const giornoMese = (iso: string) =>
  /^\d{4}-\d{2}-\d{2}/.test(iso) ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}` : "";
const maiuscola = (s: string) => (s ? s[0].toUpperCase() + s.slice(1) : s);

const PUNTO: Record<StatoStoria, string> = {
  fatturata: "bg-emerald-500 border-emerald-500",
  motivata: "bg-amber-400 border-amber-400",
  mancante: "bg-rose-500 border-rose-500",
  nessuna: "bg-transparent border-border",
};

/** Il mese di ieri l'altro: quello appena chiuso. */
function mesePrecedente(oggi: Date): string {
  const ym = `${oggi.getFullYear()}-${String(oggi.getMonth() + 1).padStart(2, "0")}`;
  return meseAdd(ym, -1);
}

interface Bozza {
  chiave: string;
  nota: string;
  conclusa: boolean;
}

/** Il cliente di cui si guardano le fatture, e la riga da cui si è partiti. */
interface SchedaAperta {
  clienteKey: string;
  cliente: string;
  chiave: string;
  etichetta: string;
}

const QUANTE_FATTURE = 15;

/** Le ultime fatture del cliente presenti su Aruba, dalla più recente. In
 *  evidenza quelle dell'attività della riga da cui si è aperta la finestra. */
function FattureClienteFinestra({
  cliente,
  lista,
  chiave,
  etichetta,
  ultimoFatturato,
  onChiudi,
}: {
  cliente: string;
  lista: readonly FatturaDiCliente<SpFattura>[];
  chiave: string;
  etichetta: string;
  /** Ultimo mese fatturato dell'attività (YYYY-MM), "" se mai. */
  ultimoFatturato: string;
  onChiudi: () => void;
}) {
  const { t } = useLang();
  const [tutte, setTutte] = useState(false);
  useEffect(() => {
    const tasto = (e: KeyboardEvent) => {
      if (e.key === "Escape") onChiudi();
    };
    window.addEventListener("keydown", tasto);
    return () => window.removeEventListener("keydown", tasto);
  }, [onChiudi]);

  const ultima = lista[0];
  const unAnnoFa = useMemo(() => {
    const d = new Date();
    d.setFullYear(d.getFullYear() - 1);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }, []);
  const anno = lista.filter((x) => !x.esclusa && x.f.dataDocumento.slice(0, 10) >= unAnnoFa);
  const nAnno = anno.filter((x) => !x.nc && !x.annullata).length;
  const impAnno = anno.reduce((s, x) => s + x.f.imponibile, 0);
  const visibili = tutte ? lista : lista.slice(0, QUANTE_FATTURE);
  const th = "px-2 py-1.5 text-left text-[11px] font-semibold uppercase tracking-wide";
  const tdN = "px-2 py-1.5 text-right tabular-nums whitespace-nowrap";

  const mesiDi = (x: FatturaDiCliente<SpFattura>) =>
    [...new Set(x.voci.map((v) => v.mese))]
      .sort()
      .map((m) => `${meseBreve(m)} ${m.slice(2, 4)}`)
      .join(", ");
  const descrizioneDi = (x: FatturaDiCliente<SpFattura>) => {
    const voci = [...new Set(x.voci.map((v) => v.etichetta).filter(Boolean))];
    if (voci.length) return voci.join(" · ");
    return (x.f.oggetto || x.f.causaleDoc || "").slice(0, 140);
  };
  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4"
      onClick={onChiudi}
    >
      <div
        className="max-h-[90vh] w-full max-w-5xl overflow-y-auto rounded-2xl border border-border bg-card shadow-xl"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex flex-wrap items-center gap-3 rounded-t-2xl bg-slate-800 px-5 py-3 text-white">
          <div className="min-w-0">
            <div className="text-[10px] font-medium uppercase tracking-wider opacity-70">
              {t("af.fc.titolo")}
            </div>
            <div className="truncate text-lg font-bold leading-tight">{cliente}</div>
          </div>
          <span className="rounded-full bg-white/15 px-2.5 py-1 text-xs">
            {lista.length} {t("af.fc.inArchivio")}
          </span>
          <button
            type="button"
            onClick={onChiudi}
            className="ml-auto rounded-lg border border-white/30 px-2.5 py-1 text-xs hover:bg-white/10"
          >
            {t("common.close")}
          </button>
        </div>

        <div className="p-5">
          {lista.length === 0 ? (
            <p className="py-6 text-center text-sm text-muted-foreground">{t("af.fc.nessuna")}</p>
          ) : (
            <>
              <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
                <div className="rounded-xl border border-border bg-background px-4 py-3">
                  <div className="text-[11px] font-medium uppercase text-muted-foreground">
                    {t("af.fc.ultima")}
                  </div>
                  <div className="mt-0.5 text-2xl font-bold tabular-nums text-foreground">
                    {ultima.f.numero}
                  </div>
                  <div className="text-[11px] text-muted-foreground">
                    {dataIt(ultima.f.dataDocumento)} · {fmt(ultima.f.imponibile)}
                  </div>
                </div>
                <div className="rounded-xl border border-border bg-background px-4 py-3">
                  <div className="text-[11px] font-medium uppercase text-muted-foreground">
                    {t("af.fc.dodici")}
                  </div>
                  <div className="mt-0.5 text-2xl font-bold tabular-nums text-foreground">
                    {fmt(impAnno)}
                  </div>
                  <div className="text-[11px] text-muted-foreground">
                    {nAnno} {t("af.fc.dodiciSotto")}
                  </div>
                </div>
                <div className="rounded-xl border border-primary/30 bg-primary/5 px-4 py-3">
                  <div className="text-[11px] font-medium uppercase text-muted-foreground">
                    {t("af.fc.attivita")}
                  </div>
                  <div className="mt-0.5 text-2xl font-bold text-foreground">
                    {ultimoFatturato ? maiuscola(etichettaMese(ultimoFatturato)) : t("af.fc.mai")}
                  </div>
                  <div className="truncate text-[11px] text-muted-foreground" title={etichetta}>
                    {etichetta}
                  </div>
                </div>
              </div>

              <div className="mt-4 overflow-x-auto rounded-xl border border-border">
                <table className="w-full text-[12.5px]">
                  <thead>
                    <tr className="border-b border-border bg-muted/40 text-muted-foreground">
                      <th className={th}>{t("af.fc.colNumero")}</th>
                      <th className={th}>{t("af.fc.colData")}</th>
                      <th className={th}>{t("af.fc.colMese")}</th>
                      <th className={th}>{t("af.fc.colDescr")}</th>
                      <th className={`${th} text-right`}>{t("af.csvImponibile")}</th>
                      <th className={`${th} text-right`}>{t("af.fc.colTotale")}</th>
                    </tr>
                  </thead>
                  <tbody>
                    {visibili.map((x) => {
                      const sua = x.voci.some((v) => v.chiave === chiave);
                      const spenta = x.annullata || x.esclusa;
                      return (
                        <tr
                          key={x.f.nomeFile}
                          className={`border-b border-border/50 align-top last:border-b-0 ${sua ? "bg-primary/5" : ""}`}
                        >
                          <td
                            className={`whitespace-nowrap px-2 py-1.5 ${sua ? "border-l-4 border-primary" : "border-l-4 border-transparent"}`}
                          >
                            <span
                              className={`font-semibold ${spenta ? "text-muted-foreground line-through" : x.nc ? "text-rose-700" : ""}`}
                            >
                              {x.f.numero}
                            </span>
                            {x.nc && (
                              <span
                                className="ml-1 rounded bg-rose-100 px-1 text-[10px] font-semibold text-rose-700"
                                title={t("af.nc")}
                              >
                                NC
                              </span>
                            )}
                            {x.annullata && !x.nc && (
                              <span
                                className="ml-1 rounded bg-slate-100 px-1 text-[10px] font-medium text-slate-600"
                                title={t("af.stornata")}
                              >
                                {t("af.stornataBreve")}
                              </span>
                            )}
                            {x.esclusa && (
                              <span
                                className="ml-1 rounded bg-slate-100 px-1 text-[10px] font-medium text-slate-600"
                                title={t("af.fc.esclusaTip")}
                              >
                                {x.f.statoSdI || t("af.fc.esclusa")}
                              </span>
                            )}
                          </td>
                          <td className="whitespace-nowrap px-2 py-1.5">
                            {dataIt(x.f.dataDocumento)}
                          </td>
                          <td className="whitespace-nowrap px-2 py-1.5">{mesiDi(x) || "—"}</td>
                          <td className="px-2 py-1.5">
                            <div
                              className="line-clamp-2"
                              title={x.f.oggetto || x.f.causaleDoc || undefined}
                            >
                              {descrizioneDi(x) || "—"}
                            </div>
                          </td>
                          <td className={`${tdN} ${spenta ? "text-muted-foreground" : ""}`}>
                            {fmt(x.f.imponibile)}
                          </td>
                          <td className={`${tdN} ${spenta ? "text-muted-foreground" : ""}`}>
                            {fmt(x.f.totale)}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              <div className="mt-3 flex flex-wrap items-center gap-x-4 gap-y-1 text-[11px] text-muted-foreground">
                <span className="inline-flex items-center gap-1.5">
                  <span className="block h-3 w-1 rounded bg-primary" />
                  {t("af.fc.evidenza")} <b className="text-foreground">{etichetta}</b>
                </span>
                {lista.length > QUANTE_FATTURE && (
                  <button
                    type="button"
                    onClick={() => setTutte((v) => !v)}
                    className="ml-auto rounded-lg border border-border bg-background px-2.5 py-1 text-[12px] text-foreground hover:bg-secondary"
                  >
                    {tutte
                      ? `${t("af.fc.soloUltime")} ${QUANTE_FATTURE}`
                      : `${t("af.fc.mostraTutte")} (${lista.length})`}
                  </button>
                )}
              </div>
              <p className="mt-2 text-[11px] text-muted-foreground">{t("af.fc.nota")}</p>
            </>
          )}
        </div>
      </div>
    </div>
  );
}

export function FatturazioneTab() {
  const { t } = useLang();
  const [fatture, setFatture] = useState<SpFattura[] | null>(null);
  const [flussi, setFlussi] = useState<FlussoCassaRiga[] | null>(null);
  const [db, setDb] = useState<FatturazioneDb | null>(null);
  const [errore, setErrore] = useState<string | null>(null);
  const oggiYm = useMemo(() => {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
  }, []);
  const [mese, setMese] = useState(() => mesePrecedente(new Date()));
  const [cerca, setCerca] = useState("");
  const [capoFiltro, setCapoFiltro] = useState("__tutti__");
  const [soloDaVerificare, setSoloDaVerificare] = useState(false);
  const [occasionali, setOccasionali] = useState(false);
  const [bozza, setBozza] = useState<Bozza | null>(null);
  const [capoBozze, setCapoBozze] = useState<Record<string, string>>({});
  const [salvando, setSalvando] = useState<Set<string>>(new Set());
  const [scheda, setScheda] = useState<SchedaAperta | null>(null);

  useEffect(() => {
    const errori: string[] = [];
    const segna = (err: unknown) => {
      errori.push(err instanceof Error ? err.message : String(err));
      setErrore(errori.join(" · "));
    };
    spGetFatture({ data: { direzione: "Emessa" } })
      .then((l) => setFatture(l as SpFattura[]))
      .catch((err) => {
        setFatture([]);
        segna(err);
      });
    spGetFlussiCassa()
      .then((l) => setFlussi(l as FlussoCassaRiga[]))
      .catch(() => setFlussi([]));
    spFatturazioneGet()
      .then((d) => setDb(d))
      .catch((err) => {
        setDb(emptyFatturazioneDb());
        segna(err);
      });
  }, []);

  const attivita = useMemo(() => costruisciAttivita(fatture ?? []), [fatture]);
  const capoAuto = useMemo(() => capiDaFornitori(flussi ?? []), [flussi]);
  const ultimaInArchivio = useMemo(
    () => (fatture ?? []).reduce((m, f) => (f.dataDocumento > m ? f.dataDocumento : m), ""),
    [fatture],
  );

  const tutte = useMemo(
    () => (db ? righeDelMese(attivita, mese, db, capoAuto) : []),
    [attivita, mese, db, capoAuto],
  );
  const eOccasionale = (r: RigaFatturazione) => !r.attesa && r.stato === "fatturata";
  const attese = useMemo(() => tutte.filter((r) => !eOccasionale(r)), [tutte]);
  const nOccasionali = tutte.length - attese.length;
  const conta = useMemo(
    () => ({
      attese: attese.length,
      fatturate: attese.filter((r) => r.stato === "fatturata").length,
      motivate: attese.filter((r) => r.stato === "motivata").length,
      daVerificare: attese.filter((r) => r.stato === "da_verificare").length,
    }),
    [attese],
  );

  // Tendina dei capi progetto: i referenti DR, quelli scritti sulla scheda
  // Fornitori e quelli già scelti qui.
  const capiNoti = useMemo(() => {
    const visti = new Map<string, string>();
    const metti = (v?: string) => {
      const s = (v ?? "").trim();
      if (s && !visti.has(s.toLowerCase())) visti.set(s.toLowerCase(), s);
    };
    REFERENTI_DR.forEach(metti);
    for (const r of flussi ?? [])
      if (r.genere === "fornitore") metti(parseFornitoreInfo(r.note).referente);
    Object.values(db?.capi ?? {}).forEach(metti);
    Object.values(db?.capiClienti ?? {}).forEach(metti);
    return [...visti.values()].sort((a, b) => a.localeCompare(b, "it"));
  }, [flussi, db]);

  const visibili = useMemo(() => {
    const c = cerca.trim().toLowerCase();
    return tutte.filter((r) => {
      if (!occasionali && eOccasionale(r)) return false;
      if (soloDaVerificare && r.stato !== "da_verificare") return false;
      if (capoFiltro !== "__tutti__" && r.capo !== capoFiltro) return false;
      if (!c) return true;
      return [r.cliente, r.etichetta, r.capo, r.motivo?.n ?? "", ...r.docs.map((d) => d.numero)]
        .join(" ")
        .toLowerCase()
        .includes(c);
    });
  }, [tutte, cerca, capoFiltro, soloDaVerificare, occasionali]);
  const gruppi = useMemo(() => gruppiPerCapo(visibili), [visibili]);
  const capiDelMese = useMemo(() => gruppiPerCapo(tutte).map((g) => g.capo), [tutte]);

  const manda = async (chiaveRiga: string, mod: ModificaFatturazione): Promise<boolean> => {
    setSalvando((s) => new Set(s).add(chiaveRiga));
    try {
      setDb(await spFatturazioneModifica({ data: { mod } }));
      toast.success(t("af.salvato"));
      return true;
    } catch (err) {
      toast.error(t("common.error"), {
        description: err instanceof Error ? err.message : String(err),
      });
      return false;
    } finally {
      setSalvando((s) => {
        const ns = new Set(s);
        ns.delete(chiaveRiga);
        return ns;
      });
    }
  };

  const salvaNota = async () => {
    if (!bozza) return;
    if (bozza.nota.trim().length < NOTA_MIN) {
      toast.error(t("af.notaObbl"));
      return;
    }
    const ok = await manda(bozza.chiave, {
      tipo: "motiva",
      chiave: bozza.chiave,
      mese,
      nota: bozza.nota,
      conclusa: bozza.conclusa,
    });
    if (ok) setBozza(null);
  };

  const salvaCapo = async (r: RigaFatturazione, capo: string) => {
    const ok = await manda(r.chiave, { tipo: "capo", chiave: r.chiave, capo });
    if (ok)
      setCapoBozze((d) => {
        const nd = { ...d };
        delete nd[r.chiave];
        return nd;
      });
  };
  const capoScritto = (r: RigaFatturazione) => capoBozze[r.chiave] ?? (r.capoAMano ? r.capo : "");
  const capoAlBlur = (r: RigaFatturazione) => {
    const d = capoBozze[r.chiave];
    if (d == null) return;
    if (d.trim() !== (r.capoAMano ? r.capo : "")) void salvaCapo(r, d);
    else
      setCapoBozze((x) => {
        const nd = { ...x };
        delete nd[r.chiave];
        return nd;
      });
  };

  const apriNota = (r: RigaFatturazione) =>
    setBozza({
      chiave: r.chiave,
      nota: r.motivo?.n ?? "",
      conclusa: Boolean(r.conclusa && r.conclusa.dal === meseAdd(mese, 1)),
    });

  const statoTesto = (r: RigaFatturazione) =>
    r.stato === "fatturata"
      ? t("af.fatturate")
      : r.stato === "motivata"
        ? t("af.motivate")
        : t("af.daVerificare");
  const testataCsv = [
    t("af.colCapo"),
    t("af.colCliente"),
    t("af.colAttivita"),
    t("common.status"),
    t("af.colFattura"),
    t("af.csvImponibile"),
    t("af.ultima"),
    t("af.colNota"),
    t("af.csvDa"),
  ];
  const righeCsv = () =>
    visibili.map((r) => {
      const buone = r.docs.filter((d) => !d.nc && !d.annullata);
      return [
        r.capo || t("af.daAssegnare"),
        r.cliente,
        r.etichetta,
        statoTesto(r),
        buone.map((d) => d.numero).join(", "),
        buone.length
          ? buone
              .reduce((s, d) => s + d.imponibile, 0)
              .toFixed(2)
              .replace(".", ",")
          : "",
        r.ultimoMese ? etichettaMese(r.ultimoMese) : "",
        r.motivo?.n ?? "",
        r.motivo ? `${r.motivo.da} ${dataIt(r.motivo.il)}` : "",
      ];
    });

  const fattureScheda = useMemo(
    () => (scheda ? fattureDelCliente(fatture ?? [], attivita, scheda.clienteKey) : []),
    [scheda, fatture, attivita],
  );
  const ultimoFatturatoScheda = useMemo(() => {
    const a = scheda ? attivita.find((x) => x.chiave === scheda.chiave) : undefined;
    return a && a.fatturati.length ? a.fatturati[a.fatturati.length - 1] : "";
  }, [scheda, attivita]);

  const loading = fatture == null || db == null || flussi == null;
  const th = "px-3 py-2 text-left text-[11px] font-semibold uppercase tracking-wide";
  const percento = conta.attese
    ? Math.round(((conta.fatturate + conta.motivate) / conta.attese) * 100)
    : 0;

  const docCella = (d: DocAttivita) => (
    <div
      key={`${d.nomeFile}|${d.numero}`}
      className={`whitespace-nowrap ${d.annullata ? "text-muted-foreground line-through" : d.nc ? "text-rose-700" : ""}`}
      title={
        d.annullata
          ? t("af.stornata")
          : d.nc
            ? t("af.nc")
            : d.voci > 1
              ? t("af.piuVoci")
              : undefined
      }
    >
      <span className="font-semibold">{d.numero}</span>
      <span className="text-muted-foreground"> · {giornoMese(d.data)} · </span>
      <span className="tabular-nums">{fmt(d.imponibile)}</span>
      {d.voci > 1 && !d.annullata && <span className="text-muted-foreground"> *</span>}
      {d.nc && !d.annullata && (
        <span className="ml-1 rounded bg-rose-100 px-1 text-[10px] font-semibold text-rose-700">
          NC
        </span>
      )}
    </div>
  );

  return (
    <div className="space-y-4">
      {/* ------------------------------ Testata ------------------------------ */}
      <div className="rounded-2xl border border-border bg-card p-5 shadow-[var(--shadow-card)]">
        <div className="flex flex-wrap items-start gap-4">
          <div className="min-w-64 flex-1">
            <div className="text-base font-semibold text-foreground">{t("af.titolo")}</div>
            <p className="mt-1 max-w-3xl text-xs text-muted-foreground">{t("af.desc")}</p>
          </div>
          <div className="no-print flex items-center gap-1">
            <button
              type="button"
              title={t("af.mesePrima")}
              onClick={() => {
                setBozza(null);
                setMese((m) => meseAdd(m, -1));
              }}
              className="rounded-lg border border-border bg-background p-1.5 hover:bg-secondary"
            >
              <ChevronLeft className="h-4 w-4" />
            </button>
            <div className="min-w-44 rounded-lg border border-primary/30 bg-primary/5 px-4 py-1.5 text-center text-sm font-semibold text-foreground">
              {maiuscola(etichettaMese(mese))}
            </div>
            <button
              type="button"
              title={t("af.meseDopo")}
              disabled={mese >= oggiYm}
              onClick={() => {
                setBozza(null);
                setMese((m) => meseAdd(m, 1));
              }}
              className="rounded-lg border border-border bg-background p-1.5 hover:bg-secondary disabled:cursor-not-allowed disabled:opacity-40"
            >
              <ChevronRight className="h-4 w-4" />
            </button>
          </div>
        </div>

        {errore && (
          <p className="mt-3 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 text-xs text-amber-900">
            {errore}
          </p>
        )}

        {!loading && (
          <>
            <div className="mt-4 grid grid-cols-2 gap-3 lg:grid-cols-4">
              <div className="rounded-xl border border-border bg-background px-4 py-3">
                <div className="text-[11px] font-medium uppercase text-muted-foreground">
                  {t("af.attese")}
                </div>
                <div className="mt-0.5 text-3xl font-bold tabular-nums text-foreground">
                  {conta.attese}
                </div>
                <div className="text-[11px] text-muted-foreground">{t("af.atteseSotto")}</div>
              </div>
              <div className="rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-3">
                <div className="text-[11px] font-medium uppercase text-emerald-800">
                  {t("af.fatturate")}
                </div>
                <div className="mt-0.5 text-3xl font-bold tabular-nums text-emerald-700">
                  {conta.fatturate}
                </div>
                <div className="text-[11px] text-emerald-800/80">{t("af.fatturateSotto")}</div>
              </div>
              <div className="rounded-xl border border-amber-200 bg-amber-50 px-4 py-3">
                <div className="text-[11px] font-medium uppercase text-amber-800">
                  {t("af.motivate")}
                </div>
                <div className="mt-0.5 text-3xl font-bold tabular-nums text-amber-700">
                  {conta.motivate}
                </div>
                <div className="text-[11px] text-amber-800/80">{t("af.motivateSotto")}</div>
              </div>
              <div
                className={`rounded-xl border px-4 py-3 ${conta.daVerificare ? "border-rose-300 bg-rose-50" : "border-border bg-background"}`}
              >
                <div
                  className={`text-[11px] font-medium uppercase ${conta.daVerificare ? "text-rose-800" : "text-muted-foreground"}`}
                >
                  {t("af.daVerificare")}
                </div>
                <div
                  className={`mt-0.5 text-3xl font-bold tabular-nums ${conta.daVerificare ? "text-rose-700" : "text-foreground"}`}
                >
                  {conta.daVerificare}
                </div>
                <div
                  className={`text-[11px] ${conta.daVerificare ? "text-rose-800/80" : "text-muted-foreground"}`}
                >
                  {t("af.daVerificareSotto")}
                </div>
              </div>
            </div>
            <div className="mt-3 flex items-center gap-3">
              <div className="flex h-2 flex-1 overflow-hidden rounded-full bg-rose-200">
                <div
                  className="bg-emerald-500"
                  style={{ width: `${conta.attese ? (conta.fatturate / conta.attese) * 100 : 0}%` }}
                />
                <div
                  className="bg-amber-400"
                  style={{ width: `${conta.attese ? (conta.motivate / conta.attese) * 100 : 0}%` }}
                />
              </div>
              <span className="text-xs tabular-nums text-muted-foreground">
                {percento}% {t("af.aPosto")}
              </span>
            </div>
            <p className="mt-2 text-[11px] text-muted-foreground">
              {t("af.archivioFino")} <b>{dataIt(ultimaInArchivio) || "—"}</b>
              {nOccasionali > 0 && (
                <>
                  {" · "}
                  {nOccasionali} {t("af.occasionaliNelMese")}
                </>
              )}
            </p>
          </>
        )}

        <div className="no-print mt-4 flex flex-wrap items-center gap-2 text-[13px]">
          <input
            value={cerca}
            onChange={(e) => setCerca(e.target.value)}
            placeholder={t("af.cercaPh")}
            className="w-64 rounded-lg border border-border bg-background px-2 py-1 text-[13px]"
          />
          <select
            value={capoFiltro}
            onChange={(e) => setCapoFiltro(e.target.value)}
            className="rounded-lg border border-border bg-background px-2 py-1 text-[13px] text-foreground"
          >
            <option value="__tutti__">{t("af.tuttiCapi")}</option>
            {capiDelMese.map((c) => (
              <option key={c || "__nessuno__"} value={c}>
                {c || t("af.daAssegnare")}
              </option>
            ))}
          </select>
          <label className="flex items-center gap-1.5 text-xs text-muted-foreground">
            <input
              type="checkbox"
              checked={soloDaVerificare}
              onChange={(e) => setSoloDaVerificare(e.target.checked)}
            />
            {t("af.soloDaVerificare")}
          </label>
          <label className="flex items-center gap-1.5 text-xs text-muted-foreground">
            <input
              type="checkbox"
              checked={occasionali}
              onChange={(e) => setOccasionali(e.target.checked)}
            />
            {t("af.ancheOccasionali")}
          </label>
          <EsportaStampa
            nomeFile={`attivita-in-fatturazione-${mese}`}
            testata={testataCsv}
            righe={righeCsv}
            disabled={loading}
            className="ml-auto"
          />
        </div>
      </div>

      {loading && (
        <div className="rounded-2xl border border-border bg-card py-10 text-center text-sm text-muted-foreground shadow-[var(--shadow-card)]">
          <Loader2 className="inline-block h-5 w-5 animate-spin" />
        </div>
      )}

      {!loading && gruppi.length === 0 && (
        <div className="rounded-2xl border border-border bg-card py-10 text-center text-sm text-muted-foreground shadow-[var(--shadow-card)]">
          {t("af.nessuna")}
        </div>
      )}

      {/* --------------------------- Un blocco per capo --------------------------- */}
      {!loading &&
        gruppi.map((g) => {
          const nAttese = g.righe.filter((r) => !eOccasionale(r)).length;
          return (
            <div
              key={g.capo || "__nessuno__"}
              className="overflow-hidden rounded-2xl border border-border bg-card shadow-[var(--shadow-card)]"
            >
              <div
                className={`flex flex-wrap items-center gap-x-4 gap-y-1 px-5 py-3 ${g.capo ? "bg-slate-800 text-white" : "bg-amber-500 text-white"}`}
              >
                <div>
                  <div className="text-[10px] font-medium uppercase tracking-wider opacity-70">
                    {t("af.colCapo")}
                  </div>
                  <div className="text-lg font-bold leading-tight">
                    {g.capo || t("af.daAssegnare")}
                  </div>
                </div>
                <div className="ml-auto flex flex-wrap items-center gap-2 text-xs">
                  <span className="rounded-full bg-white/15 px-2.5 py-1">
                    {nAttese} {t("af.attesePiccolo")}
                  </span>
                  <span className="rounded-full bg-emerald-500 px-2.5 py-1 font-semibold">
                    {g.righe.filter((r) => r.attesa && r.stato === "fatturata").length}{" "}
                    {t("af.fatturatePiccolo")}
                  </span>
                  <span className="rounded-full bg-amber-400 px-2.5 py-1 font-semibold text-amber-950">
                    {g.motivate} {t("af.motivatePiccolo")}
                  </span>
                  <span
                    className={`rounded-full px-2.5 py-1 font-semibold ${g.daVerificare ? "bg-rose-500" : "bg-white/15"}`}
                  >
                    {g.daVerificare} {t("af.daVerificarePiccolo")}
                  </span>
                </div>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full min-w-[1200px] table-fixed text-[13px]">
                  <colgroup>
                    <col className="w-[8%]" />
                    <col className="w-[15%]" />
                    <col className="w-[20%]" />
                    <col className="w-[18%]" />
                    <col className="w-[12%]" />
                    <col className="no-print w-[12%]" />
                    <col />
                  </colgroup>
                  <thead>
                    <tr className="border-b border-border bg-muted/40 text-muted-foreground">
                      <th className={th}>{t("af.colFlag")}</th>
                      <th className={th}>{t("af.colCliente")}</th>
                      <th className={th}>{t("af.colAttivita")}</th>
                      <th className={th}>{t("af.colFattura")}</th>
                      <th className={th}>{t("af.colStoria")}</th>
                      <th className={`${th} no-print`}>{t("af.colCapo")}</th>
                      <th className={th}>{t("af.colNota")}</th>
                    </tr>
                  </thead>
                  <tbody>
                    {g.righe.map((r) => {
                      const inBozza = bozza?.chiave === r.chiave;
                      const occupata = salvando.has(r.chiave);
                      const conclusaQui = r.conclusa && r.conclusa.dal === meseAdd(mese, 1);
                      const altreDelCliente = tutte.some(
                        (x) =>
                          x.clienteKey === r.clienteKey &&
                          x.chiave !== r.chiave &&
                          x.capo !== r.capo,
                      );
                      return (
                        <Fragment key={r.chiave}>
                          <tr
                            className={`border-b border-border/50 align-top ${r.stato === "da_verificare" ? "bg-rose-50/60" : r.stato === "motivata" ? "bg-amber-50/50" : ""}`}
                          >
                            <td className="px-3 py-2">
                              {r.stato === "fatturata" ? (
                                <span
                                  className="inline-flex items-center gap-1.5 text-emerald-700"
                                  title={t("af.flagAutoTip")}
                                >
                                  <span className="flex h-5 w-5 items-center justify-center rounded bg-emerald-500 text-white">
                                    <Check className="h-3.5 w-3.5" strokeWidth={3} />
                                  </span>
                                  <span className="text-[11px] font-medium">{t("af.auto")}</span>
                                </span>
                              ) : (
                                <button
                                  type="button"
                                  disabled={occupata}
                                  onClick={() => (inBozza ? setBozza(null) : apriNota(r))}
                                  title={
                                    r.stato === "motivata"
                                      ? t("af.flagMotivataTip")
                                      : t("af.flagManoTip")
                                  }
                                  className="inline-flex items-center gap-1.5 disabled:opacity-50"
                                >
                                  <span
                                    className={`flex h-5 w-5 items-center justify-center rounded border-2 ${r.stato === "motivata" ? "border-amber-500 bg-amber-400 text-amber-950" : "border-rose-400 bg-white hover:bg-rose-100"}`}
                                  >
                                    {r.stato === "motivata" && (
                                      <Check className="h-3.5 w-3.5" strokeWidth={3} />
                                    )}
                                  </span>
                                  <span
                                    className={`text-[11px] font-medium ${r.stato === "motivata" ? "text-amber-800" : "text-rose-700"}`}
                                  >
                                    {r.stato === "motivata" ? t("af.aMano") : t("af.manca")}
                                  </span>
                                </button>
                              )}
                            </td>
                            <td className="px-3 py-2">
                              <button
                                type="button"
                                onClick={() =>
                                  setScheda({
                                    clienteKey: r.clienteKey,
                                    cliente: r.cliente,
                                    chiave: r.chiave,
                                    etichetta: r.etichetta,
                                  })
                                }
                                title={`${r.cliente}: ${t("af.apriFatture")}`}
                                className="block max-w-full truncate text-left font-medium underline decoration-border decoration-dotted underline-offset-4 hover:text-primary hover:decoration-primary"
                              >
                                {r.cliente}
                              </button>
                            </td>
                            <td className="px-3 py-2">
                              <div className="text-foreground">{r.etichetta}</div>
                              <div className="mt-0.5 flex flex-wrap gap-1">
                                {!r.attesa && r.stato === "fatturata" && (
                                  <span className="rounded bg-slate-100 px-1.5 text-[10px] font-medium text-slate-600">
                                    {t("af.badgeOcc")}
                                  </span>
                                )}
                                {conclusaQui && (
                                  <span className="rounded bg-slate-700 px-1.5 text-[10px] font-medium text-white">
                                    {t("af.badgeConclusa")}
                                  </span>
                                )}
                              </div>
                            </td>
                            <td className="px-3 py-2 text-[12px]">
                              {r.docs.length > 0 ? (
                                r.docs.map(docCella)
                              ) : r.ultimaFattura ? (
                                <div className="text-muted-foreground">
                                  <div>
                                    {t("af.ultima")}: <b>{etichettaMese(r.ultimoMese)}</b>
                                  </div>
                                  <div className="whitespace-nowrap">
                                    {r.ultimaFattura.numero} ·{" "}
                                    <span className="tabular-nums">
                                      {fmt(r.ultimaFattura.imponibile)}
                                    </span>
                                    {r.ultimaFattura.voci > 1 && (
                                      <span title={t("af.piuVoci")}> *</span>
                                    )}
                                  </div>
                                </div>
                              ) : (
                                <span className="text-muted-foreground">—</span>
                              )}
                            </td>
                            <td className="px-3 py-2">
                              <div className="flex items-end gap-1">
                                {r.storia.map((s, i) => (
                                  <div key={s.mese} className="flex flex-col items-center gap-0.5">
                                    <span
                                      title={`${etichettaMese(s.mese)}: ${t(`af.storia.${s.stato}`)}`}
                                      className={`block h-3.5 w-3.5 rounded-sm border ${PUNTO[s.stato]} ${i === r.storia.length - 1 ? "ring-2 ring-foreground/30 ring-offset-1" : ""}`}
                                    />
                                    <span className="text-[9px] leading-none text-muted-foreground">
                                      {meseBreve(s.mese)}
                                    </span>
                                  </div>
                                ))}
                              </div>
                            </td>
                            <td className="no-print px-3 py-2">
                              <SelectVocab
                                value={capoScritto(r)}
                                opzioni={capiNoti}
                                placeholder={r.capoAuto || t("af.daAssegnare")}
                                disabled={occupata}
                                onSelect={(v) => void salvaCapo(r, v)}
                                onTesto={(v) => setCapoBozze((d) => ({ ...d, [r.chiave]: v }))}
                                onBlur={() => capoAlBlur(r)}
                                className={`w-full rounded border bg-background px-1.5 py-0.5 text-[12px] text-foreground ${r.capoAMano ? "border-primary" : "border-border"}`}
                              />
                              {r.capoSuo && altreDelCliente && (
                                <button
                                  type="button"
                                  disabled={occupata}
                                  onClick={() =>
                                    void manda(r.chiave, {
                                      tipo: "capoCliente",
                                      clienteKey: r.clienteKey,
                                      capo: r.capo,
                                    })
                                  }
                                  className="mt-1 block max-w-full truncate text-left text-[10px] text-primary underline-offset-2 hover:underline"
                                  title={`${t("af.tuttoCliente")} ${r.cliente}`}
                                >
                                  {t("af.tuttoCliente")} {r.cliente}
                                </button>
                              )}
                            </td>
                            <td className="px-3 py-2 text-[12px]">
                              {r.motivo && !inBozza ? (
                                <div>
                                  <div className="text-foreground">{r.motivo.n}</div>
                                  <div className="mt-0.5 text-[10px] text-muted-foreground">
                                    {r.motivo.da} · {dataIt(r.motivo.il)}
                                  </div>
                                </div>
                              ) : r.stato === "da_verificare" && !inBozza ? (
                                <button
                                  type="button"
                                  onClick={() => apriNota(r)}
                                  className="no-print inline-flex items-center gap-1 whitespace-nowrap rounded border border-rose-300 bg-white px-2 py-0.5 text-[11px] font-medium text-rose-700 hover:bg-rose-100"
                                >
                                  <TriangleAlert className="h-3 w-3" /> {t("af.scriviPerche")}
                                </button>
                              ) : null}
                            </td>
                          </tr>
                          {inBozza && bozza && (
                            <tr className="no-print border-b border-border/50 bg-amber-50">
                              <td />
                              <td colSpan={6} className="px-3 pb-3 pt-1">
                                <div className="text-[11px] font-semibold text-amber-900">
                                  {t("af.notaTitolo")} {etichettaMese(mese)}
                                </div>
                                <textarea
                                  autoFocus
                                  value={bozza.nota}
                                  maxLength={NOTA_MAX}
                                  rows={2}
                                  onChange={(e) => setBozza({ ...bozza, nota: e.target.value })}
                                  placeholder={t("af.notaPh")}
                                  className="mt-1 w-full max-w-3xl rounded-lg border border-amber-300 bg-white px-2 py-1.5 text-[13px] text-foreground"
                                />
                                <div className="mt-1.5 flex flex-wrap items-center gap-3">
                                  <label className="flex items-center gap-1.5 text-[12px] text-foreground">
                                    <input
                                      type="checkbox"
                                      checked={bozza.conclusa}
                                      onChange={(e) =>
                                        setBozza({ ...bozza, conclusa: e.target.checked })
                                      }
                                    />
                                    {t("af.conclusaCheck")}
                                  </label>
                                  <span
                                    className={`text-[11px] ${bozza.nota.trim().length < NOTA_MIN ? "text-rose-700" : "text-muted-foreground"}`}
                                  >
                                    {bozza.nota.trim().length < NOTA_MIN
                                      ? t("af.notaObbl")
                                      : `${bozza.nota.trim().length}/${NOTA_MAX}`}
                                  </span>
                                  <span className="ml-auto flex items-center gap-2">
                                    {r.motivo && (
                                      <button
                                        type="button"
                                        disabled={occupata}
                                        onClick={async () => {
                                          const ok = await manda(r.chiave, {
                                            tipo: "togli",
                                            chiave: r.chiave,
                                            mese,
                                          });
                                          if (ok) setBozza(null);
                                        }}
                                        className="inline-flex items-center gap-1 rounded-lg border border-border bg-background px-2.5 py-1 text-[12px] text-foreground hover:bg-secondary"
                                      >
                                        <RotateCcw className="h-3 w-3" /> {t("af.togli")}
                                      </button>
                                    )}
                                    <button
                                      type="button"
                                      onClick={() => setBozza(null)}
                                      className="rounded-lg border border-border bg-background px-2.5 py-1 text-[12px] text-foreground hover:bg-secondary"
                                    >
                                      {t("common.cancel")}
                                    </button>
                                    <button
                                      type="button"
                                      disabled={occupata || bozza.nota.trim().length < NOTA_MIN}
                                      onClick={() => void salvaNota()}
                                      className="inline-flex items-center gap-1 rounded-lg bg-primary px-3 py-1 text-[12px] font-semibold text-primary-foreground disabled:cursor-not-allowed disabled:opacity-50"
                                    >
                                      {occupata && <Loader2 className="h-3 w-3 animate-spin" />}
                                      {t("af.salvaNota")}
                                    </button>
                                  </span>
                                </div>
                              </td>
                            </tr>
                          )}
                        </Fragment>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          );
        })}

      {!loading && (
        <div className="rounded-2xl border border-border bg-card px-5 py-3 text-[11px] text-muted-foreground shadow-[var(--shadow-card)]">
          <div className="mb-1.5 flex flex-wrap items-center gap-x-4 gap-y-1">
            {(["fatturata", "motivata", "mancante", "nessuna"] as const).map((s) => (
              <span key={s} className="inline-flex items-center gap-1.5">
                <span className={`block h-3 w-3 rounded-sm border ${PUNTO[s]}`} />
                {t(`af.storia.${s}`)}
              </span>
            ))}
            <span>* {t("af.piuVoci")}</span>
          </div>
          {t("af.nota")}
        </div>
      )}
      {scheda && (
        <FattureClienteFinestra
          cliente={scheda.cliente}
          lista={fattureScheda}
          chiave={scheda.chiave}
          etichetta={scheda.etichetta}
          ultimoFatturato={ultimoFatturatoScheda}
          onChiudi={() => setScheda(null)}
        />
      )}
    </div>
  );
}
