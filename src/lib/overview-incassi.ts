// Overview incassi: come si leggono i nomi dei clienti e quali stanno sotto
// un totale solo (Simone 21/12/2026: "unifica le univex che poi si aprono
// con un +, quelle che finiscono con competenza mettile sulla stessa riga").
// Logica pura: la pagina la usa per le righe e per l'esportazione.

/** Valori di una riga: uno per colonna (mesi o anni) e il totale. */
export interface ValoriOverview {
  valori: number[];
  tot: number;
}
/** Riga dell'overview: il nome e i suoi valori. Con `membri` è il totale di
 *  un gruppo, che col "+" si apre nelle società. */
export type RigaOverview = readonly [
  string,
  ValoriOverview & { membri?: readonly (readonly [string, ValoriOverview])[] },
];

/** Le code che la banca attacca al nome di chi paga ("univex freight srl
 *  competenza", "univex healthcare srl in conto"): è la stessa società. */
const CODA_BANCA = /\s+(?:competenza|in\s+conto)\s*$/i;

/** Il nome senza la coda della banca. Un nome fatto solo della coda resta
 *  com'è. */
export function senzaCodaBanca(nome: string): string {
  let out = nome.trim();
  for (let i = 0; i < 3 && CODA_BANCA.test(out); i++) out = out.replace(CODA_BANCA, "").trim();
  return out || nome.trim();
}

/** Clienti da mostrare sotto un totale solo: una società sta nel gruppo se il
 *  suo nome contiene una di queste parole. */
export interface GruppoOverview {
  nome: string;
  token: readonly string[];
}
export const GRUPPI_OVERVIEW: readonly GruppoOverview[] = [{ nome: "Univex", token: ["univex"] }];

const perTotale = (a: readonly [string, ValoriOverview], b: readonly [string, ValoriOverview]) =>
  b[1].tot - a[1].tot || a[0].localeCompare(b[0], "it");

/** Mette sotto una riga sola le società di ogni gruppo (servono almeno due
 *  società presenti). L'ordine resta per totale, dal più grande. */
export function raggruppaOverview(
  righe: readonly (readonly [string, ValoriOverview])[],
  gruppi: readonly GruppoOverview[] = GRUPPI_OVERVIEW,
): RigaOverview[] {
  const out: RigaOverview[] = [];
  const presi = new Set<number>();
  for (const g of gruppi) {
    const idx = righe
      .map((r, i) => ({ i, nome: r[0].toLowerCase() }))
      .filter((x) => !presi.has(x.i) && g.token.some((tk) => x.nome.includes(tk)))
      .map((x) => x.i);
    if (idx.length < 2) continue;
    const membri = idx.map((i) => righe[i]).sort(perTotale);
    const colonne = membri[0][1].valori.length;
    const valori = Array.from({ length: colonne }, (_, c) =>
      membri.reduce((s, m) => s + (m[1].valori[c] ?? 0), 0),
    );
    const tot = membri.reduce((s, m) => s + m[1].tot, 0);
    for (const i of idx) presi.add(i);
    out.push([g.nome, { valori, tot, membri }]);
  }
  righe.forEach((r, i) => {
    if (!presi.has(i)) out.push([r[0], r[1]]);
  });
  return out.sort(perTotale);
}

/** Le righe una per società, senza i totali dei gruppi: per l'esportazione,
 *  dove un totale in più farebbe contare due volte. */
export function righePiatteOverview(
  righe: readonly RigaOverview[],
): (readonly [string, ValoriOverview])[] {
  return righe.flatMap((r) => (r[1].membri ? [...r[1].membri] : [[r[0], r[1]] as const]));
}
