// DR Portal — Registro release (Novità).
//
// Ogni nuova versione aggiunge un blocco in testa a `RELEASES`. La pagina
// Novità visualizza i blocchi in ordine cronologico decrescente (dal più
// recente al più vecchio). Predisposto per l'evoluzione futura: basta
// prependere un nuovo oggetto `Release` per rendere disponibile la
// changelog nella UI, senza modificare la pagina.

export type ReleaseTag = "feature" | "improvement" | "fix" | "security";

/** Destinatari di una novità: la pagina Novità mostra a ogni utente solo le
 *  voci che lo riguardano.
 *  - "tutti"     — visibile a chiunque (default)
 *  - "gestione"  — responsabili, operatori, autorizzatori e amministratori
 *  - "direzione" — solo direzione (DR005) e amministratori */
export type ReleaseAudience = "tutti" | "gestione" | "direzione";

export interface ReleaseEntry {
  title: string;
  description?: string;
  tag?: ReleaseTag;
  audience?: ReleaseAudience;
}

export interface Release {
  version: string;
  /** Data di rilascio in formato ISO (YYYY-MM-DD). */
  date: string;
  /** Nome sintetico della release, opzionale. */
  codename?: string;
  /** A cura di (curatore/autore della release), opzionale. */
  author?: string;
  /** Elenco novità pubblicate con questa versione. */
  entries: ReleaseEntry[];
}

export const RELEASES: readonly Release[] = [
  {
    version: "1.133.4",
    date: "2026-12-23",
    entries: [
      {
        title: 'Fatture: "Completa dagli XML" corregge anche le fatture rovinate di agosto',
        description:
          "Dodici fatture del 2026 (dieci attive e due passive, con data tra il 3 e il 10 agosto) erano entrate nei primi giorni della sincronizzazione con Aruba con dei campi rovinati: tipo documento vuoto, un imponibile o un'IVA a zero, caratteri strani nel metodo di pagamento, nel tipo o nella descrizione. Erano i segni della firma digitale rimasti in mezzo al testo; dal 18 agosto il difetto non si ripete più. Il pulsante prima le saltava, perché una descrizione ce l'hanno: ora le riconosce, riscarica l'XML da Aruba e corregge solo i campi vuoti o sporchi, senza toccare i dati buoni. Si filtra agosto, si preme una volta nelle attive e una nelle passive.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.133.3",
    date: "2026-12-23",
    entries: [
      {
        title: "Cassa: la stima dei carburanti resta fino al giorno dell'addebito",
        description:
          "La stima di una fattura ricorrente usciva dal foglio il giorno dopo quello in cui la fattura era attesa. Se la fattura tardava, l'addebito spariva: è successo con Enilive, circa 15.000 al 30/12. Ora la stima resta finché arriva la fattura vera, che prende il suo posto, oppure fino al giorno dell'addebito. Se la fattura è in ritardo la riga lo dice: \"fattura del 15/12 non ancora arrivata\".",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.133.1",
    date: "2026-12-21",
    entries: [
      {
        title: "Cassa: lo spostamento con la freccia si può annullare",
        description:
          "La freccia nelle caselle vuote sposta una riga delle uscite con un clic solo: basta un clic sbagliato per toglierla dallo Standby. Ora dopo lo spostamento compare per otto secondi un avviso col nome della riga e il pulsante Annulla, che la rimette dov'era, con la sua divisione se era divisa.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.133.0",
    date: "2026-12-21",
    entries: [
      {
        title: "Costi appalti: il portale legge i file mensili",
        description:
          'Da fine novembre i costi non stanno più in un file per settimana ma in un file per mese, nella sottocartella Costi ("Analisi costi appalti Dicembre"). Il portale ora legge anche quelli, da solo come prima: ogni colonna del file diventa una settimana. Con la prima lettura arrivano le settimane da giugno a oggi.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Costi appalti: le settimane a cavallo di due mesi tornano intere",
        description:
          "Nel file mensile la settimana tra due mesi è spezzata in due colonne, una per file. Il portale somma i due pezzi e la mostra da lunedì a domenica. Le settimane non ancora compilate, che hanno solo i costi fissi, non si leggono. Dove c'è sia il file mensile sia quello settimanale vale il mensile, che è quello aggiornato.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.132.0",
    date: "2026-12-21",
    entries: [
      {
        title: "Cassa proprietà: una riga delle uscite si divide tra le colonne",
        description:
          'Il pulsante ÷ accanto al nome apre quattro caselle sulla riga: Uscite, 1-N del mese dopo, Standby e Standby 2. Si scrive quanto va in ognuna; quello che resta da mettere si legge accanto al nome e Invio lo mette nella casella vuota. La riga resta una sola, con l\'etichetta "divisa" e il totale. Esempio: 8.000 da pagare subito e il resto dal 1 al 15.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: la riga divisa si adatta se il totale cambia",
        description:
          "Se arriva un'altra fattura dello stesso fornitore la differenza va nella colonna dove la riga starebbe da sola; se una parte viene pagata si toglie dalla colonna più vicina. La riga porta l'etichetta \"da rivedere\" finché non la si ricontrolla. La freccia su una colonna vuota la riunisce. Ogni divisione finisce nel Registro modifiche.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.131.1",
    date: "2026-12-21",
    entries: [
      {
        title: "Cassa proprietà: le righe a mano si cambiano una per una sul foglio",
        description:
          "Due righe scritte a mano con lo stesso nome finivano chiuse sotto una riga sola col totale, e quel totale non si poteva toccare. Ora restano una sotto l'altra: su ognuna si clicca il numero per l'importo, il nome per rinominarla, \"attesa\" per la data, e la × a bordo riga la elimina.",
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: l'entrata a mano con la data lontana non entra nel Reale",
        description:
          "Un'entrata scritta a mano con la data oltre il periodo finiva tra gli incassi del periodo e gonfiava il Reale. Ora segue la sua data come le fatture: oltre il periodo sta nel blocco delle fatture future, in fondo alle entrate, fuori dal conto. Con una data dentro il periodo torna a contare.",
        tag: "fix",
        audience: "direzione",
      },
      {
        title: "Overview incassi: le Univex sotto un totale, col + per aprirle",
        description:
          'Le società Univex stanno su una riga sola col totale mese per mese; il + davanti al nome le apre una sotto l\'altra. Gli incassi che la banca scrive con "competenza" o "in conto" in fondo al nome non fanno più una riga a parte: vanno sulla riga della società. Il totale in fondo non cambia.',
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Overview incassi: barra di scorrimento e nome fermo a sinistra",
        description:
          "La tabella ha la barra orizzontale sempre in vista. Scorrendo a destra il nome del cliente resta fermo; scorrendo in giù restano fermi i mesi in alto e i totali in basso.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.131.0",
    date: "2026-12-21",
    entries: [
      {
        title: "Cassa proprietà: il registro delle modifiche",
        description:
          "Sotto il foglio c'è la riga \"Registro modifiche\". Aperta, mostra una riga per ogni cosa cambiata, dalla più recente: quando, chi, quale riga, che cosa, com'era prima e com'è dopo. Entrano gli importi corretti a mano, gli spostamenti di colonna, le note, le righe a mano aggiunte o eliminate, le righe tolte dal foglio, gli acconti, il saldo scritto a mano e il periodo. Lo scrive il server a ogni salvataggio e nessuno lo può ritoccare. Parte da oggi: le modifiche di prima non ci sono.",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: la stima dice quando arriva l'addebito",
        description:
          "Le righe di stima dei carburanti dicevano solo \"fattura attesa il 15\" e sono state scambiate per il RID appena passato. Ora accanto al nome si legge quando è previsto l'addebito e qual è l'ultimo che la banca ha già preso da quel fornitore, con data e importo.",
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: passato il giorno della stima, la stima va a zero",
        description:
          "La stima di una fattura ricorrente vale fino al giorno in cui la fattura è attesa. Dal giorno dopo esce dal foglio da sola, senza azzerarla a mano. Quando arriva la fattura vera entra lei, con la sua scadenza.",
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: RID e RiBa di fine mese restano nel mese",
        description:
          "Una RiBa o un RID che scadono l'ultimo giorno del mese finivano nel periodo dei primi giorni del mese dopo, come i bonifici. La banca però li prende il giorno scritto: ora stanno tra le Uscite del mese. Al 21/12/2026 erano la RiBa di Califano Carrelli e il RID di Kion, 8.647,79 in tutto. Per i bonifici di fine mese non cambia nulla.",
        tag: "fix",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: riconosciuti in banca gli addebiti di Eni, TIM e CON.S.A.T.",
        description:
          'Tre addebiti passavano in banca ma le fatture restavano tra le uscite, perché la banca scrive il nome in un altro modo: "Eni Spa" per le fatture di Enilive, un nome di tre lettere per TIM, la sigla coi punti per CON.S.A.T. Ora vengono riconosciuti, sempre con l\'importo uguale al centesimo, nella Cassa e nella pagina "Da correggere su Aruba". Quello che veniva riconosciuto prima resta riconosciuto.',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.130.1",
    date: "2026-12-18",
    entries: [
      {
        title: "Utenze telefoniche: la colonna Sede",
        description:
          "Ogni numero ha ora la sua sede, accanto all'utente. Si sceglie dalla tendina sulla riga: Ufficio Fiano Romano, Ufficio Milano, oppure \"Altro\" per scriverne una a mano, che poi resta tra le scelte. Si salva da sola appena scelta. Nel foglio Excel dell'ufficio la sede non c'è: quella scritta sul portale resta anche quando si incolla un elenco nuovo. Esce anche nel CSV e nella stampa.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.130.0",
    date: "2026-12-18",
    entries: [
      {
        title: "Finanze: la scheda Utenze telefoniche",
        description:
          "In Finanze, accanto a Costi appalti, c'è la scheda Utenze telefoniche: il foglio Excel dei numeri dell'azienda portato sul portale. Una riga per numero, con chi lo usa, le due voci di costo, l'IVA, il totale, le note e la rata. L'elenco si carica con \"Incolla da Excel\": si copia la tabella dal foglio, si incolla, si vede subito cosa è stato letto e si conferma. Quattro blocchi con le stesse colonne: linee attive, numeri non attivi che pagano solo la rata di attivazione, telefoni a rate, linea fissa. In alto il totale del mese e quante linee attive sono ancora da identificare; le rate arrivate all'ultima sono in verde. Dal portale si correggono solo il nome di chi usa il numero e le note.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.129.1",
    date: "2026-12-11",
    entries: [
      {
        title: "Stipendi: il primo mese di un appalto nuovo non fa da base alla stima",
        description:
          "iMile è partito a novembre 2026 e il foglio di novembre è un mese parziale. La stima di dicembre nella Cassa proprietà, fatta sulla media, usciva uguale a novembre. Ora, finché il mese parziale è l'ultimo caricato, iMile si stima col suo mese pieno: 20.320,00 su 16 persone, e sulla riga c'è scritto \"mese pieno\". Quando arriva il foglio di dicembre la stima del mese dopo si fa su dicembre da solo, senza la media col mese parziale. Dal mese successivo torna la media di sempre.",
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Stipendi: Posta Doc Magazzino stimato fino a dicembre",
        description:
          "L'appalto Posta Doc è chiuso da settembre, ma tre persone del Magazzino restano per ora fino al 31/12. La Cassa proprietà stima i loro stipendi anche per dicembre e non più da gennaio. Per il resto di Posta Doc non cambia niente.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.129.0",
    date: "2026-12-11",
    entries: [
      {
        title: "Cassa proprietà: le scadenze fiscali si spostano una per una",
        description:
          "Un clic su Fiscale, IVA o Banca apre la finestra con le scadenze della riga. Per ognuna ci sono tre pulsanti: Con le altre, Standby e Standby 2. Standby o Standby 2 toglie quella scadenza dalla riga e la mette su una riga a parte del foglio, nella colonna scelta. Con le altre la riporta nella riga. Con le spunte se ne spostano più insieme. In cima i totali: quanto resta con le altre, quanto è in Standby e quanto in Standby 2. Se nel file dello scadenzario cambia l'importo la scadenza resta dov'è, quando è pagata esce dal foglio. Prima la riga si spostava solo tutta insieme. Nel Manuale la voce nuova nella Cassa proprietà.",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Stipendi: il foglio del mese compilato a metà non svuota più la Cassa",
        description:
          "Il foglio del mese di Stipendi Dr si compila un po' alla volta. Letto a metà, la Cassa proprietà contava solo le righe già scritte e perdeva gli altri stipendi. Ora, finché in un appalto le righe senza importo sono più di quelle compilate, per quelle persone resta la stima, su una riga a parte con scritto \"senza importo nel foglio\". Quando l'appalto è compilato la stima sparisce da sola. Lo zero scritto vuol dire che quel mese la persona non prende niente, e non viene stimata.",
        tag: "fix",
        audience: "direzione",
      },
      {
        title: "Stipendi: il TFR non si conta due volte",
        description:
          'Nel foglio di Stipendi Dr il saldo ora comprende già il TFR. La Cassa proprietà sommava anche la colonna TFR e lo contava due volte: sul foglio di novembre erano 6.292,43 in più. Ora il portale lo capisce riga per riga: la riga del TFR prende la sua parte del saldo e la riga degli stipendi il resto. Nella scheda Stipendi il riquadro del mese scrive "di cui TFR da liquidare" quando è dentro al saldo.',
        tag: "fix",
        audience: "direzione",
      },
      {
        title: "Stipendi: MS Express chiuso con ottobre",
        description:
          "Da novembre 2026 la stima degli stipendi nella Cassa proprietà non conta più l'appalto MS Express.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.128.0",
    date: "2026-12-09",
    entries: [
      {
        title: "Finanze: la scheda Attività in fatturazione",
        description:
          "Accanto a Fatture attive c'è la scheda \"Attività in fatturazione\": mese per mese elenca le attività che di solito fatturiamo, divise per capo progetto. La spunta Fatturata si mette da sola quando la fattura è in archivio, con numero, data e imponibile. Dove manca la mette il capo progetto, e il portale non la salva senza una nota che dica perché la fattura non c'è. L'elenco si costruisce da solo dalle fatture attive (il mese è quello scritto in fattura) e il capo progetto parte da \"Chi se ne occupa\" della scheda Fornitori; si cambia dalla tendina sulla riga, per una sola attività o per tutto il cliente. Per ogni attività si vedono gli ultimi sei mesi e l'ultima fattura emessa. Un clic sul nome del cliente apre le sue ultime fatture presenti su Aruba, con in evidenza quelle dell'attività. Solo fatture attive. Nel Manuale la voce nuova in Fatture.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.127.2",
    date: "2026-12-04",
    entries: [
      {
        title: "Stipendi: la spunta Pagato sul TFR",
        description:
          "Nel riquadro \"TFR da liquidare\" della scheda Stipendi c'è la colonna Pagato, una spunta per persona: chi è spuntato non esce più nella Cassa proprietà. Si può spuntare anche chi non ha una riga nella tabella, per esempio un cessato che non è più nel file dei costi. La spunta ora vale anche quando lo stesso nome è scritto in due modi nei due file (per esempio Anna Maria in un file e Annamaria nell'altro: la riga era spuntata e il TFR restava tra le uscite).",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.127.1",
    date: "2026-12-04",
    entries: [
      {
        title: "Cassa proprietà: Standby e Standby 2 restano al cambio del mese",
        description:
          'Dal 1° dicembre i clienti messi nello Standby 2 a novembre erano tornati tra gli entranti (15 clienti, 1.022.130,95: SG Logistics, Innovative, Vally, SAI, VID e altri) e la data 5/12 scritta su Ceva era sparita. Le decisioni erano salvate insieme al mese. Ora standby, note e date scritte a mano seguono la riga da un mese all\'altro, senza rifarle. Vale anche per le uscite: standby e nota seguono il fornitore quando la fattura passa da "oltre" a "1-N" a "Uscite" (erano tornati tra le uscite F.lli Chadid, Jungheinrich e Modyf).',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.127.0",
    date: "2026-11-30",
    entries: [
      {
        title: "Stipendi e Cassa proprietà: il TFR da liquidare",
        description:
          'Il portale ora legge la colonna TFR del file "Stipendi Dr" (c\'è dal foglio di ottobre 2026). Nella Cassa proprietà il TFR è una riga a parte per appalto, accanto agli stipendi; nella scheda Stipendi c\'è il riquadro "TFR da liquidare" con le persone e gli importi. Entra alla prossima lettura dei file, o col pulsante "Aggiorna dai file".',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.126.1",
    date: "2026-11-20",
    entries: [
      {
        title: "Cassa proprietà: Ceva negli incassi 1-15 dicembre",
        description:
          "La data 5/12 scritta su Ceva tirava al 5/12 anche due fatture che scadono dopo il 15/12 (18/12 e 09/01): negli incassi 1-15 dicembre risultavano 9.225,67 invece di 8.776,37. Ora la data scritta sul cliente sposta solo le fatture già scadute o che scadono prima; le altre tengono la loro scadenza.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.126.0",
    date: "2026-11-20",
    entries: [
      {
        title: "Storico estratti: a quale movimento è abbinata una distinta",
        description:
          "La scritta verde di ogni distinta (\"agganciata al movimento del…\") si clicca: in cima alla finestra c'è l'elenco dei movimenti di banca abbinati, con data, importo, controparte, causale e conto, e come è stata abbinata. Se ci sono altre uscite con la stessa somma negli stessi giorni, sono segnalate in giallo. Quando le uscite uguali sono più di una si abbina la più vicina per data.",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Storico estratti: solo le distinte con più pagamenti",
        description:
          'Il report della banca porta anche i bonifici singoli, che finivano in elenco come "1 × importo". Ora in elenco ci sono solo le distinte con più pagamenti. I pagamenti singoli restano in archivio, ma non mettono più il badge sul movimento e nei Movimenti non lo sostituiscono.',
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: da incassare, compensazione e netto sempre in vista",
        description:
          'Sotto il nome di ogni cliente con una compensazione c\'è scritto il conto: "da incassare 97.696,88 − compensazione 12.000,00 = netto 85.696,88". Prima si leggeva solo passando il mouse sulla pillola "al netto".',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.125.0",
    date: "2026-11-19",
    entries: [
      {
        title: "Cassa proprietà: il riquadro delle fatture future",
        description:
          'In fondo alle entrate c\'è il blocco "Fatture future": le fatture aperte che scadono dopo il periodo (per esempio dal 16/12 in poi). Prima non si vedevano. Sono fuori dal conto: non entrano negli entranti né nella cassa, e non le toccano acconti e compensazioni. Scrivendo una data dentro il periodo la fattura rientra tra gli incassi.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: Number 1 torna tra gli incassi del 15/12",
        description:
          'La fattura di Number 1 in scadenza il 15/12 era sparita dal foglio: un "nascondi" messo sul cliente il 17/11 per due fatture già pagate ha coperto anche quella, quando il periodo è passato da 1-5 a 1-15 dicembre. Ora il nascondi vale solo per la riga su cui è messo.',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.124.2",
    date: "2026-11-19",
    entries: [
      {
        title:
          "Cassa proprietà: la scheda del cliente dice quando è l'acconto a tenere le fatture in Standby",
        description:
          'Se la società ha un acconto, in cima alla scheda c\'è un riquadro giallo con l\'importo e il pulsante "Togli l\'acconto". Le fatture che l\'acconto tiene nello Standby sono segnate "per l\'acconto". Prima risultavano "Entranti" anche se nel foglio erano nello Standby, e non si riusciva a spostarle.',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.124.1",
    date: "2026-11-19",
    entries: [
      {
        title: "Cassa proprietà: dallo Standby si torna tra le entranti con un clic",
        description:
          'Sulle righe mandate in Standby fattura per fattura ora c\'è il pulsante "↩ Entranti", accanto a quello per lo Standby 2. Prima per riportarle tra le entranti bisognava riaprire la scheda del cliente.',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.124.0",
    date: "2026-11-19",
    entries: [
      {
        title: "Cassa proprietà: gli incassi nel periodo delle uscite hanno il loro blocco",
        description:
          'Tra le entrate c\'è il blocco "Incassi 1-N" (per esempio "Incassi 1-15 dicembre"): le attese con la data dopo la fine del mese, nello stesso periodo della colonna "1-N" delle uscite e con lo stesso colore. Gli Entranti restano quelli attesi entro la fine del mese. Nel conto in alto una riga dice quanto degli entranti cade in quel periodo.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: 'Cassa proprietà: l\'importo in "Entra ora" si chiama acconto',
        description:
          'Quello che scrivi nella colonna "Entra ora" ora si chiama acconto, non più accordo: è quanto il cliente paga adesso. Cambiano solo le parole: la pillola sulla riga, il riquadro "Acconti e compensazioni" e le colonne del Resoconto. La parola accordo resta solo per lo Standby, che è in attesa di accordo.',
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: Standby = in attesa di accordo, Standby 2 = perse",
        description:
          'I due standby delle entrate ora dicono quello che sono. Standby: in attesa di accordo, per poterle recuperare. Standby 2: perse. Lo Standby non è più descritto come "da incassare più avanti": gli incassi futuri stanno nel loro blocco.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.123.0",
    date: "2026-11-19",
    entries: [
      {
        title: "Cassa proprietà: Univex sotto un totale solo",
        description:
          'Tra le entrate attese Univex Srl, Univex Freight, Univex Healthcare e Nolvex stanno sotto una riga sola, "Univex totale". Il + la apre e si vedono le quattro società come prima, ognuna con le sue fatture, il suo accordo e i suoi pulsanti.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: 'Cassa proprietà: tolto il "Da sollecitare"',
        description:
          'Il pulsante "Sollecita" e il blocco "Da sollecitare" non ci sono più. Le fatture che erano state segnate sono di nuovo tra le entranti, dove già contavano: i totali non cambiano.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.122.1",
    date: "2026-11-19",
    entries: [
      {
        title: "Cassa proprietà: una linea netta tra entrate e uscite",
        description:
          "Tra le colonne delle entrate e quelle delle uscite c'è una fascia scura per tutta l'altezza del foglio, intestazioni comprese: si vede subito dove finiscono le une e cominciano le altre.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.122.0",
    date: "2026-11-19",
    entries: [
      {
        title: "Cassa proprietà: lo standby si sceglie fattura per fattura",
        description:
          'Un clic sul nome del cliente apre le sue fatture aperte: per ognuna scegli se va tra le Entranti, nello Standby (da incassare più avanti) o nello Standby 2 (non le incasseremo). Puoi spostarne una alla volta oppure spuntarne più insieme. Nel foglio le fatture scelte stanno nel loro blocco con l\'etichetta "scelta", le altre dello stesso cliente restano entranti.',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.121.1",
    date: "2026-11-18",
    entries: [
      {
        title: "Resoconto: le fatture di prima del 2025 non danno più una differenza finta",
        description:
          "Nel confronto tra fatture ed estratto conto una fattura di prima del 2025 che Aruba dà per saldata ora è contata per intero. Il portale legge le rate dei pagamenti solo dal 2025: se di una fattura vecchia ne vedeva una sola, contava pagata solo quella e mostrava una differenza che non esiste. Una riga sotto i numeri dice quali fatture sono state contate per intero.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.121.0",
    date: "2026-11-18",
    entries: [
      {
        title: "Cassa proprietà: gli incassi già arrivati in banca non contano due volte",
        description:
          'Quando un cliente paga, il foglio lo riconosce dai movimenti di banca anche se l\'incasso non è ancora registrato su Aruba, e toglie l\'importo dalle sue fatture attese. Sceglie le fatture dall\'importo, dal numero citato nel bonifico o dal mese ("competenza agosto"). Sotto il foglio la riga "Già incassate in banca" elenca cosa è stato tolto; la × rimette a posto un aggancio sbagliato.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: un accordo già incassato si scala da solo",
        description:
          "Un accordo scritto in \"Entra ora\" ricorda il giorno in cui è stato scritto: i bonifici di quella società arrivati da quel giorno lo scalano. Se l'accordo è 12.000 e ne arrivano 12.000, non entra più nulla. Dal mese dopo riparte intero. Per gli accordi già scritti basta riscrivere l'importo.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.120.0",
    date: "2026-11-17",
    entries: [
      {
        title: "Fiscale: lo scadenzario si aggiorna da solo",
        description:
          'Il portale legge da solo lo scadenzario fiscale dalla cartella condivisa "Fiscale": ogni volta che il file viene salvato, alla prima apertura dei Flussi, della Cassa proprietà o della scheda Fiscale. Non serve più caricarlo a mano. Le scadenze segnate pagate nel file escono subito dalle uscite della Cassa, così non contano due volte insieme al saldo della banca. Un avviso dice quante scadenze sono cambiate.',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.119.1",
    date: "2026-11-17",
    entries: [
      {
        title: "Cassa proprietà: i totali restano sempre in vista",
        description:
          "Sotto le intestazioni del foglio c'è una riga con i totali che resta ferma mentre si scorre: a sinistra Entranti, Standby e gli altri blocchi delle entrate, a destra le quattro colonne delle uscite. Scendendo tra le voci i totali non spariscono più.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.119.0",
    date: "2026-11-16",
    entries: [
      {
        title: "Cassa proprietà: accordi e compensazioni, il conto società per società",
        description:
          'Sotto il foglio c\'è il riquadro "Accordi e compensazioni". Per ogni società con un accordo o una compensazione si legge il conto in fila: fatture attese, meno compensazione, uguale debito residuo; poi quanto entra ora e quanto resta da incassare. Le fatture coperte da una compensazione non spariscono più senza spiegazione. La × toglie una compensazione dal conto. Un accordo rimasto senza fatture si vede e si può togliere.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Resoconto: l'accordo e il residuo di ogni società",
        description:
          "Nella tabella \"Saldo per controparte\" compaiono due colonne: l'accordo scritto nella Cassa (quanto entra ora) e il residuo dopo l'accordo. Così per ogni società si vede il quadro intero: quanto ci deve, quanto le dobbiamo, quanto paga adesso e quanto resta.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.118.0",
    date: "2026-11-13",
    entries: [
      {
        title: "Cassa proprietà: le uscite tornano in una lista sola",
        description:
          "Le uscite non sono più divise in blocchi per colonna: stanno di nuovo in una lista sola in ordine di scadenza, come prima. Spostando una voce da una colonna all'altra la riga resta al suo posto. In cima c'è una riga coi totali delle quattro colonne. I blocchi per colonna restano a richiesta, col pulsante \"Ordine uscite: per colonna\"; riaprendo la Cassa si riparte sempre dalla lista.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.117.0",
    date: "2026-11-13",
    entries: [
      {
        title: "Costi appalti: i file si leggono da soli dalla cartella",
        description:
          'I file settimanali dei costi non si caricano più a mano. Il portale guarda la cartella condivisa Operativo / Analisi, dove i file "Costi WK" vengono già salvati, e legge da solo quelli nuovi o cambiati: all\'apertura della scheda e col pulsante "Leggi dalla cartella". Si leggono anche i file col tracciato più vecchio.',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.116.0",
    date: "2026-11-13",
    entries: [
      {
        title: 'Finanze: nuova scheda "Costi appalti"',
        description:
          "Il file settimanale dei costi (un foglio di Excel per appalto) si carica nel portale e diventa una pagina: ricavi, costi voce per voce, MOL 1 e margine. I clienti si accendono e si spengono per vedere solo i loro costi; con un cliente solo si leggono anche le descrizioni scritte nel file. Caricando più settimane si forma l'andamento.",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: niente più numeri negativi tra le entrate",
        description:
          'Le compensazioni non sono più righe negative tra gli entranti. Quello che dobbiamo a un cliente si toglie dalle sue fatture attese, così tra le entrate si legge già il netto, e "Entra ora" ragiona sul netto. Sotto il foglio una riga dice quali compensazioni sono state scalate e quali sono rimaste fuori.',
        tag: "fix",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: totale Standby a parte",
        description:
          "Lo Standby delle entrate (quello che incasseremo più avanti) resta fuori dal conto come lo Standby 2, e ha il suo totale a parte in alto, non sommato a niente.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.115.0",
    date: "2026-11-12",
    entries: [
      {
        title: "Cassa proprietà: due standby anche per le entrate",
        description:
          'Lo standby delle entrate che c\'era diventa "Standby 2": quello che non incasseremo. Sopra nasce il nuovo "Standby": quello che incasseremo più avanti. Il resto degli accordi della colonna "Entra ora" va nel nuovo Standby. Esempio: Posta Doc deve 500.000 e ne dà 20.000 al mese: 20.000 negli entranti, 480.000 nello Standby, non più insieme agli importi persi.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: 'Cassa proprietà: "Entra ora" è già al netto delle compensazioni',
        description:
          'Quando un cliente ha un importo in "Entra ora", la sua compensazione non si toglie più una seconda volta dagli entranti: va nello Standby insieme al resto, dove si legge il netto ancora da incassare. Tra gli entranti resta esattamente l\'importo scritto.',
        tag: "fix",
        audience: "direzione",
      },
      {
        title: "Flussi e Cassa: avviso rosso quando i dati non si caricano",
        description:
          'Se il portale non riesce a leggere fatture, movimenti o altri dati, non mostra più un foglio vuoto in silenzio: compare un avviso rosso che dice cosa manca e che non è stato cancellato nulla, col pulsante "Riprova". Il portale riprova anche da solo, e una rilettura fallita non toglie quello che era già a schermo.',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.114.1",
    date: "2026-11-12",
    entries: [
      {
        title: 'Cassa proprietà: casella "Entra ora" più grande',
        description:
          "La colonna degli accordi sugli entranti è più larga e la casella più alta, con i numeri più grandi: l'importo si scrive e si legge per intero.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.114.0",
    date: "2026-11-12",
    entries: [
      {
        title: 'Cassa proprietà: colonna "Entra ora" per gli accordi sugli entranti',
        description:
          "Per i clienti con cui c'è un accordo (acconti, rate, pagamenti rimandati) si scrive quanto entra davvero: tra gli entranti conta solo quello e il resto delle sue fatture attese va in standby da solo. Esempio: Posta Doc deve 500.000 e ne dà 20.000 al mese: 20.000 negli entranti, 480.000 in standby. Vale ogni mese, finché non si toglie.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.113.1",
    date: "2026-11-12",
    entries: [
      {
        title: "Schermo TV: si lavora come sempre",
        description:
          'Nella vista TV della Cassa proprietà ora si possono spostare le voci e correggere gli importi senza fare nulla: prima partiva in sola lettura e sembrava bloccata. La spunta "modifica" resta, per chi vuole la sola lettura.',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.113.0",
    date: "2026-11-12",
    entries: [
      {
        title: "Nuova scheda: Da correggere su Aruba",
        description:
          "In Finanze c'è l'elenco delle fatture in cui banca e Aruba non tornano: pagate in banca ma ancora da pagare su Aruba, incassate in banca ma ancora da incassare, pagate con carta, date nel futuro. Per ognuna c'è cosa fare su Aruba e perché; si esporta in CSV per l'amministrazione.",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: le fatture già pagate in banca escono da sole dalle uscite",
        description:
          'Una fattura passiva ancora aperta su Aruba ma col bonifico già uscito (stesso fornitore, stesso importo) non conta più due volte: esce dalle uscite e sta nella riga "Già pagate in banca" sotto il foglio, finché Aruba non la chiude. La × rimette a posto un aggancio sbagliato.',
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: 'Scheda fornitore: flag "pagata con carta"',
        description:
          "Nell'elenco delle fatture aperte del fornitore c'è la colonna Carta: la spunta chiude la fattura nel portale in attesa che venga chiusa su Aruba. Resta nella pagina \"Da correggere su Aruba\" finché Aruba non la dà per pagata.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.112.0",
    date: "2026-11-12",
    entries: [
      {
        title: "Cassa proprietà: Schermo TV e foglio che non si taglia a destra",
        description:
          'Il foglio si adatta da solo alla larghezza dello schermo (si rimpicciolisce quanto basta, invece di nascondere la parte destra). Il nuovo pulsante "Schermo TV" apre la cassa a tutto schermo, senza menù, in sola lettura e in scala sulla larghezza dello schermo: più grande sulla TV, mai tagliata. Si esce con Esc.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Scheda fornitore: la causale delle fatture si legge tutta",
        description:
          'Nella scheda fornitore la colonna "Causale in fattura" non è più tagliata: il testo va a capo e si legge intero. La scheda è più larga e l\'elenco delle fatture più alto.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.111.0",
    date: "2026-11-12",
    entries: [
      {
        title: "Cassa proprietà: la riga Altre spese, col + per vedere da cosa è composta",
        description:
          'Tra le uscite c\'è la stima delle "Altre spese" della vista classica (le spese senza fattura, sulla media degli ultimi due mesi), solo per quello che deve ancora uscire: i giorni che restano del mese e i primi giorni del mese dopo. Il "+" apre le tipologie che la compongono. I costi fissi restano nelle loro righe.',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.110.0",
    date: "2026-11-11",
    entries: [
      {
        title: "Cassa proprietà: lettura pulita, blocchi richiudibili e conto in fila",
        description:
          'Entrate e uscite sono in blocchi con la loro testata e il totale (già entrate, entranti, da sollecitare, standby; uscite imminenti in alto, poi 1-5 del mese dopo, standby e standby 2), ognuno richiudibile col "−" e riapribile col "+", più "apri tutti / chiudi tutti". Le somme sono le stesse ma dette una volta sola: in alto il conto in fila dal saldo al Reale alla Cassa; via le colonne e le righe di totali che le ripetevano.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.109.0",
    date: "2026-11-11",
    entries: [
      {
        title: "Cassa proprietà: stampa ed export delle singole sezioni",
        description:
          'Il pulsante "Stampa / esporta voci" apre le sette sezioni del foglio (uscite imminenti, uscite 1-5 del mese dopo, entrati, entranti, standby entrate, standby uscite, standby 2 uscite), ognuna col suo totale: CSV per Excel oppure stampa pronta, anche in PDF. In fondo, tutte le sezioni insieme.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Scadenze: la data scritta in fattura vince, salvo regola contraria",
        description:
          'La scadenza scritta in fattura vale sempre, per clienti e fornitori, a meno che la regola della controparte abbia la spunta "Ignora la scadenza scritta in fattura". Per i clienti con una regola prima vincevano sempre i giorni della regola: per tenerli, mettere la spunta.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.108.0",
    date: "2026-11-11",
    entries: [
      {
        title: "Fatture a vista senza regola: scadono alla data fattura",
        description:
          "Quando la controparte non ha una regola nei termini di pagamento, la fattura a vista (scadenza uguale alla data) o senza scadenza scade alla data fattura, non più a 30 giorni. Vale per attive e passive. Chi ha una regola non cambia; per chi paga più tardi basta dare una regola con i suoi giorni.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.107.0",
    date: "2026-11-11",
    entries: [
      {
        title: "Cassa proprietà: filtri su tutte le voci e barra di scorrimento in alto",
        description:
          "Sopra il foglio c'è la barra dei filtri: entrate per testo e blocco; uscite per testo, colonna, tipologia, cliente/appalto, priorità e nota. Una riga gialla dice quante voci restano e quanto sommano; i totali del foglio non cambiano. In alto c'è anche la barra per scorrere il foglio a destra senza scendere in fondo.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.106.0",
    date: "2026-11-11",
    entries: [
      {
        title: "Termini di pagamento: arrotonda la scadenza al giorno 1, 5, 10 o 15",
        description:
          'Nelle regole dei termini (Finanze → Regole), per clienti e fornitori, c\'è "Arrotonda la scadenza al" con i giorni 1, 5, 10 e 15: la scadenza si sposta in avanti al primo dei giorni accesi (con il 10: 23/11 diventa 10/12). Vale ovunque: Fatture, Flussi, Cassa proprietà, solleciti.',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.105.0",
    date: "2026-11-10",
    entries: [
      {
        title: 'Cassa proprietà: blocco "Da sollecitare" tra le entrate',
        description:
          'Tra Entranti e Standby c\'è il blocco "Da sollecitare": il pulsante "Sollecita" sulla fattura attesa la sposta lì (conta ancora tra gli entranti e nella cassa), "Entranti" la riporta indietro; sotto il totale entranti c\'è "di cui da sollecitare". Il "+" per cliente vale anche nello standby e nel nuovo blocco.',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.104.0",
    date: "2026-11-10",
    entries: [
      {
        title: 'Cassa proprietà: un "+" per cliente e entrate per gruppo',
        description:
          'Tra gli entranti ogni cliente con più fatture sta su una riga sola (totale, prima scadenza, numero di fatture) con il "+" che apre le singole fatture. Accanto a "Uscite per" c\'è "Entrate: per società / per gruppo": le società dello stesso gruppo di controparti (Resoconto → Gruppi, es. le tre Univex) si uniscono sotto il nome del gruppo; il clic sul nome apre le fatture di tutte. La scelta resta salvata.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: gli acconti della colonna Reale ora restano salvati",
        description:
          "Il valore scritto nel campo acconti veniva scartato al salvataggio e spariva ricaricando la pagina. Corretto.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.103.0",
    date: "2026-11-09",
    entries: [
      {
        title: "Fornitori su più appalti: ripartizione in percentuale, anche dai mezzi",
        description:
          'Nella scheda fornitore c\'è "Ripartizione tra appalti": quote in percentuale per dividere noleggi, carburante, pedaggi e multe tra gli appalti. "Bilancia dai mezzi" le calcola dal modulo Mezzi (contratti di noleggio del fornitore pesati col canone, altrimenti il parco attivo per appalto) e le tiene aggiornate. In Cassa proprietà, con "Uscite per cliente", la riga del fornitore si divide secondo le quote; nella tab Fornitori la ripartizione si legge sotto l\'appalto.',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.102.0",
    date: "2026-11-09",
    entries: [
      {
        title: "Resoconto: i quattro numeri della controparte e il saldo verde/rosso",
        description:
          "In cima al Resoconto, per qualunque filtro o vista: incassato in banca, fatturato attivo (netto NC), fatturato passivo (netto NC), pagato in banca, e il saldo = attivo − incassato − (passivo − pagato), verde se ci devono, rosso se dobbiamo noi. Banca e Aruba restano separati: lo specchietto sotto dice se Aruba è aggiornata.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.101.1",
    date: "2026-11-04",
    entries: [
      {
        title: "Resoconto: le viste salvate ritrovano i bonifici con il nome allungato",
        description:
          'Nella vista "UNIVEX TOTALONE" l\'estratto conto dava 1.369.130,26 invece di 1.564.205,00: mancavano i due bonifici del 13 e 14 ottobre, che la banca ha registrato come "univex freight srl competenza" e "univex healthcare srl competenza". Ora una vista prende anche le controparti il cui nome contiene quello salvato.',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.101.0",
    date: "2026-11-04",
    entries: [
      {
        title: "Resoconto: saldo per controparte con le passive",
        description:
          'Sotto il quadro c\'è la tabella "Saldo per controparte": attive e passive della stessa controparte sulla stessa riga (fatture, note di credito, incassato o pagato anche in compensazione, aperto) e il saldo da incassare meno da pagare. Il quadro mostra anche le "Passive totali" con pagate/compensate e da pagare.',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.100.0",
    date: "2026-11-04",
    entries: [
      {
        title: "Cassa proprietà: carburanti stimati ogni 15 giorni",
        description:
          "Nella scheda fornitore c'è \"Fatture ricorrenti: stima le prossime ogni N giorni\" (già 15 per ENI e Kuwait). Dopo l'ultima fattura arrivata la Cassa aggiunge le prossime attese fino al limite, con la media delle ultime sei, alle date del 15 e dell'ultimo del mese e la scadenza RID tipica; l'importo si corregge a mano e la stima sparisce quando arriva la fattura vera.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.99.1",
    date: "2026-11-04",
    entries: [
      {
        title: "Cassa proprietà: nella riga IVA solo l'IVA da pagare",
        description:
          'Nella riga IVA resta solo la liquidazione alla sua scadenza naturale (entro 45 giorni); le rateizzazioni dell\'IVA, come "IVA APRILE" pagata a novembre, passano nella riga Fiscale insieme agli F24.',
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: stima stipendi per persona",
        description:
          "La stima dei mesi non ancora caricati si calcola per dipendente: solo chi è presente nell'ultimo mese caricato, con la media del suo netto sugli ultimi due mesi e l'appalto dell'ultimo mese. Prima si faceva per etichetta di appalto: chi cambiava etichetta (Ufficio Fiano → Ufficio Fiano Romano) veniva contato due volte e un mese anomalo pesava intero.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.99.0",
    date: "2026-11-04",
    entries: [
      {
        title: "Cassa proprietà: chi paga in compensazione si scala dagli entranti",
        description:
          'Nella scheda fornitore c\'è la spunta "Paga in compensazione" (già attiva per Ceva, Number1, le tre Univex e Posta Doc): le fatture di quel fornitore escono dalle uscite e diventano una riga negativa tra gli entranti, con l\'etichetta rossa "compensazione" e l\'elenco delle fatture nel dettaglio. Sotto il totale entranti c\'è "di cui compensazioni".',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: clic su Fiscale, IVA o Banca apre le scadenze",
        description:
          "Il popup elenca le scadenze dentro la riga (data, voce, modalità, importo) con il totale, per riscontrare il numero con lo scadenziario di Sabrina.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.98.1",
    date: "2026-11-04",
    entries: [
      {
        title: "Cassa proprietà: lo spostamento in Standby 2 ora resta",
        description:
          "Spostando un'uscita (o una riga scritta a mano) nella colonna Standby 2 la riga tornava nella colonna di partenza: il salvataggio scartava la colonna nuova. Corretto; Standby e Standby 2 si comportano allo stesso modo.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.98.0",
    date: "2026-11-04",
    entries: [
      {
        title: "Regole: spunta per ignorare la scadenza scritta in fattura",
        description:
          "Nei Termini di pagamento (Finanze → Regole) c'è la terza spunta \"Ignora la scadenza scritta in fattura\", per clienti e fornitori: la data dichiarata nell'XML non conta mai e valgono solo i giorni della regola (dalla data fattura, o dal 1° del mese se c'è anche quell'opzione). Serve soprattutto ai fornitori, dove finora vinceva la scadenza scritta in fattura. Etichetta \"solo giorni regola\" nell'elenco.",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: i nomi sono link come nella vista classica",
        description:
          "Il cliente di un'entrata apre la scheda con le sue fatture aperte (numero, data, scadenza, importo, residuo, stato Aruba, ritardo); il fornitore di un'uscita apre la scheda fornitore dei Flussi, anche dalla lista \"oltre il limite\" e dagli addebitati; con le uscite per tipologia o cliente, il nome del gruppo apre l'elenco dei fornitori dentro.",
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Cassa proprietà: entrate attese una riga per cliente e scadenza",
        description:
          "Le fatture dello stesso cliente con la stessa scadenza restano insieme, quelle con date diverse stanno su righe diverse. Standby, nota e data scelta sulla vecchia riga unica del cliente si ereditano.",
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Scheda fornitore: promemoria e causale delle fatture",
        description:
          "Nella scheda fornitore (Flussi e Cassa proprietà) c'è un campo libero \"Promemoria\" per scrivere cosa fa davvero il fornitore e le regole da ricordare quando si paga; nella Cassa proprietà il foglietto accanto al nome lo mostra al passaggio. L'elenco delle fatture aperte della scheda e il dettaglio della riga in Cassa riportano la causale scritta su ogni fattura.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.97.2",
    date: "2026-11-03",
    entries: [
      {
        title: "Cassa proprietà: Fiscale, IVA e Banca una sotto l'altra",
        description:
          "Le tre righe fiscali stanno vicine nel foglio, nell'ordine Fiscale, IVA, Banca, alla data della prima scadenza fiscale, anche quando finiscono in colonne diverse.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.97.1",
    date: "2026-11-02",
    entries: [
      {
        title: "Cassa proprietà: il pulsante di standby delle entrate si legge",
        description:
          'Accanto alla data di ogni entrata attesa la pillola "⏸ Standby" (e "↩ Entranti" per tornare indietro) al posto della sola icona. Il blocco Standby delle entrate sta in fondo all\'elenco degli entranti, dentro il foglio che scorre: in soldoni, quello che non ci pagheranno mai; Standby 2 sulle uscite è quello che non pagheremo mai.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.97.0",
    date: "2026-11-02",
    entries: [
      {
        title: "Cassa proprietà: colonna Reale con gli acconti, standby delle entrate, Standby 2",
        description:
          'Accanto al saldo la colonna Reale (saldo + entranti del mese − da pagare − prossimi giorni) con il campo acconti, che toglie dagli entranti quanto è già arrivato. Ogni entrata attesa si mette in standby con ⏸: resta nel foglio ma non conta. Quarta colonna delle uscite "Standby 2" per le spese parcheggiate a lungo, fuori dal totale da pagare. Le attese mostrano anche l\'anno.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title:
          "Cassa proprietà: Fiscale, IVA e Banca separati; RID scaduti fuori dalle uscite; fine mese = primo del mese dopo",
        description:
          "Le scadenze fiscali stanno in tre righe: Fiscale (F24 e rateizzazioni, anche dell'IVA), IVA corrente e Banca (finanziamenti). I RID/RiBa e gli addebiti già scaduti non sono più tra le uscite da pagare, perché la banca li ha già presi: sotto il foglio si legge quanti e per quanto. Una fattura che scade l'ultimo del mese vale dal primo del mese dopo.",
        tag: "improvement",
        audience: "direzione",
      },
      {
        title:
          "Cassa proprietà: uscite per tipologia o per cliente, righe manuali rinominabili, foglio con la sua barra di scorrimento",
        description:
          'Il bottone "Uscite per" raggruppa le spese per tipologia di costo o per cliente/appalto (sola lettura, elenco dei fornitori nel dettaglio). Il nome di una riga scritta a mano si cambia con un clic. Il foglio scorre dentro la sua cornice con le testate fisse.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.96.4",
    date: "2026-10-28",
    entries: [
      {
        title: "Giro Aruba: trasloco guidato su un altro PC, senza finestre",
        description:
          "Le due attività pianificate che fanno girare lo scarico da Aruba si spostano su un PC dedicato con un installatore (scripts/aruba-prima-nota/trasloco): controlla Python, Playwright ed Edge, registra le attività, fa una corsa di prova. Da portare a mano solo config.json. Le attività partono senza la finestra nera del prompt, anche sul PC attuale. Mai attive su due PC insieme.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.96.3",
    date: "2026-10-28",
    entries: [
      {
        title: "Banca: il rinnovo del consenso sono due giri, ed è scritto",
        description: `Con Banco BPM il consenso si rinnova in due passaggi uguali (login, Autorizza, app, "Torna al merchant"): il secondo serve per lo storico oltre 90 giorni e si apre da solo come una nuova pagina di login della banca. Il pannello Banca e il Manuale ora lo spiegano passo per passo. Collegamento rinnovato il 28/10 fino al 26/01/2027.`,
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.96.2",
    date: "2026-10-28",
    entries: [
      {
        title: "Banca: il rinnovo del consenso non si perde più per strada",
        description: `Il 28/10 il consenso risultava rinnovato in banca ma il portale restava fermo: la pagina di Banco BPM non torna indietro da sola, va premuto "Torna al merchant", e il codice di ritorno veniva conservato solo nella finestra d'arrivo. Ora il codice vale per tutte le finestre (app installata compresa), la pagina di accesso avvisa che il ritorno dalla banca è stato ricevuto, l'esito del completamento (riuscito o fallito, con il motivo) resta scritto nel pannello Banca e l'istruzione sul pulsante "Torna al merchant" è nel pannello e nel Manuale.`,
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.96.1",
    date: "2026-10-27",
    entries: [
      {
        title: "Aruba: il controllo di fine corsa si attiva davvero",
        description:
          "Il controllo delle fatture con incassi assenti dal report (1.96.0) non partiva mai: l'identificativo della corsa, tutto numerico, veniva letto come numero e scartato. Ora il portale lo accetta in entrambe le forme e lo script lo manda con un prefisso. Primo caso reale: una corsa interrotta a metà dalla rete non ha toccato niente, come previsto. Due rifiniture dal primo riallineamento vero (19 fatture azzerate): tra le copie di una fattura reinviata allo SdI l'incasso va sulla copia valida, non su una scartata; una fattura stornata su Aruba resta stornata, le si toglie solo l'importo fantasma.",
        tag: "fix",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.96.0",
    date: "2026-10-27",
    entries: [
      {
        title: "Aruba: gli incassi tolti su Aruba spariscono anche dal portale",
        description:
          'Il giro degli incassi non azzerava mai una fattura: se su Aruba un incasso era stato registrato sul documento sbagliato e poi tolto, nel portale il documento restava "incassato" per sempre (otto documenti per 63.677 € fermi da settembre: Univex, Nolvex, Univex Healthcare, Skylog). Ora lo script manda il report come una corsa unica: a fine corsa il giro conta le fatture con incassi nel portale ma assenti dal report e lo scrive nel log del PC ("N con incassi assenti dal report"); "incassi forza", lanciato a mano, le azzera da solo come farebbe la matita (importo e data a vuoto, stato "Non incassata"). Tre guardie: corsa incompleta = nessun azzeramento; più di 40 in una volta = report sospetto, nessuna modifica; si toccano solo gli anni coperti dal report. Inoltre un documento omonimo di un altro anno non si prende più le rate di un documento che nel portale manca (il caso della NC 9/2025 Skylog con i 25.085,55 della FT 9/2026): la riga finisce tra le "non in archivio" del log.',
        tag: "fix",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.95.1",
    date: "2026-10-20",
    entries: [
      {
        title: "Fiscale: il periodo scritto come data si legge bene",
        description:
          'Nello scadenziario di Sabrina il periodo di una scadenza può essere una data ("INPS contributi agosto 2026" ha 01/08/2026 nella cella): il portale mostrava il numero di Excel ("INPS 46235"), ora mostra "AGOSTO 2026". Riletto il file aggiornato del 20/10 e tolti i quattro doppioni del 16/09 inseriti a mano a settembre, che ora stanno nel file.',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.95.0",
    date: "2026-10-20",
    entries: [
      {
        title:
          "Cassa proprietà: righe manuali evidenziate, RID/RiBa bloccate, stipendi stimati, fornitori cliccabili",
        description:
          'Le righe scritte a mano hanno la tinta viola e la pillola "manuale" (più "ogni mese" se ricorrenti): si vede subito cosa non è calcolato dal portale. Le fatture con RID o RiBa hanno il lucchetto e non si possono spostare di colonna: l\'addebito esce da solo alla scadenza. Gli stipendi dei mesi non ancora caricati da Lucrezia sono stimati sulla media degli ultimi due mesi di netti, per appalto, con la pillola "stima" e correggibili; gli appalti chiusi (Postadoc e Ceva dal 30/09, Univex Savona dal 31/10) non vengono stimati. Il nome del fornitore si clicca e apre la scheda come nei Flussi classici. Legenda sotto il foglio.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.94.0",
    date: "2026-10-20",
    entries: [
      {
        title: "Cassa proprietà: calendario entrate, agenda con priorità, righe ogni mese",
        description:
          'Sotto il foglio due riquadri nuovi. Calendario entrate: le entrate attese per data con il progressivo; la data di ogni attesa si cambia con un clic (quando il cliente dice che paga) e le scadute sono in rosso. Agenda · cose da fare: ogni nota in Note2 può avere una priorità L/M/H (il pallino accanto alla nota: verde, ambra, rosso) e finisce in agenda; si aggiungono anche voci libere con data, da spuntare quando fatte. Le righe aggiunte a mano possono essere "ogni mese" (stipendi iMile, buoni pasto, commercialista…): si ripresentano da sole allo stesso giorno finché non le si elimina.',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.93.2",
    date: "2026-10-19",
    entries: [
      {
        title: "Cassa proprietà: entrate divise e saldo subito",
        description:
          'La colonna Entrate è divisa in due blocchi con il loro totale: "Già entrate" (gli incassi arrivati in banca dal primo del mese) ed "Entranti" (quello che i clienti devono ancora pagare, che conta in standby incasso). Il saldo in banca arriva subito dalla cache invece di aspettare la rilettura dei movimenti.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.93.1",
    date: "2026-10-19",
    entries: [
      {
        title: "Cassa proprietà: il foglio veste meglio",
        description:
          "In alto il saldo in banca grande (si scrive lì se la banca non risponde) con i tre numeri del foglio: da pagare, saldo dopo incassi e pagamenti, cassa con gli standby. Il foglio ha le testate colorate per blocco (entrate verde, uscite rosso, prossimi giorni ambra, standby ardesia), numeri più grandi e colorati per colonna, righe alternate, totali in evidenza; le linguette delle fotografie stanno in basso come in Excel. Gli stipendi arretrati si guardano solo fino al mese di paga precedente: gennaio-luglio non risorgono più.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.93.0",
    date: "2026-10-19",
    entries: [
      {
        title: "Cassa proprietà: è il foglio del commercialista, tale e quale",
        description:
          "La vista Cassa proprietà diventa il foglio che la proprietà legge: colonne Entrate | Note | Saldo | Uscite | 1-5 del mese dopo | Standby | Note | Note2 e i suoi totali in fondo, con le sue etichette. Entrate = incassi arrivati in banca dal primo del mese (già nel saldo) più gli attesi per cliente, correggibili; uscite una riga per fornitore (non per fattura), stipendi per appalto, Fiscale + BPM senza le previsionali, costi fissi; si lavora nelle celle (clic per spostare di colonna, clic sul numero per correggere, Note2 scrivibile, × per togliere, + aggiungi per le righe a mano e CDC per la carta). Fotografie come linguette, come i fogli 1210 e 1510. Saldo scritto a mano salvato quando la banca non risponde; i mesi di stipendi vecchi senza spunte non risorgono più.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.92.0",
    date: "2026-10-19",
    entries: [
      {
        title: "Flussi di cassa: la vista Cassa proprietà",
        description:
          "Seconda vista dei Flussi, sul modello del foglio del commercialista: la fotografia della cassa a una data con saldo in banca, entrate attese (certe o in standby) e uscite in tre secchi — ora, prossimi giorni fino a una data a scelta, standby — con nota e stato per riga. Niente medie né previsioni: fatture aperte, stipendi netti da pagare per appalto (correggibili), scadenze fiscali, costi fissi, più le righe manuali della proprietà e le spese della carta Amex. Totali come nel foglio, fotografie salvate e rileggibili, CSV. I Flussi classici restano com'erano.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.91.1",
    date: "2026-10-13",
    entries: [
      {
        title: "Monica Notaro con la vista direzione",
        description:
          "Monica Notaro (DR008) ha le stesse abilitazioni di Diego Gabelli: tutti i moduli della direzione (Finanze con Stipendi e Fiscale, Mezzi, Manuale, Novità riservate) con la propria utenza di sempre, senza poteri di autorizzazione e senza la tab Amministrazione.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.91.0",
    date: "2026-10-09",
    entries: [
      {
        title: "Estratto conto di gruppo: la situazione del cliente prima che la mandi lui",
        description:
          "Nuova scheda Finanze → Estratto conto per i clienti fatti di più società che regolano per compensazione (Univex). Per società e mese di competenza: fatturato, bonifici, compensazioni e aperto come li vede il cliente, con la regola della società che assorbe le compensazioni salvata per gruppo; accanto la vista Aruba e la differenza. Controllo mensile Aruba contro banca (rosso quando un incasso è registrato senza soldi e senza compensazione) e previsione degli incassi per scadenza. Esporta CSV.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.90.0",
    date: "2026-10-09",
    entries: [
      {
        title: "Correzioni fatte su Aruba che arrivano nel portale",
        description:
          'Il giro automatico non riduce mai un incasso e non riporta mai una fattura da "incassata" a "non incassata", per proteggersi dai report sbagliati. Quando però una correzione è stata fatta apposta su Aruba (caso Univex Healthcare, incassi del 17 settembre tolti e rifatti), ora c’è la strada: la matita "Stato incasso" in Fatture, scegliendo "Non incassata", azzera anche l’importo delle rate; e lo script di scarico lanciato a mano come "incassi forza" porta nel portale anche le riduzioni. Il giro delle 7:15 resta prudente come prima.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.89.5",
    date: "2026-10-01",
    entries: [
      {
        title: "Una sola ricarica quando la pagina è vecchia",
        description:
          "Quando una pagina rimasta aperta da prima di un aggiornamento si accorge di esserlo, la ricarica parte una volta sola anche se se ne accorgono due controlli nello stesso istante: niente doppia ricarica e niente indirizzo con il parametro di servizio in fondo.",
        tag: "improvement",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.89.4",
    date: "2026-10-01",
    entries: [
      {
        title: 'Timbratrice: niente più timbrature "registrate" a vuoto dopo un aggiornamento',
        description:
          "Una pagina rimasta aperta da prima di un aggiornamento del portale poteva mostrare la timbratura come registrata senza che arrivasse al server (Zingali, 1° ottobre). Ora quella risposta viene riconosciuta: la timbratura va in coda con l'ora vera della pressione, la pagina si ricarica da sola e la coda parte sul portale aggiornato. In più la pagina Presenze controlla da sola ogni minuto, e ogni volta che torna in primo piano, se c'è una versione nuova, e si ricarica prima del prossimo tocco. Lo stesso controllo copre tutti i salvataggi del portale.",
        tag: "fix",
      },
    ],
  },
  {
    version: "1.89.3",
    date: "2026-10-01",
    entries: [
      {
        title: "Nel Rendiconto un solo filtro per gruppo: Appalto",
        description:
          "La tendina Sede è sparita da Rendiconto, Saldo ferie e Riepilogo presenze: era quasi un doppione di Appalto, che in più distingue HUB e Distribuzione a Fiano e gli uffici. La Sede resta in anagrafica per preposti, supervisione e timbratrice.",
        tag: "improvement",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.89.2",
    date: "2026-10-01",
    entries: [
      {
        title: "Appalti con un nome solo anche nelle fatture",
        description:
          'Pulizia dei doppioni semantici nella tendina Appalto della scheda Fornitori: "TRASPORTI ZINGALI SRL (PRINCIPALE)" e "ZINGALI" sono diventati "Zingali" (regola addebiti, scheda fornitore, fattura); le regole di addebito di Univex Healthcare, Univex Freight e Postadoc non impongono più la ragione sociale come appalto, perché quei clienti hanno più sedi e l\'appalto va scelto fattura per fattura; su 42 fatture il cliente di riferimento era il fornitore stesso (NOLVEX, UNIVEX, UNIEX) ed è stato tolto. Da ora un cliente di riferimento uguale al nome del fornitore non entra né in tendina né nella proposta della scheda.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.89.1",
    date: "2026-10-01",
    entries: [
      {
        title: "Reparto dal portale e Zingali con un solo nome",
        description:
          'In Amministrazione → Appalti dipendenti si incolla anche una terza colonna "Reparto" (Pavia, Torino, Cerro - Ufficio, Cerro - Magazzino; "-" per svuotarlo), con anteprima prima di scrivere. In anagrafica i sedici di Zingali hanno ora Sede e Appalto "Zingali": nelle tendine compare solo "Zingali" e il riepilogo presenze mostra i quattro gruppi senza doppioni.',
        tag: "improvement",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.89.0",
    date: "2026-10-01",
    entries: [
      {
        title: "Riepilogo presenze: gruppi per reparto e filtro Appalto",
        description:
          'Nuova colonna "Reparto" nell\'anagrafica: dentro una sede si distinguono sotto-sedi e reparti, e il riepilogo presenze li raggruppa come nei fogli dell\'ufficio (Zingali Pavia, Zingali Torino, Zingali Cerro - Ufficio, Zingali Cerro - Magazzino). Nel Rendiconto arriva il filtro Appalto: scegliendo "Zingali" compaiono tutte le sue sedi con le suddivisioni. La Sede resta una sola e continua a governare preposti e supervisione.',
        tag: "feature",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.88.1",
    date: "2026-10-01",
    entries: [
      {
        title:
          "Riepilogo presenze: griglia sempre del mese scelto e turni notturni del primo giorno",
        description:
          "Cambiando mese mentre il precedente stava ancora caricando, la griglia poteva restare con le righe vecchie (tutte vuote): ora le risposte in ritardo vengono ignorate. E un turno iniziato nella notte del primo giorno del periodo (es. entrata all'1:41) non perdeva più l'entrata: la lettura parte da un giorno prima, anche nel Rendiconto.",
        tag: "fix",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.88.0",
    date: "2026-10-01",
    entries: [
      {
        title: "Rendiconto: scheda Riepilogo presenze (il foglio dell'appalto)",
        description:
          'Nuova scheda accanto al Rendiconto, fatta come il foglio "PRESENZE SUDDIVISO" dell\'ufficio: un giorno per colonna, dipendenti per sede con numero progressivo, riga Tot e riga Not (ore in fascia notturna 22–06), codici FE/ML/PC/NC e SAB/DOM, colonna TOT e "TOTALE ORE GIORNALIERE" per sede. Stessi filtri del Rendiconto (mese, settimana, giorno, sede, dipendente), Esporta CSV e Stampa con la stessa griglia. Arrotondamento ai 15 minuti acceso di default, disattivabile.',
        tag: "feature",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.87.1",
    date: "2026-09-30",
    entries: [
      {
        title: "Tendina Appalto senza doppioni",
        description:
          'CEVA unificato in "CEVA Logistics" (regole e fatture), i doppioni per sole maiuscole assorbiti, e fuori dalla tendina i valori che non sono appalti: "COSTI GENERALI" (il cliente di riferimento della contabile per "nessun appalto"), "CHECK DOPO" (promemoria) e i segnaposto "Da allocare…". Nei dati restano com\'erano.',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.87.0",
    date: "2026-09-29",
    entries: [
      {
        title: "Fornitori: tendine con le voci giuste",
        description:
          'Chi se ne occupa sceglie tra le persone di DR (Gabelli, Russo, Pratesi, Guidarelli, Marelli, Spera, Notaro, Carlone), Macrovoce tra le tipologie dei movimenti bancari, Appalto tra le allocazioni degli appalti usate in movimenti e fatture. Si salva appena scegli; "Altro…" per una voce nuova.',
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Flussi: clic sul fornitore apre la sua scheda",
        description:
          "Aperto un gruppo col +, il nome del fornitore è cliccabile: si apre un popup con tutte le informazioni della tab Fornitori (tendine modificabili con Salva, scaduto, aperto, conteggi, date, pagato) e le fatture aperte nel flusso con scadenza, residuo e modalità.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.86.2",
    date: "2026-09-29",
    entries: [
      {
        title: "Anomalie: soglia al 25% sopra il mese tipico",
        description:
          "La soglia passa da una volta e mezza a una volta e un quarto il mese tipico della tipologia: la disposizione da 16.705 di settembre (Consulenze, mese tipico 12.260) è anomala e non entrerà nella media di ottobre. Le parcelle normali restano dentro.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.86.1",
    date: "2026-09-29",
    entries: [
      {
        title: "Consulenze: l'affitto Zekaj non conta due volte",
        description:
          "I pagamenti dei costi fissi (l'affitto Zekaj da 2.000 al mese è classificato Consulenze in banca) restano fuori dalla riga Consulenze: contano già tra i costi fissi delle Altre spese.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.86.0",
    date: "2026-09-29",
    entries: [
      {
        title: "Flussi: riga Consulenze sotto Stipendi",
        description:
          "Le consulenze escono dalle Altre spese e hanno la loro riga: mese corrente al reale (più la media per i giorni che mancano), mesi futuri la media dei due mesi pieni senza anomalie. Clic sul nome per i movimenti.",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Le anomalie non entrano più nella media",
        description:
          "Un pagamento che da solo supera la spesa di un mese tipico della sua tipologia (mediana dei sei mesi precedenti, minimo 1.000 €) conta nel reale del mese ma non nella media dei mesi futuri, in Altre spese e Consulenze. Nei pannelli vedi i movimenti più grandi con la spunta Anomalia, forzabile a mano.",
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Voci dei fornitori raggruppate col +",
        description:
          'Nelle due tabelle dei Flussi le voci dei singoli clienti e fornitori sono chiuse: il + accanto a Entrate e a ogni blocco delle uscite (RiBa, RID, senza) apre quel gruppo, "Mostra dettaglio" apre tutto. Il CSV resta completo.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.85.1",
    date: "2026-09-29",
    entries: [
      {
        title: "Costi fissi: aggancio più preciso e F24 fuori dalle Altre spese",
        description:
          "Il pagamento di un costo fisso si riconosce con importo entro ±35% e, tra più movimenti nel mese, vince il più vicino all'importo atteso (l'affitto Zekaj da 2.000 non viene più scambiato con una disposizione da 1.000). La tipologia \"Imposte / F24\" esce di default dalle Altre spese: quei soldi sono già nelle voci fiscali e col mese corrente al reale contavano due volte (la spunta nel pannello può riaccenderla).",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.85.0",
    date: "2026-09-29",
    entries: [
      {
        title: "Flussi di cassa: costi fissi (affitti) al loro importo, non a media",
        description:
          'Nel pannello delle Altre spese (clic sul nome della riga) c\'è il blocco "Costi fissi": nome, importo mensile, parola con cui riconoscerli nei movimenti, finestra di mesi. Escono dalla media e contano al loro importo: nel mese corrente quello davvero uscito dalla banca (✓ con la data), altrimenti quello impostato. Impostati i quattro affitti dai file di Sabrina (Fiano, Zekaj, Liza Perlala, Biagi).',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Mese corrente = reale, non stima",
        description:
          "Le voci fiscali del mese corrente contano le scadenze pagate nel mese più quelle da pagare entro il mese (prima sparivano appena pagate); le scadute non pagate vanno nella colonna Scaduto della loro riga, come gli stipendi arretrati. Le Altre spese del mese corrente = quanto è già uscito + la media per i giorni che mancano: all'ultimo giorno del mese la cella è la spesa vera. Il dettaglio (clic sul nome) mostra pagate ✓, da pagare e scadute.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.84.0",
    date: "2026-09-29",
    entries: [
      {
        title: "Flussi di cassa: uscite divise per RiBa, RID e senza",
        description:
          'Le uscite si leggono in tre blocchi: "di cui con RiBa", "di cui con RID / addebito automatico" e "di cui senza RID né RiBa" (quelle che partono solo se fai il bonifico). La modalità arriva dall\'XML di ogni fattura, come nei fogli di Sabrina; per forzare un fornitore intero c\'è la colonna Modalità nella nuova tab Fornitori. Stessa struttura nel CSV.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Se non pago…: simulazione dei mancati pagamenti",
        description:
          'Nei Flussi il bottone "Se non pago…" apre tre leve che si sommano: fatture scelte una a una, tutte quelle senza RID/RiBa, scadenze fiscali scelte. Le tabelle si ricalcolano, un banner dice cosa hai tolto e come cambiano uscite scadute e delta saldo, e sotto il saldo compare la riga di confronto senza simulazione. È solo una prova: non si salva nulla.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Nuova tab Fornitori nel flusso di cassa",
        description:
          "Una riga per ogni fornitore con fatture passive aperte nei Flussi: chi se ne occupa in DR, macrovoce e appalto (scritti a mano, con le proposte dalle fatture), scaduto, aperto totale, fatture scadute/aperte/totali, prima e ultima fattura, prossima scadenza, fatture pagate e pagato ad oggi. Con ricerca, ordinamento, Esporta CSV e Stampa.",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Modalità di pagamento complete nelle fatture",
        description:
          "Le fatture importate dall'XML mostrano tutte le modalità FatturaPA per esteso (RID MP09/10/11, MAV, bollettino postale, assegno circolare…): prima alcune restavano col solo codice.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.83.1",
    date: "2026-09-25",
    entries: [
      {
        title: "Stampa anche in Dashboard presenze e Supervisione",
        description:
          "Il tasto Stampa arriva anche nella Dashboard presenze (accanto ad Aggiorna) e in Supervisione, nelle schede Richieste decise e Rimborsi, accanto a Esporta CSV. Stessa stampa pulita delle altre pagine: solo i dati, con titolo e data.",
        tag: "improvement",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.83.0",
    date: "2026-09-25",
    entries: [
      {
        title: "Esporta CSV e Stampa su tutti i riepiloghi delle ore",
        description:
          "Gli stessi due tasti in Le mie ore, La mia sede (Turni del giorno e Ore), Gestione timbrature → Turni del giorno e Rendiconto. Il CSV esce con i dati filtrati che hai davanti e si apre in Excel; la stampa mostra solo la pagina dei dati con titolo e data, senza menù e bottoni (dal telefono si salva come PDF).",
        tag: "feature",
        audience: "tutti",
      },
    ],
  },
  {
    version: "1.82.1",
    date: "2026-09-25",
    entries: [
      {
        title: "Timbratrice: primo caricamento leggero e memoria sul telefono",
        description:
          "Aprendo Presenze compare subito l'ultimo stato salvato sul dispositivo (tasti pronti), mentre il server manda solo il proprio record e le proprie timbrature delle ultime 36 ore invece di tutti i dipendenti e tutte le timbrature. Chi ha il telefono lento o poco campo lo sente subito.",
        tag: "improvement",
        audience: "tutti",
      },
      {
        title: "Timbratrice: la timbratura appena fatta non sparisce più",
        description:
          'Caso ADM001 del 25/09: entrata registrata, ma "Inizio pausa" diceva "non sei ancora entrato". La rilettura dal server, per qualche secondo, poteva non contenere ancora la riga appena creata e la pagina tornava indietro. Ora una rilettura non cancella mai una timbratura registrata da meno di dieci minuti; dopo "Annulla ultima" la pagina si aggiorna da sola senza rileggere subito.',
        tag: "fix",
        audience: "tutti",
      },
      {
        title: "Dashboard presenze da telefono: titolo e comandi non si accavallano più",
        description:
          'Il titolo "Situazione presenze per sede" finiva in una colonna di quattro lettere e il bottone Aggiorna usciva dalla card. Sul telefono ora il titolo sta sopra e la tendina delle sedi con Aggiorna sotto, a tutta larghezza.',
        tag: "fix",
        audience: "gestione",
      },
      {
        title: "Timbrature di prova degli account ADM cancellate da sole",
        description:
          "A ogni giro del promemoria turni il portale toglie le timbrature degli account amministrativi (codice ADM*), che sono prove e non presenze. Finiscono nel cestino di SharePoint come ogni altra cancellazione.",
        tag: "improvement",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.82.0",
    date: "2026-09-25",
    entries: [
      {
        title: "Timbratrice: un tocco basta",
        description:
          "Segnalazione da Posta Doc Fiano Romano: bisognava premere due o tre volte. Il tasto in realtà prendeva al primo tocco, ma restava identico per 2–4 secondi (chiamata al server + ricarica di tutto lo snapshot) e la gente ripremeva. Ora la pagina si aggiorna al tocco (ultima timbratura, stato, ore, timeline), il tasto mostra \"Registrazione…\" e il telefono vibra; il server conferma subito dopo con l'orario ufficiale e l'allineamento completo avviene in sottofondo. Un secondo tocco durante la registrazione viene ignorato.",
        tag: "fix",
        audience: "tutti",
      },
      {
        title: "Presenze: i tasti in basso portano a pagine vere",
        description:
          'L\'"Accesso rapido" aveva "Storico" e "Profilo" in arrivo (spenti) e "Presenze" che riportava alla stessa pagina: sembravano rotti. Ora ci sono Le mie ore, Richieste, Manuale e Cambia PIN.',
        tag: "improvement",
        audience: "tutti",
      },
    ],
  },
  {
    version: "1.81.0",
    date: "2026-09-24",
    entries: [
      {
        title: "Termini per cliente: scadenza dal 1° del mese e competenza al mese prima",
        description:
          'Due opzioni nuove nei Termini di pagamento (accordo Univex): "Scadenza dal 1° del mese della fattura" fa partire i giorni dal primo del mese di emissione quando la fattura non dichiara una scadenza propria (se nell\'XML c\'è una scadenza vera, vince quella); "Competenza = mese precedente" mette la competenza al mese prima quando non è scritta in fattura, qualunque sia il giorno. Attive su Univex Healthcare e Univex Freight: le fatture di luglio risultano scadute e finiscono tra quelle da sollecitare.',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.80.4",
    date: "2026-09-23",
    entries: [
      {
        title: "Movimenti: la commissione della distinta non crea una controparte a sé",
        description:
          'Nel testo della banca la commissione di un bonifico multiplo finisce con "- ADD.SPE" (la disposizione con "- ADD.TOT"): la coda non veniva tolta e nasceva la controparte fasulla "beneficiari vari distinta add.spe" accanto a quella vera. Ora ogni coda "ADD.xxx" viene scartata; le 9 righe già importate sono state riunite sotto "beneficiari vari distinta".',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.80.3",
    date: "2026-09-22",
    entries: [
      {
        title: 'Anomalie: "giornata lunga senza stacco" dalle 7 ore',
        description:
          "La segnalazione informativa scatta quando un tratto di lavoro senza pausa né uscita supera le 7 ore (prima 6): a Cerro la pausa cade dopo la sesta ora e la lista si riempiva ogni giorno di avvisi non utili. Le anomalie vere (turno o pausa non chiusi) non cambiano.",
        tag: "improvement",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.80.2",
    date: "2026-09-21",
    entries: [
      {
        title: 'Stipendi: le finanziarie delle cessioni non sono più "da chiarire"',
        description:
          'Le righe di Stipendi Dr intestate a una società (Pitagora SpA, Cofidis, Prestitalia, Sigla, UniCredit) sono le rate delle cessioni del quinto, non dipendenti: ora vengono riconosciute dal nome e stanno in un riquadro a parte "Finanziarie (cessioni del quinto)" col totale, senza menù del motivo. Il conteggio "da chiarire" resta solo per le persone.',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.80.1",
    date: "2026-09-21",
    entries: [
      {
        title: "Stipendi: le note nel file costi non sono dipendenti",
        description:
          'Una riga con un testo nella colonna del cognome ma senza nessuna voce di indirizzamento ("COSTO EXTRA 1", "Nel costo sono inclusi…") viene scartata invece di comparire come persona a costo zero. Maggio passa da 114 a 111 dipendenti, il totale non cambia.',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.80.0",
    date: "2026-09-21",
    entries: [
      {
        title: "Stipendi: il motivo di chi non ha il netto nel mese",
        description:
          'Chi ha il costo ma non lo stipendio (aspettativa non retribuita, infortunio, malattia, cessato, pagato fuori file) si spiega con un menù nella cella: la riga smette di essere evidenziata e il motivo resta scritto. Sopra la tabella il conteggio delle righe ancora da chiarire; sotto, i nomi che stanno nei netti ma non nei costi (liquidazioni, contanti, finanziarie). Colonna "Motivo netto assente" nel CSV.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Stipendi: sede dal file costi e lettura anche di gennaio–maggio",
        description:
          'Quando il file costi non porta l\'appalto, la sede viene dalla "Descrizione ripartizione" del consulente (Savona, Cerro al Lambro…) prima della voce "Altri". La lettura automatica legge anche la cartella "COSTI PERSONALE GENNAIO - MAGGIO" (tracciato per appalto).',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.79.1",
    date: "2026-09-21",
    entries: [
      {
        title: 'File costi: i fogli "Dettagli" di Excel non contano più',
        description:
          'Alla prima lettura automatica il file di giugno risultava di 139 persone invece di 116: Excel aveva aggiunto un foglio "Dettagli1" (nasce col doppio clic su una cella della pivot) e il portale lo sommava al foglio COSTI. Ora quei fogli si ignorano e, nel tracciato completo, ogni codice dipendente conta una volta sola.',
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.79.0",
    date: "2026-09-21",
    entries: [
      {
        title: "Stipendi: il portale legge i file da solo",
        description:
          'Stipendi Dr.xlsx e i COSTI mensili vengono letti direttamente da SharePoint (cartella Personale, la stessa di OneDrive): ogni notte col giro giornaliero e a richiesta col bottone "Aggiorna dai file". Basta tenere i file aggiornati al loro posto. Correzioni a mano (M), spunte Pagato e mensilità dichiarate restano; la riga Stipendi dei Flussi si aggiorna solo se cambia il saldo del mese.',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.78.0",
    date: "2026-09-21",
    entries: [
      {
        title: "Turno intero con più pause",
        description:
          'Per i turni spezzati in tre o più pezzi (9-12:30, 14-15:30, 17:30-20:30) nel Turno intero di Gestione timbrature c\'è "Aggiungi una pausa": una riga per ogni stacco, quante ne servono. Lo scavalco di mezzanotte funziona anche con più pause.',
        tag: "feature",
        audience: "gestione",
      },
      {
        title: "Timbrature tra mezzanotte e le 2: sul giorno giusto",
        description:
          "Un'entrata alle 01:45 finiva sulla card del giorno prima (il portale ragionava col giorno UTC, non con l'ora italiana): la giornata sembrava vuota e si rischiava di inserire doppioni. Ora card, anomalie e ore del Rendiconto usano il giorno italiano.",
        tag: "fix",
        audience: "gestione",
      },
      {
        title: "Stipendi: nomi abbinati in modo tollerante",
        description:
          'Se il nome nel file Stipendi Dr e quello nel file COSTI non sono identici (ordine invertito, una parola in più, "Anna Maria" contro "Annamaria"), il netto si aggancia lo stesso al costo con lo stesso motore delle distinte bancarie. I refusi veri restano da correggere nel file (poi si ricarica).',
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.77.0",
    date: "2026-09-21",
    entries: [
      {
        title: "Stipendi: valori correggibili a mano, con la M",
        description:
          'Nella tabella Stipendi le celle dei costi e dei netti si correggono col doppio clic (Invio salva, vuoto = torna al file). La cella corretta porta una M: nel tooltip chi l\'ha cambiata, quando e il valore del file. Le correzioni sopravvivono ai nuovi import e contano nei Flussi; scrivendo stipendio e saldo a chi manca dal foglio Stipendi Dr si riempie anche un buco. Nel CSV la colonna "Modifiche manuali".',
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.76.0",
    date: "2026-09-18",
    entries: [
      {
        title: "Cambia il PIN da solo, con l'email",
        description:
          "Dalla pagina di accesso: \"PIN dimenticato? Cambialo con l'email\". Scrivi il tuo codice dipendente, ricevi un codice di verifica di 6 cifre all'email registrata in ufficio e scegli il PIN nuovo. Il codice vale 15 minuti e una volta sola. Se non hai un'email registrata, chiedi in ufficio di aggiungerla alla tua scheda.",
        tag: "feature",
        audience: "tutti",
      },
    ],
  },
  {
    version: "1.75.7",
    date: "2026-09-18",
    entries: [
      {
        title: "I turni non chiusi non si possono più scartare",
        description:
          "Scartare un turno o una pausa non chiusi nascondeva un turno incongruente: l'anomalia spariva ma le ore restavano fuori dal conteggio per sempre. Ora il tasto Scarta resta solo per le informative (\"giornata lunga senza stacco\"); per il resto il bottone dice \"solo da correggere\" — si chiudono inserendo l'orario mancante, o eliminando l'entrata spuria se il turno non c'è mai stato. Il blocco vale anche lato server.",
        tag: "improvement",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.75.6",
    date: "2026-09-18",
    entries: [
      {
        title: "Anomalie dei turni: finestra allargata a 60 giorni",
        description:
          "La lista delle anomalie (turni e pause non chiusi) copriva 14 giorni: una giornata non sistemata in tempo spariva dalla lista pur restando aperta. Ora copre 60 giorni — le anomalie non escono più di scena prima di essere state corrette o scartate. Riapparirà anche il pregresso ancora aperto delle ultime settimane: è voluto.",
        tag: "improvement",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.75.5",
    date: "2026-09-18",
    entries: [
      {
        title: "Uscite notturne: il giorno giusto anche nell'inserimento singolo",
        description:
          "Se sull'inserimento singolo (o su \"Aggiungi timbratura mancante\") scrivi l'ora della notte — es. uscita 02:45 di un turno iniziato il pomeriggio — il portale la registra da solo sul giorno dopo, come già faceva il Turno intero. Lo fa soltanto quando l'ora scritta verrebbe prima dell'ultimo passo del turno ancora aperto; l'avviso verde dice chiaramente su che giorno è finita. Chi mette già la data del giorno dopo a mano non cambia nulla.",
        tag: "improvement",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.75.4",
    date: "2026-09-17",
    entries: [
      {
        title: "Apparecchio delle timbrature nella colonna giusta",
        description:
          'L\'IP arrivava, il tipo di apparecchio no: la colonna prevista era in realtà un campo di sistema della geolocalizzazione, in sola lettura. Creata la colonna vera (Apparecchio) e agganciata: dal prossimo aggiornamento ogni timbratura porta anche "Android · Chrome" e simili.',
        tag: "fix",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.75.3",
    date: "2026-09-17",
    entries: [
      {
        title: "Ogni timbratura dice da dove arriva",
        description:
          'Le timbrature registrano indirizzo IP e tipo di apparecchio (es. "Android · Chrome") — anche gli inserimenti manuali, con i dati di chi li ha fatti. In Gestione timbrature si vedono passando il mouse sulla timbratura. Niente posizione GPS.',
        tag: "improvement",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.75.2",
    date: "2026-09-17",
    entries: [
      {
        title: "Turni fino a 24 ore",
        description:
          "Il tetto del turno passa da 16 a 24 ore: i turni spezzati lunghi (entrata all'alba, uscita in tarda serata) non si vedono più rifiutare l'uscita. Attenzione al rovescio: chi dimentica l'uscita trova l'Entrata bloccata il giorno dopo finché non passano 24 ore — in quel caso si timbra prima l'Uscita del turno vecchio, o si chiede la correzione.",
        tag: "improvement",
        audience: "tutti",
      },
      {
        title: "Il portale si aggiorna da solo: basta schede rimaste indietro",
        description:
          "Dopo ogni aggiornamento del portale, le pagine rimaste aperte con la versione vecchia smettevano di funzionare finché qualcuno non ricaricava — è il motivo per cui la timbratrice di sede si bloccava dopo le pubblicazioni. Ora ogni pagina controlla da sola la versione (ogni 4 minuti, e quando torna in primo piano) e si ricarica quando serve. E se una timbratura arriva proprio in quel momento, va in coda con l'orario vero e parte da sola dopo la ricarica: non si perde più.",
        tag: "fix",
        audience: "tutti",
      },
    ],
  },
  {
    version: "1.75.1",
    date: "2026-09-16",
    entries: [
      {
        title: "Card giornata: un turno mai chiuso non si mangia più il giorno dopo",
        description:
          "Con un turno rimasto senza uscita, la card del giorno inglobava anche l'intera giornata successiva (visto sulla card di DR011 del 04/08). Ora un'entrata apre sempre la propria giornata, punto.",
        tag: "fix",
        audience: "gestione",
      },
    ],
  },
  {
    version: "1.75.0",
    date: "2026-09-16",
    entries: [
      {
        title: "Flussi: stipendi arretrati nella colonna Scaduto",
        description:
          "Gli stipendi non ancora pagati dei mesi di pagamento arrivati (mese corrente compreso) compaiono nella colonna Scaduto della riga Stipendi ed entrano nel saldo: la cella del mese mostra i pagati, lo Scaduto il resto, e la somma torna al totale. Vale dove la spunta Pagato è in uso; CSV allineato.",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Nasce il Manuale interno",
        description:
          'Nuovo modulo Manuale nel menù: cerchi un dubbio ("regola non presa", "pagata su Aruba", "versato vuoto") e trovi cosa fare, sezione per sezione. Si aggiorna insieme al portale: ogni novità arriva con la sua voce. Per ora è visibile a chi ha l\'abilitazione Finanze.',
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Resoconto: liste esportabili in CSV",
        description:
          "Le quattro liste del Resoconto (in ritardo e complete, da incassare e da pagare) hanno il bottone Esporta CSV: scarica la lista intera, non solo le 200 righe mostrate a schermo.",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Turni notturni: la giornata è del turno, non del calendario",
        description:
          "Nella gestione timbrature la card di un giorno ora mostra il TURNO aperto quel giorno: l'uscita delle 03:30 compare come ultimo passo del turno di ieri, non come primo evento di oggi (caso DR011). E inserendo o correggendo un turno notturno, gli orari che scavallano la mezzanotte finiscono da soli sul giorno giusto — prima un'uscita alle 03:30 veniva salvata alle 03:30 del giorno sbagliato, PRIMA dell'entrata.",
        tag: "fix",
        audience: "gestione",
      },
      {
        title: "Pivot più maneggevole",
        description:
          "I gruppi si comprimono ed espandono cliccando direttamente sul nome del gruppo (non solo sulla riga del totale in fondo), e sopra la tabella ci sono i bottoni ◀ ▶ per scorrere i mesi senza litigare con le freccine della barra di Windows.",
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Resoconto: giorni futuri in verde",
        description:
          "Negli elenchi da incassare e da pagare la colonna dei giorni ora distingue a colpo d'occhio: rosso se la scadenza è passata, verde se deve ancora arrivare.",
        tag: "improvement",
        audience: "direzione",
      },
      {
        title: "Versione in vista nella barra laterale",
        description:
          "Il numero di versione compare sotto il menù, sopra a “Connesso a Microsoft 365”: per capire se un aggiornamento è arrivato non serve più scorrere fino al fondo della pagina.",
        tag: "improvement",
        audience: "tutti",
      },
      {
        title: "Classificazione più blindata al sync",
        description:
          "Il 16/09 il sync delle 07:15 ha classificato i movimenti con l'euristica nonostante le regole esistessero (mapping colonne momentaneamente rotto: regole caricate ma senza pattern). Ora un elenco di regole tutte senza pattern ferma l'operazione come un errore, invece di classificare male in silenzio; i movimenti di stamattina sono stati risistemati col Riapplica.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.74.3",
    date: "2026-09-15",
    entries: [
      {
        title: "Stipendi: sedi ricavate anche dagli altri mesi, residuo in “Altri”",
        description:
          "Quando il file paghe non porta la sede, ora si guarda prima la sede della stessa persona negli altri mesi (agosto in testa), poi l'appalto in anagrafica; chi resta senza nulla finisce nella voce “Altri” invece di comparire col proprio nome nel filtro.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.74.2",
    date: "2026-09-15",
    entries: [
      {
        title: "Stipendi: filtro sedi anche sui mesi vecchi",
        description:
          "Nei mesi i cui file paghe non portavano l'appalto (giugno con il solo codice azienda, luglio con il nome del dipendente al posto della sede) la colonna e il filtro Etichetta ora mostrano la sede presa dall'anagrafica appalti del portale. Il valore originale del file resta visibile passando il mouse sulla cella.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.74.1",
    date: "2026-09-15",
    entries: [
      {
        title: "Timbrature di nuovo funzionanti",
        description:
          "Dall'8 settembre il portale non vedeva più le timbrature recenti (superate le 999 righe la lettura si fermava alle più vecchie): stato sempre Assente, entrate ripetute e uscite rifiutate. La lettura ora scorre tutta la lista e non perde più nulla.",
        tag: "fix",
        audience: "tutti",
      },
    ],
  },
  {
    version: "1.74.0",
    date: "2026-09-15",
    entries: [
      {
        title: "Flussi: click sulle voci per vedere cosa comprendono",
        description:
          "Cliccando il NOME di Stipendi, Costo fiscale rate/corrente e Altre spese si apre il dettaglio: per gli stipendi i dipendenti col netto e chi è segnato pagato, per le voci fiscali le scadenze del mese, per le Altre spese le tipologie che compongono la media — con le spunte per includere o escludere ogni tipologia (la scelta si salva).",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Altre spese: media vera degli ultimi 2 mesi",
        description:
          "Il valore automatico è la media degli ultimi 2 mesi completi dei costi generali NON fatturati (fuori salari, consulenze, POST EBITDA e tutto ciò che viaggia già a fattura). Il vecchio flag € sulle regole non serve più ed è stato tolto. Il valore scritto a mano vince sempre.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.73.0",
    date: "2026-09-15",
    entries: [
      {
        title: "Fiscale: vista Piani (il foglio DR) e totali per voce",
        description:
          "Nuova vista «Piani»: un rigo per piano di rateizzo (rate pagate/totali, importo, pagato, residuo, prossima e ultima rata) espandibile sulle singole rate con la spunta pagata direttamente lì — è il foglio «DR» del file, ma vivo. Sotto la pivot Da pagare compaiono i totali per voce (da pagare / pagato / complessivo, la terza tabellina del foglio DA PAGARE). Con queste, tutte le tabelle dello scadenziario Excel esistono sul portale.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.72.3",
    date: "2026-09-15",
    entries: [
      {
        title: "Fatture: celle allineate alle nuove colonne",
        description:
          "Nella 1.72.2 l'intestazione era nell'ordine nuovo ma le celle delle righe erano rimaste in quello vecchio: i valori finivano sotto le colonne sbagliate. Ora intestazione, righe e CSV coincidono.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.72.2",
    date: "2026-09-15",
    entries: [
      {
        title: "Fatture: classificazione subito dopo il Totale",
        description:
          "Come già nei Movimenti: nelle Fatture attive e passive le colonne di classificazione (mese di competenza, tipologia, sottocategoria e allocazioni sulle passive, servizio sulle attive) stanno subito dopo il Totale, prima di stati e dettagli. Vale anche per l'ordine del CSV.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.72.1",
    date: "2026-09-15",
    entries: [
      {
        title: "Fatture: Incassata per le attive, Pagata per le passive",
        description:
          "Gli stati mostrati (badge, colonne Fatturazione/Incassi/Banca, filtri, CSV) ora seguono la direzione: una fattura attiva chiusa è «Incassata», una passiva è «Pagata» (e «Non pagata» invece di «Non incassata»). Solo etichette: i conteggi non cambiano.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.72.0",
    date: "2026-09-15",
    entries: [
      {
        title: "Stipendi: colonna Pagato sì/no che guida i Flussi",
        description:
          "Nuova spunta manuale «Pagato» per dipendente sul mese selezionato, con selezione multipla dalla testata (marca/smarca tutte le righe filtrate, es. un appalto intero col filtro Etichetta). Appena esiste almeno una spunta, la riga Stipendi della tabella REALE dei Flussi conta solo chi è segnato pagato, mentre la tabella «solo fatturazioni» conta il totale del mese. Colonna anche nel CSV.",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Fiscale completa: drill-down e «Da registrare»",
        description:
          "Cliccando una cella delle pivot Da pagare/Pagato si aprono le scadenze che la compongono (come il dettaglio del file). L'elenco «Da registrare in futuro» è ora compilabile dal portale (aggiungi/elimina).",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Resoconto: riquadri Tutte da incassare / da pagare",
        description:
          "Accanto ai riquadri dei ritardi, due riquadri gemelli con TUTTE le fatture aperte a prescindere dal ritardo (prima le più in ritardo, poi le future).",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Movimenti: Nr fattura non più troncato",
        description:
          "L'estrazione dei riferimenti fattura dalla descrizione si fermava a 4 numeri e 120 caratteri: un bonifico che salda molte fatture usciva monco nel CSV. Ora fino a 12 riferimenti e 240 caratteri (vale per i movimenti importati da qui in avanti).",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.71.1",
    date: "2026-09-15",
    entries: [
      {
        title: "Flussi: esclusioni trovano tutte le controparti",
        description:
          "La checklist delle esclusioni tagliava l'elenco alle prime 400 controparti in ordine alfabetico: tutto ciò che veniva dopo la S (es. Univex) non compariva nemmeno cercandolo. Ora la ricerca guarda l'elenco completo e il taglio vale solo per la lista mostrata senza ricerca; anche l'autocomplete dei fornitori nelle girate è completo.",
        tag: "fix",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.71.0",
    date: "2026-09-15",
    entries: [
      {
        title: "Nuova tab Fiscale: lo scadenziario si compila sul portale",
        description:
          "Le viste dell'Excel di Sabrina diventano native: elenco scadenze con filtri e modifica riga per riga (nuova scadenza, importo, data, pagata SI/NO, elimina), pivot «Da pagare» e «Pagato» per voce e mese, export CSV di ogni vista. Ogni modifica aggiorna subito le voci «Costo fiscale» dei Flussi di cassa. L'import dell'Excel resta per la transizione: sostituisce le righe da file e conserva quelle inserite sul portale.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.70.1",
    date: "2026-09-15",
    entries: [
      {
        title: "Vista direzione a Lucrezia Pratesi e Sabrina Guidarelli",
        description:
          "Le utenze DR000 (Lucrezia Pratesi) e DR002 (Sabrina Guidarelli) vedono ora le schermate della direzione — Finanze, Fatture e novità riservate — con le loro credenziali di sempre. La tab Amministrazione resta riservata all'amministratore di sistema.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.70.0",
    date: "2026-09-15",
    entries: [
      {
        title: "Flussi: girate solo a incasso avvenuto",
        description:
          "Le righe girata (es. quota DR Logistics sulle iMile facchinaggio) non mostrano più quote previsionali sulle scadenze attese dei mesi futuri: la quota matura SOLO quando l'incasso del cliente arriva davvero (dal 01/09/2026) e resta nello Scaduto al netto dei bonifici reali già fatti al fornitore — lo stesso regime nato per la FPR 220/26, ora esteso a tutte le fatture e a tutte le regole, in entrambe le tabelle.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.69.1",
    date: "2026-09-15",
    entries: [
      {
        title: "Stipendi: il Versato conta anche i bonifici singoli",
        description:
          "La colonna Versato ora somma, oltre alle distinte Stipendi SEPA, anche i bonifici singoli eseguiti verso un dipendente del mese (alcuni stipendi viaggiano fuori distinta). Riba e bonifici ai fornitori restano esclusi.",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.69.0",
    date: "2026-09-14",
    entries: [
      {
        title: "Flussi: voci fiscali dallo scadenziario",
        description:
          "Nuovo pannello \u00abScadenziario fiscale\u00bb nei Flussi di cassa: importa Fiscale\\SCADENZARIO FISCALE__aggiornato.xlsx e le scadenze non pagate riempiono in automatico \u00abCosto fiscale rate\u00bb (debiti di anni precedenti, rateizzazioni, cartelle) e \u00abCosto fiscale corrente\u00bb (imposte dell'anno) nei mesi senza valore manuale, in entrambe le tabelle e nel CSV. Le rate di finanziamenti/noleggi del file restano fuori dalle voci fiscali; gli importi ancora da rateizzare sono segnalati in nota.",
        tag: "feature",
        audience: "direzione",
      },
      {
        title: "Stipendi: mensilit\u00e0 correggibili a mano",
        description:
          "La colonna Mens. ora si modifica con un clic (12\u201315): il valore dichiarato vince sulla stima dai ratei paghe, che resta col \u2248. Corretta anche la lettura delle date della Mappatura (fine contratto e proroghe arrivavano vuote dal browser).",
        tag: "improvement",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.68.0",
    date: "2026-09-14",
    entries: [
      {
        title: "Stipendi: livello, contratto e mensilità",
        description:
          "La tab Stipendi mostra tre colonne in più per dipendente: livello contrattuale e tipo di contratto (dalla «Mappatura Dipendenti» in Personale\\DIPENDENTI, caricabile dal nuovo pannello Importa mappatura) e le mensilità stimate dai ratei delle mensilità aggiuntive nei file paghe (12, 13 o 14). Le nuove colonne finiscono anche nel CSV.",
        tag: "feature",
        audience: "direzione",
      },
    ],
  },
  {
    version: "1.67.1",
    date: "2026-09-14",
    author: "Simone Russo",
    entries: [
      {
        tag: "improvement",
        audience: "direzione",
        title: 'Flussi: la tabella "solo fatturazioni" è la copia completa di quella sopra',
        description:
          "Correzione su indicazione di Simone: stesso Scaduto di partenza (i residui aperti reali, identici riga per riga), stesse esclusioni, e ora dentro anche girate, prefatture e le quattro voci manuali (Stipendi, costi fiscali, Altre spese) — l unica differenza è che dai mesi in avanti le fatture pesano per il fatturato pieno alla scadenza, senza scalare i movimenti bancari. Il saldo di partenza delle due tabelle ora coincide; sezione CSV allineata.",
      },
    ],
  },
  {
    version: "1.67.0",
    date: "2026-09-14",
    codename: "Stipendi stimati",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Flussi: stima automatica degli stipendi futuri",
        description:
          "Per i mesi senza dato reale la riga Stipendi si riempie da sola con la media del NETTO DOVUTO degli ultimi 2 mesi di Stipendi Dr (si usa il netto dovuto e non il saldo, che nei mesi con anticipi è abbattuto). La stima entra in celle, totale e saldo come le altre spese automatiche, con la nota sotto la tabella; appena arriva il dato vero dall'import, vince quello.",
      },
    ],
  },
  {
    version: "1.66.1",
    date: "2026-09-14",
    author: "Simone Russo",
    entries: [
      {
        tag: "improvement",
        audience: "direzione",
        title: "Stipendi: colonne Stipendio, Anticipo e Saldo per dipendente",
        description:
          "Nella tabella del mese, accanto al costo azienda, ora ci sono le tre colonne dal file Stipendi Dr: netto dovuto, anticipi già versati e saldo da pagare, abbinate per nome e presenti anche nel CSV (totali in fondo).",
      },
    ],
  },
  {
    version: "1.66.0",
    date: "2026-09-14",
    codename: "Netto in cassa",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: 'Stipendi: import di "Stipendi Dr.xlsx" e riga Flussi col NETTO',
        description:
          'Nuovo bottone "Importa Stipendi Dr (netti)": legge il file di Personale con un foglio per mese (STIPENDIO netto dovuto, ANTICIPO già versato, SALDO da pagare) e, a scelta, aggiorna le righe "Stipendi" dei Flussi di cassa col SALDO sul mese di pagamento — il movimento di cassa vero, non il costo lordo. In tab compare la card "Netto da pagare" accanto a costo e versato. I mesi con saldo zero (tutto già anticipato) non generano righe.',
      },
    ],
  },
  {
    version: "1.65.1",
    date: "2026-09-14",
    author: "Simone Russo",
    entries: [
      {
        tag: "fix",
        audience: "direzione",
        title: 'Stipendi: il "Versato" ora legge le distinte "Stipendi SEPA"',
        description:
          'Il tipo pagamento reale delle distinte salari BPM è "Stipendi SEPA" (non "salari"): la card e la colonna Versato ora le agganciano. Copertura attuale dai report Esiti pagamenti importati: maggio quasi completo, giugno-agosto parziali — importando i report mancanti in Storico estratti la colonna si riempie da sola.',
      },
    ],
  },
  {
    version: "1.65.0",
    date: "2026-09-14",
    codename: "Versato in banca",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: 'Stipendi: colonna e card "Versato in banca"',
        description:
          "Accanto al costo di competenza ora c'è l'EFFETTIVO uscito dal conto verso i dipendenti: le disposizioni salari delle distinte BPM (report Esiti pagamenti) eseguite nel mese successivo alla competenza, abbinate per nome al dipendente — card col totale del mese, colonna per persona, riga nel CSV. Le disposizioni che non trovano il dipendente vengono contate a parte.",
      },
      {
        tag: "fix",
        audience: "direzione",
        title: "Import estratto conto: guardia sull'era del sync bancario",
        description:
          "Un xlsx che sconfina oltre la data di taglio Excel→API creava doppioni invisibili al controllo chiavi (le chiavi delle due fonti non possono incrociarsi — caso dei 9 movimenti doppi del 22/07, bonifico RN compreso). Ora quelle righe vengono scartate in automatico e contate nell'esito dell'import.",
      },
    ],
  },
  {
    version: "1.64.0",
    date: "2026-09-14",
    codename: "Cumulato e solo fatturazioni",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Flussi di cassa: bottone Cumulato",
        description:
          "Nuovo interruttore accanto ai controlli della tabella: ogni colonna mostra il progressivo fino a quel momento — a settembre scaduto + settembre, a ottobre scaduto + settembre + ottobre, e così via. Vale per entrate, uscite, girate, voci manuali, saldo e anche per la nuova tabella del fatturato.",
      },
      {
        tag: "feature",
        audience: "direzione",
        title: 'Flussi di cassa: seconda tabella "solo fatturazioni"',
        description:
          "Sotto la tabella principale ce n'è una identica ma a FATTURATO pieno alla scadenza (al netto delle note di credito collegate), senza guardare le movimentazioni bancarie: le fatture già incassate o pagate ci sono. Niente voci manuali, girate o prefatture: solo fatturazioni, con saldo dedicato e sezione aggiuntiva nell'export CSV.",
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Stipendi: si caricano anche i mesi gennaio–maggio",
        description:
          'Il parser riconosce anche il tracciato per-appalto dei file "Costi Personale <mese>" (un foglio per appalto, senza codici dipendente né mese nel contenuto): l\'appalto arriva dal nome del foglio, il mese dal nome del file ed è comunque correggibile in anteprima, dove ora si vedono anche i fogli letti.',
      },
    ],
  },
  {
    version: "1.63.0",
    date: "2026-09-14",
    codename: "Stipendi ed esclusioni nel Resoconto",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Nuova tab Stipendi in Finanze",
        description:
          'Il costo del personale entra nel portale: si carica il file paghe del mese ("COSTI <mese>" da OneDrive Personale/MENSILITA\') e la tab mostra il dettaglio per dipendente — ordinario, straordinari, ferie/permessi, mensilità aggiuntive, TFR, totale e costo medio orario — con totale del mese, confronto col mese precedente, filtri per appalto/etichetta ed export CSV. Ricaricare un mese lo sostituisce (niente doppioni) e il file viene controllato riga per riga: se i componenti di un dipendente non tornano col totale, l\'anteprima lo segnala. Al salvataggio, a scelta, si aggiorna da sola la riga "Stipendi" nei Flussi di cassa sul mese di pagamento (proposto il mese successivo alla competenza).',
      },
      {
        tag: "feature",
        audience: "direzione",
        title: "Resoconto: filtro esclusioni condiviso coi Flussi",
        description:
          'Accanto alle fasce di ritardo c\'è il nuovo interruttore "Applica esclusioni": toglie dal quadro (situazione fatture, ritardi da incassare/pagare, elenco) le stesse controparti escluse nella tab Flussi di cassa, finestre di mesi comprese. Spento di default: il resoconto resta canonico finché non serve la vista al netto degli esclusi.',
      },
    ],
  },
  {
    version: "1.62.0",
    date: "2026-09-14",
    codename: "Girate configurabili",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Le girate si impostano dalle regole, non dal codice",
        description:
          "Nei Flussi di cassa la quota verso DR Logistics diventa una GIRATA configurabile: dal pannello Esclusioni si scrive 'Se entra una fattura da [cliente] gira il [%] a [fornitore]' — fornitore a scelta tra DR Logistics, RN Servizi o un campo libero con l'autocompletamento dai fornitori veri, più un filtro facoltativo sull'oggetto della fattura. Ogni regola genera la sua riga tra le uscite, intitolata al solo nome del fornitore e con lo stesso stile delle altre righe. Il caso speciale della facchinaggio di luglio (90% della FPR 220/26 in Scaduto al netto dei bonifici reali) resta attivo sulle girate verso DR Logistics.",
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Controparti simili unite in tutte le viste",
        description:
          "Le grafie diverse della stessa azienda (POSTADOC in tre varianti, WIDEM con e senza 'LOGISTICA ITALIA', AS SOLUTION/AS SOLUTIONS, SCORRANO GROUP...) ora si accorpano: i GRUPPI sulla lista GruppiControparti (Titolo = nome del gruppo, Membri = un nome per riga) vengono applicati alla chiave di raggruppamento usata da Overview incassi, Resoconto, Flussi e regole — una riga sola per azienda, ovunque.",
      },
    ],
  },
  {
    version: "1.61.0",
    date: "2026-09-08",
    codename: "Quota DR Logistics",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Il 90% delle iMile di facchinaggio va a DR Logistics",
        description:
          "Nei Flussi di cassa le fatture iMile con oggetto 'SERVIZI DI FACCHINAGGIO' + 'VIA DEL TECCHIONE' generano la riga '≈ Quota DR Logistics': il 90% dell'importo (IVA compresa) esce nello stesso periodo dell'incasso atteso, colonna Scaduto compresa, e pesa su saldo ed export CSV. È l'UNICA cosa dovuta a DR Logistics: le sue fatture da fornitore (pregresso compreso) non contano più in questa vista — nel Resoconto restano visibili come prima.",
      },
    ],
  },
  {
    version: "1.60.0",
    date: "2026-09-08",
    codename: "Il manuale è sacro",
    author: "Simone Russo",
    entries: [
      {
        tag: "fix",
        audience: "gestione",
        title: "Le classificazioni fatte a mano non si toccano più",
        description:
          "Un movimento corretto con la matita viene marcato come MANUALE (badge M accanto alla tipologia): da quel momento regole, 'Riapplica tutte le regole' e la regola dipendenti lo lasciano stare. Chiude il caso degli appalti inseriti da DG e ricoperti dal segnaposto della regola al Riapplica del 07/09 — i valori sovrascritti sono stati recuperati dallo storico versioni di SharePoint.",
      },
      {
        tag: "feature",
        audience: "gestione",
        title: "Sottocategoria e allocazioni sulla singola fattura",
        description:
          "La matita delle fatture ora ha anche Sottocategoria, Allocazione primaria e Allocazione secondaria: valori scritti lì vincono campo per campo sulla regola del fornitore — l'appalto specifico di una fattura ha finalmente una casa che nessuna operazione di massa può calpestare. Menu vincolati allo stesso vocabolario delle regole. Richiede le colonne Sottocategoria/AllocazionePrimaria/AllocazioneSecondaria sulle due liste fatture (già create).",
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Esclusioni e preset nei Flussi di cassa, viste in ordine",
        description:
          "Raccolta delle patch 1.59.1→1.59.5: colonna Classificazione subito dopo l'importo nei Movimenti; esclusioni dei Flussi a quadratini con ricerca (le già escluse spariscono dall'elenco) e PRESET salvabili con un nome da riapplicare al volo; viste del Resoconto in ordine alfabetico; le fatture 'Non gestite' contano anche nei Flussi di cassa (caso iMile: ora Flussi e Resoconto dicono la stessa cifra).",
      },
    ],
  },
  {
    version: "1.59.0",
    date: "2026-09-08",
    codename: "Regole alla mano",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Altre spese automatiche nei Flussi di cassa",
        description:
          'Sulle regole movimenti c\'è il flag € "Conta nelle Altre spese" (clic sulla € nella riga, o spunta nel modulo): i movimenti classificati dalle regole flaggate fanno la media degli ultimi 2 mesi pieni e riempiono da soli la riga Altre spese, in corsivo col segno ≈. Un valore scritto a mano nel mese vince sempre. Richiede la colonna AltreSpese (Sì/No) su RegoleFinanza.',
      },
      {
        tag: "feature",
        audience: "direzione",
        title: "Compensazione a spunta nel Resoconto",
        description:
          "Nell'elenco totale delle fatture ogni riga ha un quadratino: spuntando le attive si vedono Totale documento e netto a incassare, spuntando le passive Totale e netto a pagare, e spuntando dai due lati appare la compensazione — un saldo unico, verde se resta da incassare, rosso se resta da pagare. In più le fatture aperte mostrano il ritardo (+N gg, rosso) o l'anticipo (fra N gg, verde) rispetto alla scadenza.",
      },
      {
        tag: "improvement",
        audience: "gestione",
        title: "Suggerimenti coi nomi veri e regole a portata di matita",
        description:
          "Scrivendo il pattern di una regola (o un termine d'incasso) compaiono i nomi VERI di clienti e fornitori presi dalle fatture: un clic inserisce il nome esatto, niente più refusi. Dalla matita di un movimento, un clic sulla regola che l'ha classificato la apre direttamente in modifica. E la matita dei termini d'incasso ora porta al modulo di modifica invece di sembrare morta.",
      },
    ],
  },
  {
    version: "1.58.0",
    date: "2026-09-07",
    codename: "Basta etichette inventate",
    author: "Simone Russo",
    entries: [
      {
        tag: "improvement",
        audience: "gestione",
        title: "Abolita l'euristica generica sui movimenti",
        description:
          'Un movimento in uscita che nessuna regola riconosce non riceve più etichette di comodo ("Bonifico uscita", "Altro", "Estero"): resta senza tipologia e va in Anomalie finché una regola o la matita non lo classificano. Restano le tipologie tecniche della causale bancaria (commissioni, bolli, F24, carte), che sono fatti e non ipotesi. Il pulsante "Riapplica tutte le regole" ripulisce anche lo storico: le etichette generiche senza una regola che le giustifichi si svuotano.',
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Semaforo freschezza dati Aruba",
        description:
          'Accanto a "Dati Aruba aggiornati al" ora si vede anche QUANDO sono arrivati l\'ultima volta prima nota (incassi/pagamenti) e stati di pagamento dal PC aziendale — e diventano rossi con un avviso se il dato ha più di 26 ore. Un passo del giro fermo si nota in pagina, non dopo settimane. Richiede le colonne UltimoIncassi e UltimoStati su ArubaConfig.',
      },
      {
        tag: "fix",
        audience: "gestione",
        title: "Letture delle regole a prova di rete",
        description:
          "Le regole di classificazione (movimenti e fatture) si leggono ora seguendo tutte le pagine della risposta: sotto carico SharePoint può restituire una pagina parziale spacciata per completa, e un movimento veniva classificato male nonostante la regola esistesse (caso RN Servizi del 7/9). Lo scarico giornaliero della prima nota ora ritenta da solo in caso di timeout.",
      },
    ],
  },
  {
    version: "1.57.0",
    date: "2026-09-07",
    codename: "Flussi di cassa",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Nuova tab Flussi di cassa",
        description:
          "Entrate e uscite attese, per mese o per settimana, dalle scadenze delle fatture aperte (stesse regole del Resoconto) e spaccate per controparte. In più le righe che le fatture non conoscono — Stipendi, Costo fiscale rate, Costo fiscale corrente, Altre spese — compilabili direttamente in griglia, la prefatturazione e in fondo il Delta saldo. Le uscite viaggiano col segno meno: la griglia incollata in Excel si somma da sola. Filtri dal/fino al ed esclusioni per controparte, anche solo per una finestra di mesi (per tenere fuori chi non paga e le casse esterne). Richiede la lista SharePoint FlussiCassa per righe manuali ed esclusioni.",
      },
    ],
  },
  {
    version: "1.56.0",
    date: "2026-09-07",
    codename: "Liste di classificazione",
    author: "Simone Russo",
    entries: [
      {
        tag: "improvement",
        audience: "gestione",
        title: "La tipologia delle fatture si sceglie da una lista",
        description:
          "Ovunque si classifichi una fattura passiva — doppio click sulla cella, riga di modifica, finestra di modifica e classificazione in blocco — la tipologia si sceglie ora da un menu con le sole voci previste dalle regole, senza testo libero. Un valore fuori lista già salvato resta visibile e selezionabile finché non viene corretto; lasciare vuoto significa affidarsi alla regola del fornitore.",
      },
      {
        tag: "improvement",
        audience: "gestione",
        title: "Correzione anomalie con gli stessi menu della matita",
        description:
          "La correzione dei movimenti dalla pagina Anomalie usa gli stessi menu a vocabolario della matita: tipologia, sottocategoria e allocazioni si scelgono dalle voci ufficiali, con la cascata che mantiene coerenti sottocategoria e allocazione secondaria.",
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Nella previsione i pagamenti hanno il segno meno",
        description:
          "Nella previsione del Resoconto le uscite (fatture da pagare e prefatture passive) compaiono in negativo, e nell'export CSV il residuo delle fatture da pagare esce col segno meno: incollando in Excel le colonne si sommano algebricamente senza ritocchi a mano. Il saldo non cambia.",
      },
    ],
  },
  {
    version: "1.55.0",
    date: "2026-09-02",
    codename: "Giro su richiesta",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Sincronizza da Aruba avvia anche il giro completo",
        description:
          "Premendo Sincronizza da Aruba, oltre alle fatture nuove parte una richiesta di giro completo: entro una decina di minuti il PC aziendale scarica e spedisce anche stati di pagamento, incassi registrati e collegamenti delle note di credito — senza aspettare gli orari pianificati. Requisito: il PC aziendale deve essere acceso; a PC spento la richiesta resta valida un'ora e viene raccolta alla riaccensione.",
      },
    ],
  },
  {
    version: "1.54.0",
    date: "2026-09-01",
    codename: "Stati di pagamento automatici",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Gli stati di pagamento segnati su Aruba arrivano da soli",
        description:
          "Quello che l'amministrazione registra su Aruba nella colonna Pagamenti (pagata, stornata, non pagata) ora viaggia col giro automatico giornaliero, insieme ai collegamenti delle note di credito — e la copertura si estende anche all'anno 2024. Due protezioni: il giro non fa MAI retrocedere uno stato (una fattura pagata o stornata non torna aperta in automatico: le correzioni all'indietro restano un gesto umano) e i pagamenti parziali non vengono scritti come stato, perché gli importi veri li porta già il report incassi.",
      },
    ],
  },
  {
    version: "1.53.1",
    date: "2026-08-26",
    codename: "Conferme visibili",
    author: "Simone Russo",
    entries: [
      {
        tag: "fix",
        audience: "direzione",
        title: "Mezzi: conferme senza dialog di sistema",
        description:
          "L'import del database e i bottoni Elimina non usano più la finestra di conferma del browser (che in certi contesti — es. la preview dentro l'editor Lovable — viene soppressa in silenzio e l'azione sembrava non partire): ora il bottone si arma al primo click e conferma al secondo. Dopo l'import resta a schermo un riepilogo con i conteggi (mezzi, scadenze, contratti…) oltre al toast.",
      },
    ],
  },
  {
    version: "1.53.0",
    date: "2026-08-26",
    codename: "Gestione Mezzi",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Nuovo modulo Mezzi: tutto il parco in un posto solo",
        description:
          "Parco completo (noleggio e proprietà, operativi e dismessi/dirigenziali) con dati del libretto, link ai documenti, stato e appalto. Scadenze con semafori 90/60/30 giorni e alert email automatici a Diego e Francesco (destinatari e soglie parametrizzabili), affidamenti mezzo–autista con storico, contratti di noleggio con segnalazione dei canoni fuori mercato rispetto alla mediana di categoria, registro multe con match automatico dell'autista dallo storico e workflow di contestazione/detrazione, permessi ZTL per comune con verifica giro, officina con storico interventi e costi, letture km con proiezione degli sforamenti contrattuali, rifornimenti carburante. Export CSV per Excel e backup JSON.",
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Utenza Proprietà (ADM002)",
        description:
          "Nuova utenza per la proprietà con la stessa vista dell'amministratore di sistema — Finanza e Mezzi compresi — ma senza la tab Amministrazione.",
      },
    ],
  },
  {
    version: "1.52.0",
    date: "2026-08-17",
    codename: "Completa dagli XML",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Le fatture senza descrizione si completano da sole",
        description:
          'Nuovo bottone "Completa dagli XML" accanto a Sincronizza (attive e passive): per le fatture in archivio senza oggetto/descrizione — tipicamente entrate da report senza XML — il portale riscarica il dettaglio via API Aruba e riempie oggetto, descrizione, scadenza dichiarata e imponibile mancante. Il numero della fattura fa da controprova: se Aruba risponde con un documento diverso, la riga viene saltata e segnalata. Rispetta i filtri attivi: filtra prima, completa poi.',
      },
    ],
  },
  {
    version: "1.51.0",
    date: "2026-08-17",
    codename: "Pivot attive e imponibile",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Pivot anche sulle fatture attive, con scelta totale/imponibile",
        description:
          "Nella tab Pivot ora ci sono tre sezioni: movimenti, fatture attive e fatture passive. Sulle pivot delle fatture si sceglie se leggere gli importi al totale (con IVA) oppure all'imponibile (senza IVA): imponibile e imposta arrivano dall'XML di ogni fattura.",
      },
      {
        tag: "fix",
        audience: "direzione",
        title: "Le fatture stornate non pesano piu' nel Resoconto",
        description:
          "Una fattura coperta da nota di credito collegata e' stornata: non compare piu' tra le cose da incassare o da pagare, anche se l'incasso non e' mai stato gestito sulla fatturazione. Le note di credito parziali abbattono il residuo per la loro parte. Sistemato anche il sollecito: tra le fatture da portare in compensazione non finiscono piu' quelle gia' saldate.",
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Aggiornamenti automatici alle 9, 12, 15 e 16:30",
        description:
          "Banca e fatturazione si sincronizzano quattro volte al giorno (lun-sab): alle 9, alle 12, alle 15 e alle 16:30. Pochi minuti dopo passa anche l'aggiornamento di prima nota, incassi e note di credito.",
      },
    ],
  },
  {
    version: "1.50.0",
    date: "2026-08-14",
    codename: "Cosa succedera' entro il...",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Proiezione a data nel Resoconto",
        description:
          "Sotto il resoconto c'e' il nuovo pannello \"Cosa succedera' entro il...\" (chiuso, si apre al bisogno): scelta una data, mostra fianco a fianco le fatture attive e passive in scadenza entro quel giorno, con il totale ancora aperto in grande (da incassare a sinistra, da pagare a destra), i totali di pagato e stornato accanto, e per ogni fattura l'esito — Pagato, Stornato o ancora aperto. Sostituisce la vecchia simulazione dei termini a giorni.",
      },
    ],
  },
  {
    version: "1.49.0",
    date: "2026-08-14",
    codename: "Gli incassi si aggiornano da soli",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Incassi e pagamenti registrati aggiornati automaticamente ogni mattina",
        description:
          "L'ultimo passaggio manuale della catena e' stato automatizzato: lo script del mattino, dopo aver scaricato la prima nota da Aruba, somma le rate per fattura e aggiorna il portale da solo. Per sicurezza il canale automatico applica SOLO gli aumenti dell'incassato: una riduzione o un azzeramento non vengono mai applicati automaticamente \u2014 vengono contati e lasciati all'import manuale, che continua a chiedere conferma esplicita. Nessun dato puo' diminuire senza una decisione umana.",
      },
    ],
  },
  {
    version: "1.47.0",
    date: "2026-08-14",
    codename: "La tab Pivot",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Le pivot hanno la loro tab, con filtri per anno, mese e fiscal week",
        description:
          "Le viste pivot di movimenti e fatture passive escono dalle tab d'origine e vivono nella nuova tab Pivot di Finanze. In cima ci sono i filtri multi-selezione per anno, mese e fiscal week (settimana ISO), combinabili tra loro; le colonne di raggruppamento restano attivabili e disattivabili come in Excel. Gli incassi ora compaiono sotto l'allocazione primaria \"Incasso\" invece che tra i non classificati.",
      },
    ],
  },
  {
    version: "1.46.0",
    date: "2026-08-14",
    codename: "Regole fatture in ordine",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Le regole delle fatture si unificano e si cercano come quelle dei movimenti",
        description:
          "Nel pannello delle regole fatture ci sono il bottone \"Unifica regole uguali\" — le regole con gli stessi esiti diventano una sola, con l'elenco dei fornitori separato da virgole (spezzato in regole gemelle oltre i 240 caratteri) — e la ricerca istantanea nell'elenco. Il riconoscimento non cambia: un elenco unito vale esattamente quanto le regole separate.",
      },
    ],
  },
  {
    version: "1.45.0",
    date: "2026-08-14",
    codename: "La pivot in casa",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Viste pivot su Movimenti e Fatture passive",
        description:
          "Sopra i Movimenti e sopra le Fatture passive ci sono due viste riassuntive stile tabella pivot: la SINTESI (allocazione primaria \u00d7 tipologia, coi subtotali per allocazione e il totale generale) e il DETTAGLIO (allocazioni, tipologia, sottocategoria e cliente in riga, mesi in colonna \u2014 per le fatture il mese di competenza). Nel dettaglio le colonne di raggruppamento si attivano e disattivano con un click. Entrambe partono chiuse per non rallentare l'apertura e fotografano la selezione corrente: cambiando filtri cambia la pivot.",
      },
      {
        tag: "feature",
        audience: "direzione",
        title: "Sottocategoria e allocazioni visibili sulle fatture passive",
        description:
          "La tabella delle fatture passive (e il suo export) ora mostra anche Sottocategoria, Allocazione primaria e Allocazione secondaria accanto alla tipologia, con i filtri a imbuto su ogni colonna.",
      },
    ],
  },
  {
    version: "1.44.0",
    date: "2026-08-13",
    codename: "Regole e filtri, stessa lingua ovunque",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "La tab Regole ora contiene anche le regole delle fatture",
        description:
          "In Finanze, la tab Regole ha due sezioni affiancate: Regole movimenti (quelle di sempre) e Regole fatture \u2014 lo stesso pannello che vive nella tab Fatture, con form AND/OR, vocabolario condiviso, modifica ed eliminazione. Le regole sono le stesse ovunque: cambiarle da una parte vale anche dall'altra.",
      },
      {
        tag: "feature",
        audience: "direzione",
        title: "Filtri a tendina di classificazione anche sulle fatture",
        description:
          "Sopra l'elenco delle fatture (attive e passive) ci sono le stesse tendine dei Movimenti: Tipologia, Mese competenza, Sottocategoria, Allocazione primaria e secondaria, con ricerca incorporata e voce \"(non classificata)\" per isolare al volo cio' che manca. Si combinano con tutti i filtri esistenti.",
      },
    ],
  },
  {
    version: "1.43.0",
    date: "2026-08-13",
    codename: "Le regole si importano da Excel",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Regole delle fatture passive importate in blocco da Excel",
        description:
          "Nella scheda delle regole fatture c'e' il nuovo riquadro \"Importa regole da Excel\": caricando il file con l'elenco fornitore -> tipologia/sottocategoria/allocazioni, le regole si creano tutte insieme, comprese quelle di nuovo tipo con la condizione sull'oggetto della fattura (es. fornitore + \"Locazione\" -> Affitto). Le annotazioni della colonna Nota vengono conservate nel campo note della regola senza influenzare il riconoscimento, le regole gia' presenti vengono riconosciute e saltate, e le regole con condizione sull'oggetto ora vincono sempre sulla regola generica dello stesso fornitore.",
      },
    ],
  },
  {
    version: "1.42.0",
    date: "2026-08-13",
    codename: "Il separatore decimale non fa piu' danni",
    author: "Simone Russo",
    entries: [
      {
        tag: "fix",
        audience: "direzione",
        title: "Importi letti correttamente con qualsiasi separatore decimale",
        description:
          "Il lettore dei file bancari ora riconosce il separatore decimale riga per riga (virgola o punto, con o senza separatore delle migliaia): un file con gli importi col punto decimale non puo' piu' entrare moltiplicato per 100.",
      },
      {
        tag: "feature",
        audience: "direzione",
        title: "Correzione in posto degli importi corrotti, senza perdere il lavoro fatto",
        description:
          "Caricando il file corretto della banca, l'anteprima dell'import riconosce le righe d'archivio che valgono esattamente 100 volte una riga del file (stesso giorno e stessa descrizione) e le corregge SUL POSTO: si aggiorna solo l'importo. Classificazioni, note, correzioni manuali e agganci restano intatti \u2014 nessun annullamento, nessuna cancellazione.",
      },
    ],
  },
  {
    version: "1.41.0",
    date: "2026-08-13",
    codename: "Le tranche si agganciano da sole",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Distinte pagate in piu' addebiti: aggancio automatico al centesimo",
        description:
          "Quando la banca addebita una distinta in piu' movimenti (es. gli stipendi in 7 addebiti), il portale trova da solo la combinazione di uscite che somma esattamente alla distinta \u2014 al centesimo \u2014 e la aggancia senza bisogno di click: le disposizioni per beneficiario compaiono subito nei Movimenti. La ricerca considera fino a 30 movimenti candidati entro 10 giorni dalla data della distinta. Se la quadratura perfetta non esiste, la riga della distinta mostra la migliore combinazione trovata con lo scarto in euro, per capire al volo cosa manca (un addebito non ancora arrivato dalla banca, una commissione, una distinta diversa).",
      },
    ],
  },
  {
    version: "1.40.0",
    date: "2026-08-13",
    codename: "Regole col segno",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Le regole distinguono entrate e uscite, e c'e' il jolly",
        description:
          "Ogni regola puo' valere solo per le entrate o solo per le uscite (campo Segno importo), e il pattern jolly * prende tutto cio' che le regole piu' specifiche non hanno gia' classificato \u2014 il jolly agisce sempre per ultimo. Nella matita del movimento c'e' inoltre \u201cPerche' questa classificazione?\u201d: l'elenco delle regole che colpiscono quel movimento, col termine esatto che ha fatto scattare il match.",
      },
    ],
  },
  {
    version: "1.39.0",
    date: "2026-08-13",
    codename: "La distinta si apre da sola",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "I pagamenti cumulativi si mostrano gia' divisi per beneficiario",
        description:
          "Nei Movimenti (e nelle viste dell'Overview) il movimento agganciato a una distinta non compare piu' come totale unico: al suo posto ci sono le singole disposizioni, una per beneficiario, gia' classificate come Pagamento Salario con l'appalto della persona e il badge della distinta \u2014 dal quale si risale sempre al pagamento cumulativo di provenienza. Se la banca ha addebitato una cifra diversa dalla somma delle disposizioni, una riga di resto fa quadrare i totali al centesimo. L'archivio bancario sottostante resta intatto.",
      },
    ],
  },
  {
    version: "1.38.0",
    date: "2026-08-13",
    codename: "Regole anche per le fatture",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Le fatture si classificano con le regole, come i movimenti",
        description:
          "Nell'archivio fatture (attive e passive, separate) c'e' la sezione Regole di classificazione: “se il cliente include … E/O l'oggetto include … allora tipologia, sottocategoria, allocazioni, servizio” — con l'operatore AND/OR a scelta e lo stesso vocabolario a cascata delle regole dei movimenti. Le regole si modificano sul posto e valgono subito su colonne, filtri ed export.",
      },
    ],
  },
  {
    version: "1.37.0",
    date: "2026-08-13",
    codename: "Fatture che si spiegano",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Oggetto fattura e Descrizione in colonna, su attive e passive",
        description:
          "Due colonne nuove nell'archivio fatture: l'Oggetto fattura (la causale scritta in testa al documento) e la Descrizione (le voci delle righe). Filtrabili come tutte le altre, presenti nell'export CSV e alimentate dal sync automatico. Il mese di competenza ha inoltre la regola di ripiego impostabile: giorno 15, mese successivo all'emissione o mese di emissione. E i collegamenti nota di credito registrati su Aruba entrano da soli nell'archivio.",
      },
    ],
  },
  {
    version: "1.36.0",
    date: "2026-08-13",
    codename: "Le NC si collegano da sole",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "I collegamenti nota di credito arrivano dal gestionale Aruba",
        description:
          "Le associazioni NC-fattura gia' registrate su Aruba (la colonna Documenti collegati) vengono estratte automaticamente e portate nell'archivio del portale: le note di credito ancora scollegate ricevono il riferimento alla fattura rettificata, senza mai toccare i collegamenti gia' fatti. Residui, stato \u201cannullata da NC\u201d ed eccedenze si aggiornano di conseguenza. Nella stessa serie: liste lunghe nelle regole spezzate automaticamente, note e ricerca istantanea sulle regole, filtri con intervalli di date e importi, simulazione dei termini sul Resoconto ed export Excel di regole e ritardi.",
      },
    ],
  },
  {
    version: "1.35.0",
    date: "2026-08-12",
    codename: "Una distinta, tante tranche",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Le distinte si agganciano anche a piu' movimenti",
        description:
          "Quando la banca addebita una distinta stipendi in piu' tranche (piu' movimenti lo stesso giorno con lo stesso riferimento), ora si agganciano tutti, uno alla volta: lo Storico estratti mostra la copertura in tempo reale \u2014 \u201c3 movimenti \u00b7 84.199 di 138.383\u201d \u2014 e il badge dei beneficiari compare su ogni tranche. I candidati proposti sono ordinati sull'importo che manca.",
      },
    ],
  },
  {
    version: "1.34.0",
    date: "2026-08-12",
    codename: "Anche i vecchi trovano posto",
    author: "Simone Russo",
    entries: [
      {
        tag: "improvement",
        audience: "direzione",
        title: "Appalto a mano per i beneficiari fuori anagrafica",
        description:
          "Nel dettaglio di una distinta, i beneficiari non riconosciuti (es. ex dipendenti che non si vogliono in anagrafica) hanno una casella per assegnare l'appalto a mano. L'assegnazione si ricorda per nome: le distinte future con lo stesso beneficiario si classificano da sole, e il riepilogo per appalto e il CSV la comprendono. Le distinte senza movimento corrispondente si agganciano a mano scegliendo dai candidati vicini per data (il badge compare anche se la somma non torna al centesimo), e nei Movimenti il filtro \u201cSolo distinte\u201d isola i pagamenti cumulativi con un click.",
      },
    ],
  },
  {
    version: "1.33.0",
    date: "2026-08-12",
    codename: "Nessuno preme piu' niente",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Fatture e banca si sincronizzano da sole a orari fissi",
        description:
          "Il sync delle fatture da Aruba ha ora il suo innesco programmato, come la banca: uno scheduler gratuito chiama il portale al mattino e nel primo pomeriggio e le fatture nuove entrano da sole nell'archivio. Una guardia impedisce le esecuzioni ravvicinate. Il pulsante manuale resta per i giri fuori orario.",
      },
    ],
  },
  {
    version: "1.32.0",
    date: "2026-08-12",
    codename: "La cassa di domani",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Prefatturazione: il pianificato entra nella Previsione",
        description:
          "Nel Resoconto si registrano canoni ricorrenti e fatture pianificate non ancora emesse (controparte, importo, mese di inizio, ricorrenza mensile o una tantum): compaiono nella Previsione come righe dedicate e il saldo mensile le comprende. Quando la fattura vera arriva \u2014 anche dal sync automatico \u2014 la riga pianificata di quel mese si considera coperta da sola: mai doppi conteggi.",
      },
    ],
  },
  {
    version: "1.31.0",
    date: "2026-08-12",
    codename: "Si guarda anche avanti",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Scadenze future e previsione di cassa nel Resoconto",
        description:
          "Nelle tabelle dei ritardi, il filtro \u201cAnche in scadenza entro N giorni\u201d aggiunge ai ritardi le fatture in arrivo (in blu, \u201cfra N gg\u201d): si vede cosa scade dopodomani accanto a cosa e' gia' scaduto. Sotto, la nuova Previsione: incassi attesi, pagamenti attesi e saldo per i prossimi sei mesi, calcolati dalle scadenze delle fatture aperte, con lo scaduto in prima colonna.",
      },
    ],
  },
  {
    version: "1.30.0",
    date: "2026-08-12",
    codename: "Piu' righe, un gesto",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Selezione multipla con azioni in blocco",
        description:
          "Su Movimenti, Fatture e Regole ci sono le caselle di selezione (anche l'intera pagina con un click sull'intestazione). Sui movimenti selezionati si corregge in blocco tipologia, sottocategoria e allocazioni (i campi vuoti non vengono toccati); sulle fatture si classifica in blocco mese di competenza e servizio; le regole selezionate si eliminano insieme. In tutti i casi i valori proposti arrivano dal vocabolario delle regole, a cascata. Nel dettaglio di una distinta, il pulsante Esporta CSV scarica lo spaccato: beneficiari, importi, dipendente riconosciuto e appalto.",
      },
    ],
  },
  {
    version: "1.29.0",
    date: "2026-08-12",
    codename: "Un vocabolario solo",
    author: "Simone Russo",
    entries: [
      {
        tag: "improvement",
        audience: "tutti",
        title: "Le richieste di acquisto parlano la lingua della Finanza",
        description:
          "Nel modulo acquisti, categoria e dettaglio ora propongono le voci del vocabolario delle regole di classificazione (tipologia e sottocategorie apprese): un solo vocabolario in tutto il portale. L'elenco voci precedente resta conservato come riserva.",
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Nel Resoconto si vede come si compone ogni importo",
        description:
          "Nelle tabelle dei ritardi c'e' la colonna Composizione: per ogni fattura si legge il totale documento, la nota di credito collegata (con il numero) e il netto \u2014 cos\u00ec un residuo ridotto da una NC non sembra piu' un errore. Nei filtri, intervalli di date e importi anche sulle fatture; nelle regole, note e fusione automatica dei doppioni.",
      },
    ],
  },
  {
    version: "1.28.0",
    date: "2026-08-12",
    codename: "Filtri su misura",
    author: "Simone Russo",
    entries: [
      {
        tag: "improvement",
        audience: "direzione",
        title: "Range di date e importi, correzione a cascata e scorrimento rapido",
        description:
          "Nei Movimenti e nelle Fatture si filtra per intervallo di date (dal \u2192 al) e di importi (da \u2192 a; un solo estremo vale come maggiore/minore di). La finestra \u201cCorreggi movimento\u201d ora propone menu a discesa a cascata con le voci delle regole apprese, come il modulo delle regole. E il tasto laterale in basso a destra porta in fondo alla pagina con un colpo \u2014 e da la' riporta in cima.",
      },
    ],
  },
  {
    version: "1.27.0",
    date: "2026-08-12",
    codename: "Regole che si tengono in ordine da sole",
    author: "Simone Russo",
    entries: [
      {
        tag: "improvement",
        audience: "direzione",
        title: "Regole: ricerca istantanea e fusione automatica dei doppioni",
        description:
          "Nell'elenco delle regole basta iniziare a scrivere per trovare subito quella giusta (per nome, termine o categoria), con le sezioni che si aprono da sole sul risultato. E se si inserisce una regola identica a una gia' esistente, i termini nuovi si uniscono automaticamente a quella \u2014 con un avviso \u2014 invece di creare un doppione. Gli elenchi lunghi di nominativi vengono spezzati in regole gemelle senza piu' rifiuti al salvataggio.",
      },
    ],
  },
  {
    version: "1.26.0",
    date: "2026-08-11",
    codename: "Regole senza doppioni",
    author: "Simone Russo",
    entries: [
      {
        tag: "improvement",
        audience: "direzione",
        title: "Le regole doppie si unificano con un click",
        description:
          "Nella scheda Regole, il pulsante \u201cUnifica doppie\u201d fonde le regole equivalenti \u2014 stessi esiti e stesso criterio di ricerca \u2014 in una sola con l'unione dei termini, elimina le copie e ripulisce i termini ripetuti dentro le singole regole. Il comportamento di classificazione non cambia: cambia solo l'ordine in casa. Le fatture, intanto, si sincronizzano da Aruba senza piu' caricamenti manuali.",
      },
    ],
  },
  {
    version: "1.25.0",
    date: "2026-08-11",
    codename: "Le fatture arrivano da sole",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Sincronizzazione fatture direttamente da Aruba",
        description:
          "Con il collegamento Premium attivo, il pulsante \u201cSincronizza da Aruba\u201d scarica dalle API le fatture nuove \u2014 emesse e ricevute \u2014 e le importa nell'archivio con la stessa pipeline e la stessa protezione anti-doppioni dei caricamenti manuali. La finestra riparte dall'ultima sincronizzazione (con margine di sicurezza) e si puo' allargare indicando i giorni indietro. I caricamenti manuali di XML restano disponibili, ma non sono piu' necessari per l'ordinaria amministrazione.",
      },
    ],
  },
  {
    version: "1.24.0",
    date: "2026-08-11",
    codename: "I costi trovano il loro appalto",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Le distinte stipendi si leggono per appalto",
        description:
          "Nel dettaglio di un pagamento cumulativo, sotto l'elenco dei beneficiari, compare il riepilogo per appalto: ogni nome viene riconosciuto in anagrafica dipendenti e il suo importo finisce sull'appalto di assegnazione \u2014 con il conteggio dei non riconosciuti in chiaro. Il costo del personale del mese si legge cos\u00ec gi\u00e0 allocato.",
      },
      {
        tag: "feature",
        audience: "direzione",
        title: "Filtri su tutte le voci dei movimenti e nuovi resoconti",
        description:
          "Nei Movimenti si filtra anche per sottocategoria e per allocazione primaria e secondaria (con la voce \u201c(vuota)\u201d per stanare il non classificato) e ogni colonna della tabella ha il suo imbuto stile Excel, con spunte sui valori e ricerca; il totale in alto segue i filtri. Nell'Overview due nuove viste: \u201cPer regole\u201d (tipologia e sottocategoria per mese o anno) e \u201cPer appalto\u201d (le allocazioni per mese o anno).",
      },
    ],
  },
  {
    version: "1.23.0",
    date: "2026-08-11",
    codename: "Dentro i pagamenti cumulativi",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Le distinte di pagamento si aprono e mostrano i beneficiari",
        description:
          "I pagamenti cumulativi (distinta stipendi, ritiro effetti RiBa) non sono piu' scatole chiuse: caricando il report \u201cEsiti pagamenti\u201d dell'home banking, il portale archivia ogni disposizione e la aggancia da sola al movimento bancario corrispondente \u2014 stessa somma, data vicina. Sul movimento compare l'icona con il numero dei beneficiari: un clic apre l'elenco completo con gli importi. I file gia' caricati non si duplicano.",
      },
    ],
  },
  {
    version: "1.22.0",
    date: "2026-08-10",
    codename: "Mese e servizio anche sulle attive",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Le fatture attive hanno mese di competenza e servizio",
        description:
          "Come nel prospetto della direzione, anche l'archivio delle fatture emesse mostra il mese di riferimento e il servizio (appalto) di ogni fattura: colonne filtrabili, modifica col doppio click sulla cella o dal dettaglio, ed export CSV completo. Il mese di competenza \u2014 in entrambe le direzioni \u2014 ora si legge anche dalla causale della fattura (\u201ccompetenze luglio\u201d), prima della regola del giorno 15. Sul Resoconto c'e' la nuova riga con il totale delle attive (incassate, da incassare, di cui in ritardo) e i residui a confronto.",
      },
    ],
  },
  {
    version: "1.21.0",
    date: "2026-08-10",
    codename: "Menu a cascata",
    author: "Simone Russo",
    entries: [
      {
        tag: "improvement",
        audience: "direzione",
        title: "Le regole si compilano scegliendo da menu a discesa",
        description:
          "Tipologia, sottocategoria e allocazioni nel modulo delle regole sono ora veri menu a discesa: si aprono con un click e propongono solo le voci gia' usate nelle regole apprese, in ordine alfabetico e a cascata (scelta la tipologia, le sottocategorie si restringono a quelle coerenti). La voce “Nuova voce…” apre il campo libero per aggiungerne una. Sullo specchietto del Resoconto compare inoltre il sottotitolo “Controllo aggiornamento Aruba”.",
      },
    ],
  },
  {
    version: "1.19.0",
    date: "2026-08-07",
    codename: "Salari sull'appalto giusto",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "I salari finiscono sull'appalto del dipendente",
        description:
          "In anagrafica dipendenti c'è il campo Appalto: quando il riconoscimento automatico classifica un salario, assegna anche l'allocazione — secondaria = appalto del dipendente, primaria Appalto o Costi generali (per gli uffici) — senza mai sovrascrivere scelte già fatte. L'export CSV dei movimenti riporta ora anche sottocategoria, allocazioni e conto.",
      },
    ],
  },
  {
    version: "1.18.0",
    date: "2026-08-07",
    codename: "Un archivio, più conti",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Ogni movimento sa a quale conto appartiene",
        description:
          "Nell'archivio convivono più conti correnti: ora i movimenti del collegamento bancario sono etichettati automaticamente, i lotti caricati a mano si assegnano con un click dallo Storico estratti, e nei Movimenti c'è il filtro per conto — così il totale filtrato si confronta con il saldo del conto giusto.",
      },
    ],
  },
  {
    version: "1.17.0",
    date: "2026-08-07",
    codename: "Regole più potenti",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Riconoscimento automatico degli stipendi",
        description:
          "I bonifici in uscita verso i dipendenti vengono classificati da soli come Pagamento Salario, con il nome corretto dall'anagrafica — anche quando la banca lo riporta troncato o invertito. Un pulsante applica la regola a tutto l'archivio.",
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Regole raggruppate e ricerca multipla",
        description:
          "L'elenco delle regole è raggruppato per tipologia e si apre al tocco. La ricerca dei movimenti e le regole accettano più termini separati da virgola, e sopra l'elenco compare il totale di ciò che è filtrato, con entrate e uscite separate. Le voci scritte a mano nelle regole restano tra i suggerimenti.",
      },
    ],
  },
  {
    version: "1.15.0",
    date: "2026-08-06",
    codename: "Classificazione estesa",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Sottocategoria e allocazioni sui movimenti",
        description:
          "Ogni movimento può avere una sottocategoria (es. Pernottamento, Pasto, Trasporto) e due allocazioni: primaria (Costi generali / Appalto) e secondaria (per ufficio o commessa). Si impostano dalle regole o correggendo il singolo movimento; scrivendo un valore nuovo, la voce nasce senza configurazioni.",
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Il dovuto delle fatture passive è il netto a pagare",
        description:
          "Quando una fattura ricevuta dichiara un netto a pagare diverso dal totale (ritenute, bolli), l'importo in evidenza è quello da pagare davvero, con il totale documento riportato sotto. Scadenze e ritardi seguono lo stesso criterio.",
      },
    ],
  },
  {
    version: "1.13.5",
    date: "2026-08-05",
    codename: "Resoconto su misura",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Viste salvate nel Resoconto",
        description:
          "La configurazione dei filtri (clienti, fornitori, estratto conto) si salva con un nome e si richiama con un click. Aggiunte l'opzione «Nessuno» per escludere un lato del confronto, il filtro diretto sull'estratto conto e il sollecito direttamente dagli specchietti dei ritardi.",
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Storni riconosciuti e ritardo in colonna",
        description:
          "Le note di credito di storno senza riferimento si agganciano da sole alla fattura di pari importo della stessa controparte. Negli elenchi delle fatture c'è la colonna «Ritardo [gg]», filtrabile come le altre.",
      },
      {
        tag: "improvement",
        audience: "gestione",
        title: "Anomalie scartabili e richieste con nome",
        description:
          "Le anomalie delle timbrature — in particolare le informative — si possono scartare dopo la verifica, e restano tracciate. Nella coda delle richieste compare nome e cognome accanto al codice.",
      },
      {
        tag: "fix",
        audience: "tutti",
        title: "Orari sempre in ora italiana",
        description:
          "Tutti gli orari mostrati dal portale sono nel fuso italiano, qualunque sia l'impostazione del telefono: l'ora delle timbrature coincide ora in ogni schermata.",
      },
    ],
  },
  {
    version: "1.9.0",
    date: "2026-08-05",
    codename: "Resoconto e regole di pagamento",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Resoconto per controparte",
        description:
          "Nuova scheda in Finanza che confronta l'estratto conto con il netto delle fatture (incassato attive meno pagato passive) per una o più controparti, con esito verde quando i conti tornano. Filtri per cliente, fornitore ed estratto conto, opzione «Nessuno» per escludere un lato del confronto e ritardi in evidenza nelle due direzioni, con fasce di anzianità.",
      },
      {
        tag: "feature",
        audience: "direzione",
        title: "Termini di pagamento con regole per oggetto",
        description:
          "I giorni di pagamento possono ora dipendere dall'oggetto della fattura: ad esempio, per lo stesso fornitore, le fatture di locazione a vista e tutte le altre coi termini ordinari. Le regole si impostano dal pannello Termini con parole chiave.",
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Storni riconosciuti automaticamente",
        description:
          "Una nota di credito che non dichiara la fattura rettificata viene ora agganciata da sola quando l'importo corrisponde esattamente a una sola fattura della stessa controparte: la fattura stornata esce dai ritardi senza interventi manuali.",
      },
      {
        tag: "improvement",
        audience: "direzione",
        title: "Fatture più rapide e filtri con ricerca",
        description:
          "L'apertura della pagina Fatture è molto più veloce e tutti i menu a tendina dei filtri hanno un campo di ricerca con completamento. La ricerca dei movimenti mostra il motivo per cui una riga corrisponde, anche quando il testo è nella descrizione.",
      },
      {
        tag: "improvement",
        audience: "gestione",
        title: "Assenze visibili nel resoconto del giorno",
        description:
          "Il resoconto giornaliero delle timbrature segnala con un'etichetta chi è in malattia o in ferie: l'assenza spiegata non compare più come «nessuna timbratura».",
      },
      {
        tag: "improvement",
        audience: "gestione",
        title: "Rendiconto per giorno singolo e filtro sede",
        description:
          "Il rendiconto può essere consultato anche per un giorno preciso, e la vista di sede permette a chi supervisiona più sedi di filtrarle una alla volta.",
      },
    ],
  },
  {
    version: "1.8.0",
    date: "2026-07-28",
    codename: "Scadenzario e riconciliazione",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Fatture emesse e ricevute con scadenzario",
        description:
          "La sezione Finanza gestisce ora le fatture elettroniche: caricando l'archivio XML esportato dal servizio di fatturazione, il portale distingue automaticamente le fatture emesse dalle ricevute, legge le scadenze di pagamento indicate in fattura e presenta crediti e debiti — aperti, in ritardo e saldati — riepilogati per cliente e per fornitore.",
      },
      {
        tag: "feature",
        audience: "direzione",
        title: "Riconciliazione con il conto corrente",
        description:
          "Incassi e pagamenti del conto vengono abbinati alle fatture: in automatico quando la causale cita il numero o l'importo corrisponde, con l'imputazione a scalare per acconti e saldi cumulativi, oppure manualmente per i casi particolari. Ogni abbinamento resta tracciato e può essere rimosso.",
      },
      {
        tag: "feature",
        audience: "direzione",
        title: "Regole di classificazione personalizzate",
        description:
          "Le correzioni apportate ai movimenti bancari — tipologia e controparte — possono essere salvate come regole permanenti: si applicano automaticamente agli estratti conto futuri e, su richiesta, all'archivio esistente. L'overview delle spese è ora filtrabile per tipologia e per anno.",
      },
      {
        tag: "feature",
        title: "Annulla ultima timbratura",
        description:
          "In caso di tocco sbagliato, entro 5 minuti è possibile annullare la propria ultima timbratura: i pulsanti corretti tornano subito disponibili.",
      },
      {
        tag: "feature",
        audience: "gestione",
        title: "Resoconto giornaliero delle timbrature",
        description:
          "In Gestione timbrature si selezionano sede e giorno per vedere tutti i dipendenti con le rispettive timbrature — con evidenza di chi non ha registrato nulla — e correggere direttamente: si elimina l'evento errato e si inseriscono quelli mancanti.",
      },
      {
        tag: "improvement",
        audience: "gestione",
        title: "Dashboard più rapida",
        description:
          "Toccando una sede nella sintesi, la dashboard si filtra e si posiziona direttamente sul riepilogo di quella sede.",
      },
      {
        tag: "fix",
        title: "Traduzioni corrette su Chrome",
        description:
          "Risolte le etichette errate mostrate da alcuni telefoni, dovute alla traduzione automatica di Chrome: la lingua della pagina è ora dichiarata correttamente. Se il problema persiste su un dispositivo, impostare una volta «Non tradurre mai questo sito».",
      },
    ],
  },
  {
    version: "1.7.0",
    date: "2026-07-22",
    codename: "Finanza",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        audience: "direzione",
        title: "Finanza — estratto conto per la direzione",
        description:
          "Nuova sezione riservata alla direzione: import dell'estratto conto bancario da Excel con classificazione automatica dei movimenti (tipologia, cliente, riferimenti fattura), overview degli incassi per cliente e mese, pagina anomalie per sanare a mano i casi dubbi. I ricaricamenti scartano automaticamente i movimenti già importati.",
      },
    ],
  },
  {
    version: "1.6.0",
    date: "2026-07-17",
    codename: "English / Italiano",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        title: "Portale bilingue inglese/italiano",
        description:
          "Tutta l'interfaccia è disponibile in inglese e in italiano: si cambia lingua con le bandierine in alto a destra e la scelta viene ricordata sul dispositivo. Lingua predefinita: inglese.",
      },
    ],
  },
  {
    version: "1.5.0",
    date: "2026-07-16",
    codename: "Procurement e buste paga",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        title: "Procurement — richieste di acquisto",
        description:
          "Le risorse delle sedi storiche inviano richieste di acquisto con voce e dettaglio; l'approvazione è riservata alla direzione, con coda dedicata ed esportazione Excel.",
      },
      {
        tag: "feature",
        title: "Buste paga automatiche",
        description:
          "Caricamento di tutti i cedolini in un colpo solo: l'abbinamento al dipendente avviene dal codice fiscale nel nome del file, con anteprima. Ognuno riceve il documento e una notifica.",
      },
      {
        tag: "feature",
        title: "Notifiche push sul telefono",
        description:
          "Le comunicazioni e i nuovi documenti personali arrivano come notifica sul telefono, anche ad app chiusa. Attivazione con un tocco dalla pagina Comunicazioni.",
      },
      {
        tag: "feature",
        title: "Rendiconto per settimana",
        description:
          "Il rendiconto è ora filtrabile anche per settimana fiscale dell'anno o per settimana del mese (lun-dom), oltre che per mese.",
      },
      {
        tag: "improvement",
        title: "Voci di spesa dettagliate e residui a colpo d'occhio",
        description:
          "Rimborsi e acquisti usano voci macro con sotto-dettaglio gestibili dall'azienda; gli approvatori vedono ferie e permessi residui accanto a ogni richiesta.",
      },
      {
        tag: "improvement",
        title: "Resta connesso",
        description:
          "L'accesso resta attivo alla chiusura dell'app: niente più login a ogni apertura (fino a 30 giorni o al logout).",
      },
      {
        tag: "security",
        title: "PIN protetti",
        description:
          "I PIN non sono più leggibili da chi accede agli archivi: vengono conservati in forma cifrata, con blocco automatico dopo troppi tentativi errati.",
      },
    ],
  },
  {
    version: "1.4.0",
    date: "2026-07-15",
    codename: "Documenti e Comunicazioni",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        title: "Documenti dipendente",
        description:
          "Contratti, buste paga, DPI, certificati corsi e altri documenti, personali o generali per sede. Ogni dipendente ritrova i propri direttamente nel portale.",
      },
      {
        tag: "feature",
        title: "Comunicazioni interne",
        description:
          "Bacheca per riunioni e avvisi, per tutte le sedi o una specifica, con allegato e presa visione: il dipendente conferma la lettura e chi pubblica vede chi ha letto.",
      },
      {
        tag: "feature",
        title: "Avvisi in tempo reale",
        description:
          "Un promemoria compare quando ci sono comunicazioni da leggere o nuove novità dell'applicazione.",
      },
      {
        tag: "improvement",
        title: "Etichetta straordinario",
        description:
          'Nella dashboard la voce "Oltre 8 ore" è ora "In straordinario", più coerente con il conteggio a ore settimanali.',
      },
    ],
  },
  {
    version: "1.3.0",
    date: "2026-07-15",
    codename: "Rimborsi e nuove sedi",
    author: "Simone Russo",
    entries: [
      {
        tag: "feature",
        title: "Rimborsi spese con giustificativo",
        description:
          "Nuovo tipo di richiesta per i rimborsi: alleghi la foto o il PDF dello scontrino/fattura e l'approvatore vede importo, tipologia e documento direttamente nella coda di approvazione.",
      },
      {
        tag: "feature",
        title: "Richieste decise sempre consultabili",
        description:
          "Nuova vista delle richieste approvate e rifiutate, con il giustificativo sempre a portata di clic e filtri per stato, sede, periodo e dipendente. Visibile anche all'operatore.",
      },
      {
        tag: "feature",
        title: "Supporto a più sedi",
        description:
          "Il portale gestisce ora un numero qualsiasi di sedi che timbrano: presenze, correzioni e filtri si adattano automaticamente alle sedi caricate.",
      },
      {
        tag: "feature",
        title: "Import massivo dei dipendenti",
        description:
          "Caricamento in blocco dell'anagrafica da Excel/CSV con anteprima di controllo prima della scrittura, direttamente da Amministrazione.",
      },
      {
        tag: "improvement",
        title: "Supervisione per sede e nuovo Inquadramento",
        description:
          "Ogni supervisore vede e autorizza le richieste di propria competenza; aggiunto il campo Inquadramento nell'anagrafica dipendente.",
      },
    ],
  },
  {
    version: "1.2.0",
    date: "2026-07-13",
    codename: "Rendiconto",
    entries: [
      {
        tag: "feature",
        title: "Rendiconto mensile",
        description:
          "Riepilogo ore per dipendente: ore lavorate, straordinari (calcolati dalle timbrature e autorizzati dalle richieste), permessi, ferie e malattie, con filtri per mese, sede e dipendente.",
      },
    ],
  },
  {
    version: "1.1.0",
    date: "2026-07-13",
    codename: "Richieste e Supervisione",
    entries: [
      {
        tag: "feature",
        title: "Modulo Richieste",
        description:
          "Invio di ferie, permessi, straordinari, smart working, malattia e reperibilità, con flusso di approvazione e comunicazioni.",
      },
      {
        tag: "feature",
        title: "Approvazioni",
        description:
          "Coda di approvazione per gli autorizzatori: approva o respingi (con motivazione) le richieste inviate.",
      },
      {
        tag: "feature",
        title: "Gestione timbrature (operatore)",
        description:
          "Inserimento manuale di timbrature e turni interi, con filtro per sede. Le manuali sono tracciate per la supervisione.",
      },
      {
        tag: "feature",
        title: "Rilevazione anomalie",
        description:
          "Segnalazione automatica delle giornate con turno o pausa non chiusi, con correzione rapida.",
      },
      {
        tag: "feature",
        title: "Supervisione",
        description:
          "Report delle richieste approvate (filtri per sede, periodo e dipendente) e vista delle timbrature manuali.",
      },
      {
        tag: "improvement",
        title: "Visibilità e ruoli",
        description:
          "Nuovi attributi dipendente (visibilità, autorizzazione, operatore, ore settimanali) per un controllo più fine.",
      },
      {
        tag: "fix",
        title: "Integrazione più robusta",
        description:
          "Ritentativi automatici sugli errori temporanei del connettore, per evitare schermate vuote.",
      },
    ],
  },
  {
    version: "1.0.0",
    date: "2026-07-03",
    codename: "Messa in esercizio",
    entries: [
      {
        tag: "feature",
        title: "Nuovo modulo Presenze",
        description:
          "Timbrature con macchina a stati, timeline giornaliera e chiusura automatica della giornata.",
      },
      {
        tag: "feature",
        title: "Dashboard Responsabili",
        description: "Vista live in sola lettura di tutte le sedi con KPI e dettaglio dipendente.",
      },
      {
        tag: "feature",
        title: "Login con Codice e PIN",
        description:
          "Autenticazione unificata per Dipendenti, Responsabili e Amministratori di sistema.",
      },
      {
        tag: "feature",
        title: "Integrazione Microsoft SharePoint",
        description: "Dati letti e scritti direttamente sulle liste Dipendenti e Timbrature.",
      },
      {
        tag: "feature",
        title: "Dashboard live Fiano Romano e San Giuliano",
        description: "Monitoraggio in tempo reale delle sedi operative DR Logistica.",
      },
    ],
  },
] as const;

export const TAG_LABEL: Record<ReleaseTag, string> = {
  feature: "Nuova funzionalità",
  improvement: "Miglioramento",
  fix: "Correzione",
  security: "Sicurezza",
};
