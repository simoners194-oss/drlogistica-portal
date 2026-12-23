// DR Portal — Contenuto del Manuale interno (modulo /manuale).
//
// Ogni voce risponde a UN dubbio concreto: chi cerca trova "cosa deve fare",
// non la teoria. Il testo è volutamente discorsivo, in italiano, scritto come
// lo spiegheresti a voce a un collega. Le `chiavi` sono parole in più che
// aiutano la ricerca (sinonimi, il messaggio d'errore esatto, il gergo).
//
// Per aggiungere una voce basta una entry qui: la pagina si aggiorna da sola.

export interface VoceManuale {
  id: string;
  sezione: string;
  titolo: string;
  /** Paragrafi separati da riga vuota. */
  testo: string;
  chiavi?: string;
}

export const SEZIONI_MANUALE = [
  "In generale",
  "Presenze e timbrature",
  "Richieste",
  "Movimenti",
  "Regole",
  "Anomalie",
  "Resoconto e incassi",
  "Fatture",
  "Pivot",
  "Flussi di cassa",
  "Fornitori",
  "Costi appalti",
  "Utenze telefoniche",
  "Stipendi",
  "Fiscale",
  "Storico estratti",
  "Amministrazione",
] as const;

export const MANUALE: readonly VoceManuale[] = [
  // --- In generale -----------------------------------------------------------
  {
    id: "gen-vista-direzione",
    sezione: "In generale",
    titolo: "Chi vede i moduli della direzione",
    testo: `I moduli riservati (Finanze con Stipendi e Fiscale, Mezzi, Manuale, Novità riservate) li vedono l'amministratore di sistema (ADM001) e la "vista direzione": Francesco Romano (DR005), ADM002, Diego Gabelli (DR007), Monica Notaro (DR008, dalla 1.91.1), Lucrezia Pratesi (DR000) e Sabrina Guidarelli (DR002). È solo una vista: ferie, permessi, acquisti e supervisione restano governati dalle abilitazioni Autorizza e preposto di sede in anagrafica, e la tab Amministrazione resta di ADM001.

L'elenco sta nel codice (richieste-logic, CODICI_VISTA_DIREZIONE): per aggiungere o togliere qualcuno serve una modifica del portale, non basta l'anagrafica. Chi entra lo fa con la propria utenza di sempre, codice e PIN.`,
    chiavi:
      "vista direzione chi vede finanze mezzi manuale abilitazioni gabelli notaro pratesi guidarelli adm002 dr005 accessi",
  },
  {
    id: "gen-cambia-pin",
    sezione: "In generale",
    titolo: "Ho dimenticato il PIN (o voglio cambiarlo)",
    testo: `Dalla pagina di accesso tocca "PIN dimenticato? Cambialo con l'email". Scrivi il tuo codice dipendente (es. DR034): arriva un codice di verifica di 6 cifre all'email che l'ufficio ha registrato per te. Inserisci le 6 cifre e il PIN nuovo (4-8 cifre, due volte) e da quel momento entri col PIN nuovo.

Il codice vale 15 minuti e funziona una volta sola; se sbagli troppe volte o scade, ne chiedi un altro. Se il portale dice che non c'è un'email registrata, chiedi in ufficio di aggiungerla alla tua scheda: senza email il cambio da soli non può partire e il PIN te lo reimposta l'ufficio.

Per l'ufficio: l'email si registra nella colonna Email dell'anagrafica Dipendenti (anche via import massivo); le email partono dalla casella della segreteria tramite la coda già usata per le comunicazioni.`,
    chiavi:
      "pin dimenticato cambia pin email codice verifica otp reset password accesso non ricordo",
  },
  {
    id: "gen-ricarica",
    sezione: "In generale",
    titolo: "La pagina sembra vecchia o si comporta in modo strano",
    testo: `Dopo un aggiornamento del portale il browser a volte tiene in memoria la versione precedente, e i sintomi sono i più vari: bottoni che non rispondono, colonne fuori posto, un dato appena corretto che sembra ancora sbagliato.

Dalla versione 1.75.2 ogni pagina controlla da sola la versione (ogni 4 minuti e quando torna in primo piano) e si ricarica quando è rimasta indietro: il problema della "timbratrice muta dopo l'aggiornamento" è chiuso lì. Se una pagina ti sembra comunque strana, la ricarica forzata resta la prima mossa: Ctrl+F5 sul computer, trascina la pagina verso il basso sul telefono.`,
    chiavi:
      "ctrl f5 refresh cache aggiorna non funziona bottone bloccato client stale timbratrice muta versione vecchia",
  },
  {
    id: "gen-versione",
    sezione: "In generale",
    titolo: "Capire che versione stai usando",
    testo: `Nel menù laterale, in basso sopra "Connesso a Microsoft 365", c'è scritta la versione (per esempio DR Portal v1.75.0). Se un collega vede una cosa diversa da te, confrontate le versioni: chi ha il numero più vecchio deve solo ricaricare la pagina.

La pagina Novità elenca cosa è cambiato versione per versione: se una schermata ti sembra diversa da ieri, quasi sempre lì c'è la spiegazione.`,
    chiavi: "versione numero release novità changelog aggiornamento",
  },
  {
    id: "gen-lingua",
    sezione: "In generale",
    titolo: "È tutto in inglese",
    testo: `Le bandierine della lingua stanno in alto a destra, vicino a comandi che si usano spesso: capita di toccarle per sbaglio. Non si è rotto niente — clicca la bandiera italiana e torna tutto come prima.`,
    chiavi: "english inglese bandiera lingua traduzione",
  },
  {
    id: "gen-segnalare",
    sezione: "In generale",
    titolo: "Segnalare un problema in modo utile",
    testo: `Una buona segnalazione fa risparmiare ore: scrivi cosa stavi facendo, cosa ti aspettavi di vedere, cosa è successo invece, e allega uno screenshot. Un esempio preciso ("la fattura 220/26 di iMile mi risulta aperta ma su Aruba è pagata") vale più di dieci frasi generiche ("le fatture non tornano").

Prima di segnalare, prova la ricarica forzata (Ctrl+F5): tanti "errori" sono solo la pagina rimasta alla versione precedente.`,
    chiavi: "bug errore sbagliato non torna assistenza aiuto screenshot",
  },

  {
    id: "gen-stampa-export",
    sezione: "In generale",
    titolo: "Stampare o esportare un riepilogo delle ore",
    testo: `Dalla 1.83.0 ogni pagina con un riepilogo delle ore ha gli stessi due tasti: "Esporta CSV" e "Stampa". Li trovi in Le mie ore (il mese del dipendente), La mia sede (Turni del giorno e Ore), Gestione timbrature → Turni del giorno e Rendiconto. Il solo tasto Stampa c'è anche nella Dashboard presenze (accanto ad Aggiorna) e in Supervisione, nelle schede Richieste decise e Rimborsi, che il CSV lo avevano già (dalla 1.83.1).

"Esporta CSV" scarica un file che si apre in Excel con i dati che vedi filtrati in quel momento (giorno, dipendente, ore, timbrature, anomalie…). "Stampa" apre la stampa del browser con la sola pagina dei dati: menù, filtri e bottoni restano fuori, in testa ci sono titolo, sottotitolo e data/ora. Dal telefono la stampa si può salvare come PDF scegliendo "Salva come PDF" come stampante.

Consiglio: prima imposta i filtri (sede, periodo, dipendente), poi esporta o stampa — quello che esce è esattamente quello che vedi.`,
    chiavi:
      "stampa stampare esporta export csv excel pdf riepilogo ore le mie ore sede turni rendiconto",
  },

  // --- Presenze ---------------------------------------------------------------
  {
    id: "pre-riepilogo-presenze",
    sezione: "Presenze e timbrature",
    titolo: "Il riepilogo presenze a matrice (foglio dell'appalto)",
    testo: `Nel Rendiconto, dalla 1.88.0, c'è la scheda "Riepilogo presenze": il foglio presenze che l'ufficio compilava a mano per gli appalti, fatto dal portale. Un giorno per colonna, i dipendenti raggruppati per sede con il numero progressivo; per ognuno la riga Tot (le ore del giorno, attribuite al giorno dell'entrata anche per i notturni) e, se ne ha, la riga Not (le ore cadute nella fascia notturna 22–06); poi la colonna TOT e per ogni sede la riga "TOTALE ORE GIORNALIERE". Quando non si è lavorato compare il codice: FE ferie approvate, ML malattia, PC permesso (se ci sono anche ore lavorate il numero è sottolineato e il permesso sta nel suggerimento), NC turno non chiuso (da sanare in Gestione timbrature), SAB/DOM nei weekend vuoti.

I gruppi seguono la colonna Reparto dell'anagrafica Dipendenti (dalla 1.89.0): dentro una sede si possono distinguere sotto-sedi o reparti, e il gruppo prende il nome "appalto + reparto" come nei fogli dell'ufficio. Per Zingali: Zingali Pavia (Gaggianesi), Zingali Torino (Di Muro, Benanti), Zingali Cerro - Ufficio (Ausilio, Spediacci), Zingali Cerro - Magazzino (tutti gli altri). La Sede resta una sola ("Zingali") e continua a governare preposti e supervisione; il Reparto si assegna da Amministrazione → Appalti dipendenti incollando tre colonne (Nome Cognome, Appalto, Reparto; "-" svuota il reparto), con l'Anteprima prima di scrivere.

Usa gli stessi filtri del Rendiconto: mese intero, settimana fiscale o del mese, giorno singolo; appalto (scegliendo "Zingali" compaiono tutte le sue sedi con le suddivisioni); dipendente. La tendina Sede non c'è più dalla 1.89.3: era quasi un doppione di Appalto, che in più distingue HUB e Distribuzione a Fiano e gli uffici; la Sede resta in anagrafica per preposti, supervisione e timbratrice. "Esporta CSV" e "Stampa" danno la stessa griglia. L'arrotondamento ai 15 minuti (al più vicino, giorno per giorno) è acceso di default, come nei fogli dell'ufficio; togliendo la spunta vedi i minuti esatti. Il Rendiconto classico resta com'era, con le ore esatte.`,
    chiavi:
      "riepilogo presenze foglio appalto matrice giorni colonne tot not notturno 22 06 fe ml pc nc sab dom arrotondamento quarti d'ora 15 minuti monica zingali",
  },
  {
    id: "pre-timbrare",
    sezione: "Presenze e timbrature",
    titolo: "Timbrare: i quattro tasti",
    testo: `Entrata quando inizi, Inizio pausa quando stacchi, Fine pausa quando riprendi, Uscita quando finisci. Puoi fare più pause nello stesso giorno e anche due turni (esci e rientri: il portale ti fa timbrare una nuova entrata).

Un tocco basta. Dalla 1.82.0 la pagina risponde subito: il tasto mostra "Registrazione…", il telefono vibra, l'ultima timbratura e la timeline si aggiornano al momento; la conferma del server arriva un attimo dopo con l'orario ufficiale. Se premi di nuovo mentre gira, il secondo tocco viene ignorato, non registrato due volte. Prima della 1.82.0 il tasto restava uguale per qualche secondo e sembrava non aver preso: era quello a far premere "due o tre volte".

I tasti in basso ("Accesso rapido") portano a Le mie ore, Richieste, Manuale e Cambia PIN.

Alla prima apertura (dalla 1.82.1) la pagina mostra subito l'ultimo stato salvato sul telefono, così i tasti sono pronti mentre il server manda solo le tue timbrature: se nel frattempo un preposto ha corretto la tua giornata, la pagina si allinea da sola appena arriva la risposta. Una timbratura appena fatta non viene mai cancellata da una rilettura: se ti sembra sparita, ricarica la pagina dopo un minuto prima di ripeterla.

Il turno di notte funziona: se entri alle 22 ed esci alle 2 la giornata resta unita e le ore sono contate giuste.

Quando il portale viene aggiornato, una pagina rimasta aperta da prima non può più parlare col server. Dalla 1.89.4 la pagina Presenze se ne accorge da sola: controlla la versione ogni minuto e ogni volta che torna in primo piano, e si ricarica prima del prossimo tocco. Se premi un tasto proprio in quel momento, la timbratura non va persa: resta in coda con l'ora vera della pressione, la pagina si ricarica e la coda parte subito (nel registro compare la nota "Recuperata offline"). Prima della 1.89.4 poteva succedere il contrario: la timbratura sembrava registrata e non arrivava mai (1° ottobre a Zingali). Se una pagina ti sembra "muta", chiudila e riaprila.`,
    chiavi:
      "entrata uscita pausa timbratura turno notturno spezzato aggiornamento pagina vecchia si ricarica da sola coda recuperata offline",
  },
  {
    id: "pre-annulla",
    sezione: "Presenze e timbrature",
    titolo: "Ho sbagliato tasto",
    testo: `Sotto i tasti c'è "Annulla ultima timbratura": la toglie e ti riporta com'eri. Se te ne accorgi dopo ore, non timbrare a caso per compensare: chiedi la correzione della giornata al preposto o all'ufficio, che possono riscriverla con gli orari veri.`,
    chiavi: "annullare sbagliato errore timbratura cancellare",
  },
  {
    id: "pre-devi-entrata",
    sezione: "Presenze e timbrature",
    titolo: '"Devi prima registrare l\'entrata"',
    testo: `Il portale te lo dice quando per lui non sei in servizio. Le cause tipiche sono due: hai dimenticato l'entrata, oppure ieri è rimasto un turno aperto (entrata senza uscita) e dopo 24 ore il portale è ripartito da zero.

In entrambi i casi: timbra l'entrata adesso e segnala la giornata da sistemare al preposto. Caso inverso: se ieri hai dimenticato l'USCITA e oggi l'Entrata risulta bloccata, timbra prima l'Uscita (chiude il turno di ieri) e poi l'Entrata — la giornata di ieri la sistema il preposto con la correzione.`,
    chiavi: "devi prima registrare entrata errore uscita rifiutata non timbra",
  },
  {
    id: "pre-offline",
    sezione: "Presenze e timbrature",
    titolo: "Timbrare senza campo",
    testo: `Se il telefono è senza rete, la timbratura si mette in coda e parte da sola appena la rete torna, con l'orario giusto. Premere il tasto dieci volte non serve: ne basta una.`,
    chiavi: "offline rete internet coda timbratura non parte",
  },
  {
    id: "pre-correzioni",
    sezione: "Presenze e timbrature",
    titolo: "Correggere una giornata (per preposti e operatori)",
    testo: `Le giornate non si aggiustano cancellando timbrature a mano: si usano le correzioni, che riscrivono la giornata intera con gli orari indicati. Così resta traccia di tutto e le ore del Rendiconto tornano da sole.

La giornata è quella del TURNO: per un turno notturno (entrata 14:30, uscita 03:30) si lavora sulla card del giorno dell'entrata, e l'uscita delle 03:30 compare lì come ultimo passo — il portale la salva da solo sul giorno dopo. Basta scrivere gli orari in sequenza: quando un orario "torna indietro" rispetto al precedente, vuol dire che è scattata la mezzanotte.

Dalla versione 1.75.5 vale anche per l'inserimento SINGOLO e per "Aggiungi timbratura mancante": se sulla card del turno scrivi l'ora della notte (es. uscita 02:45), il portale la registra da solo sul giorno dopo e l'avviso verde ti dice su che giorno è finita. Lo fa solo quando l'ora scritta verrebbe prima dell'ultimo passo del turno ancora aperto: se metti già la data del giorno dopo a mano, non cambia nulla.

Prima di inserire, guarda la card: se il dipendente ha timbrato da solo, gli eventi ci sono già e vanno solo sistemati (togliere quello sbagliato, aggiungere quello mancante), non reinseriti da capo — altrimenti nascono doppioni. Fino alla 1.77 una timbratura tra mezzanotte e le 2 finiva sulla card del giorno prima: dalla 1.78.0 sta sul giorno giusto.

Turni spezzati in più pezzi (es. 9-12:30, 14-15:30, 17:30-20:30): nel Turno intero c'è "Aggiungi una pausa" — una riga di pausa per ogni stacco, quante ne servono (dalla 1.78.0). Nella correzione chiesta dal dipendente basta elencare tutti i passi in fila: entrata 09:00, inizio-pausa 12:30, fine-pausa 14:00, inizio-pausa 15:30, fine-pausa 17:30, uscita 20:30.

Regola d'oro: mai cancellare, sempre correggere. Il cestino di SharePoint tiene 93 giorni ed è già servito una volta a recuperare timbrature sparite — meglio non doverci tornare.`,
    chiavi:
      "correzione giornata preposto operatore riscrivere manuale gestione timbrature cancellare",
  },
  {
    id: "pre-anomalie-turni",
    sezione: "Presenze e timbrature",
    titolo: "Le anomalie dei turni (turno o pausa non chiusi)",
    testo: `Il tab Anomalie di Gestione timbrature elenca le giornate passate con un turno o una pausa rimasti aperti: finché non vengono chiusi, le ore di quella giornata non si conteggiano. Il giorno corrente è escluso (il turno può essere ancora in corso); i turni rimasti aperti IERI hanno il loro riquadro in cima alla pagina.

La lista copre gli ultimi 60 giorni: un'anomalia resta lì finché non la si chiude. Un turno o una pausa non chiusi NON si possono scartare (il bottone dice "solo da correggere"): scartarli nasconderebbe un turno incongruente e le ore resterebbero fuori dal conteggio per sempre. Si chiudono in due soli modi: con Correggi inserendo l'orario mancante, oppure — se il turno non c'è mai stato (entrata timbrata per sbaglio) — eliminando l'entrata spuria dai Turni del giorno. Il tasto Scarta resta solo per le informative ("giornata lunga senza stacco"), che non sono errori: scattano quando un tratto di lavoro senza pausa né uscita supera le 7 ore (dalla 1.80.3; prima erano 6, e a Cerro, dove la pausa cade dopo la sesta ora, uscivano ogni giorno). Non lasciarle invecchiare: dopo i 60 giorni spariscono dalla lista ma il buco nelle ore resta — a quel punto si sistema da Turni del giorno scegliendo la data a mano.`,
    chiavi: "anomalie turno non chiuso pausa aperta 60 giorni correggi scarta ore mancanti",
  },

  {
    id: "pre-dispositivo",
    sezione: "Presenze e timbrature",
    titolo: "Da quale dispositivo è partita una timbratura",
    testo: `Dalla versione 1.75.3 ogni timbratura registra anche l'indirizzo IP e il tipo di apparecchio (per esempio "Android · Chrome"). In Gestione timbrature basta fermarsi col mouse su una timbratura per vederli, insieme all'origine Web o Manuale.

Serve per la diagnostica: se qualcuno dice "non mi ha preso la timbratura", si vede subito da dove timbrava e con cosa. Le timbrature più vecchie non hanno il dato — c'è solo da quando la funzione esiste. La posizione GPS non viene raccolta.`,
    chiavi: "ip dispositivo apparecchio browser da dove timbrato diagnostica tooltip",
  },

  // --- Richieste ----------------------------------------------------------------
  {
    id: "ric-inviare",
    sezione: "Richieste",
    titolo: "Ferie, permessi e altre richieste",
    testo: `Dalla pagina Richieste scegli il tipo, indichi le date e invii. La richiesta arriva a chi la deve approvare e tu ne vedi lo stato in ogni momento: in attesa, approvata o rifiutata. Più la mandi in anticipo, più è facile organizzare i turni.`,
    chiavi: "ferie permesso malattia straordinario richiesta approvazione stato",
  },
  {
    id: "ric-orari",
    sezione: "Richieste",
    titolo: "Chiedere la correzione dei propri orari",
    testo: `Se nella tua giornata manca una timbratura o c'è un orario sbagliato, da "Le mie ore" puoi chiedere la correzione indicando gli orari veri. Chi approva riscrive la giornata e tu la ritrovi corretta.`,
    chiavi: "correzione orari le mie ore timbratura mancante sbagliata",
  },

  // --- Movimenti ---------------------------------------------------------------
  {
    id: "mov-fonte",
    sezione: "Movimenti",
    titolo: "Da dove arrivano i movimenti",
    testo: `Il conto BPM è collegato in sola lettura (open banking): i movimenti scendono da soli due volte al giorno. La banca però non manda tutto: i pagamenti cumulativi (per esempio le distinte stipendi) arrivano come un unico addebito senza il dettaglio dei beneficiari, e su tanti bonifici ricevuti la causale è tagliata.

Il dettaglio per beneficiario sta nel report "Esiti pagamenti" di YouBusiness, che la banca conserva circa 90 giorni: va esportato una volta al mese e caricato in Storico estratti, altrimenti si perde.`,
    chiavi:
      "banca bpm sync psd2 open banking causale notprovide distinta beneficiario esiti pagamenti",
  },
  {
    id: "mov-classificazione",
    sezione: "Movimenti",
    titolo: "Come vengono classificati i movimenti",
    testo: `Appena un movimento arriva, il portale prova ad applicare le Regole (vedi la sezione Regole). Se nessuna regola combacia, usa una classificazione di riserva ricavata dal testo della banca: la riconosci perché di solito la riga ha una tipologia generica e le allocazioni vuote.

Una riga "di riserva" non è un errore del portale: è un movimento per cui non esiste ancora una regola. La soluzione stabile è creare la regola e poi premere "Riapplica tutte" — sistemare solo la riga a mano funziona, ma al prossimo movimento uguale sei daccapo.

La controparte di un bonifico in uscita viene letta dal testo della banca dopo "FAVORE": il nome è seguito da code tecniche ("- ADD.TOT" sulla disposizione, "- ADD.SPE" sulla commissione della stessa disposizione) che il portale scarta. Se in Cliente/Fornitore compaiono due voci quasi uguali, tipo "beneficiari vari distinta" e "beneficiari vari distinta add.spe", è una coda non riconosciuta: dalla 1.80.4 tutte le code "ADD.xxx" vengono tolte, e le righe vecchie sono state riunite sotto un nome solo.`,
    chiavi:
      "euristica classificazione automatica tipologia allocazione vuota riserva regola non presa",
  },
  {
    id: "mov-matita",
    sezione: "Movimenti",
    titolo: "Correggere una riga a mano (e cosa comporta)",
    testo: `Con la matita correggi tipologia, sottocategoria, allocazioni e cliente di una singola riga. Da quel momento la riga è marcata come manuale (badge M) e nessuna regola la toccherà mai più: il lavoro fatto a mano vince sempre, anche sul "Riapplica tutte".

Usala per i casi singoli veri. Se ti accorgi che stai correggendo a mano sempre lo stesso tipo di movimento, quello è il segnale che serve una regola.`,
    chiavi: "matita modifica manuale badge M riga correggere movimento",
  },
  {
    id: "mov-filtri",
    sezione: "Movimenti",
    titolo: "Filtri, imbuti e CSV",
    testo: `Sulle intestazioni delle colonne ci sono gli imbuti come in Excel: spunti i valori che vuoi vedere e la tabella si restringe. Sopra ci sono ricerca, intervallo di date e importi, e il filtro "solo non classificate". L'export CSV scarica esattamente quello che stai vedendo, con i filtri applicati.`,
    chiavi: "filtro imbuto excel csv esporta ricerca colonna",
  },
  {
    id: "mov-sbagliato",
    sezione: "Movimenti",
    titolo: "Un movimento è classificato male: cosa fare",
    testo: `Prima domanda: c'è una regola per quella controparte? Cerca nella tab Regole. Se non c'è, creala e premi "Riapplica tutte": si sistemano quella riga e tutte le gemelle, passate e future. Se la regola c'è ma la riga è rimasta diversa, controlla nell'ordine: la riga è manuale (badge M — allora vince lei)? il termine della regola compare davvero nel testo del movimento? il segno della regola è giusto (entrate/uscite)?

Ultimo caso: la regola è nata dopo l'arrivo del movimento. È normale — le regole nuove non toccano il passato finché non premi "Riapplica tutte".`,
    chiavi: "classificato male sbagliato regola non funziona non presa euristica riapplica",
  },

  // --- Regole -------------------------------------------------------------------
  {
    id: "reg-come",
    sezione: "Regole",
    titolo: "Come si scrive una regola",
    testo: `Una regola dice: "se il nome o la descrizione contiene questo testo, classifica così". Puoi mettere più termini separati da virgola — basta che uno combaci. L'ordine delle parole non conta ("Riccardo Carlone" trova anche "Carlone Riccardo") e i termini sotto le tre lettere vengono ignorati, perché troppo generici ("ba" è contenuto ovunque).

Scegli su cosa cercare: nome della controparte, descrizione, o entrambi. Il consiglio pratico: per i fornitori usa il nome; per le operazioni bancarie (commissioni, F24, giroconti) usa un pezzo di descrizione preso pari pari dal movimento vero.`,
    chiavi: "regola nuova creare pattern termine virgola contiene esatto nome descrizione",
  },
  {
    id: "reg-segno",
    sezione: "Regole",
    titolo: "Il segno: perché un incasso non prende mai le regole di spesa",
    testo: `Ogni regola vale solo per le entrate o solo per le uscite. E c'è una regola di ferro incorporata nel portale: un movimento positivo non può mai risultare una spesa. Sugli incassi valgono solo le regole "Solo entrate"; se non ce n'è una che combacia, il movimento diventa semplicemente "Incasso".

È voluto: così un rimborso ricevuto da un fornitore non prende mai la regola di spesa di quel fornitore. Se vuoi che gli incassi di un cliente abbiano tipologia e allocazioni tue, serve una regola con segno "Solo entrate" per quel cliente.`,
    chiavi: "segno entrate uscite incasso positivo bonifico ricevuto invariante rimborso storno",
  },
  {
    id: "reg-precedenza",
    sezione: "Regole",
    titolo: "Se due regole combaciano, chi vince",
    testo: `Vince la più specifica: prima le regole sul nome esatto della controparte, poi quelle "nome contiene", poi quelle sulla descrizione; il jolly * arriva per ultimo e prende quello che resta. A parità di categoria vince la prima in elenco.`,
    chiavi: "precedenza ordine priorità jolly conflitto due regole",
  },
  {
    id: "reg-riapplica",
    sezione: "Regole",
    titolo: '"Riapplica tutte": cosa fa e quando usarla',
    testo: `Rilegge l'intero archivio movimenti e riallinea ogni riga alle regole attuali. Le righe manuali (badge M) restano intatte. Usala ogni volta che crei o correggi delle regole, o quando noti righe "di riserva" che ormai una regola dovrebbe prendere.

Dura qualche minuto e mostra l'avanzamento: lasciala finire. Alla fine dice quante righe ha aggiornato.`,
    chiavi: "riapplica tutte regole archivio aggiorna riclassifica",
  },
  {
    id: "reg-dipendenti",
    sezione: "Regole",
    titolo: "La regola unica dei dipendenti",
    testo: `I bonifici verso i dipendenti si classificano da soli come Pagamento Salario grazie a un'unica regola che confronta il beneficiario con l'anagrafica del portale, tollerando nomi invertiti e piccole differenze. Perché funzioni al meglio, l'anagrafica va tenuta aggiornata — compreso il campo Appalto, che serve anche alle sedi della tab Stipendi.`,
    chiavi: "dipendenti salario bonifico regola anagrafica appalto beneficiario",
  },
  {
    id: "reg-pulizia",
    sezione: "Regole",
    titolo: "Tenere pulite le regole",
    testo: `"Unifica doppie" fonde le regole equivalenti nate per strada. Quando aggiungi termini a una regola esistente è meglio che crearne una nuova quasi uguale. Il campo Note serve a ricordare perché la regola esiste e chi l'ha chiesta: tra sei mesi ringrazierai.`,
    chiavi: "unifica doppie note pulizia doppioni regole gemelle",
  },

  // --- Anomalie -----------------------------------------------------------------
  {
    id: "ano-cosa",
    sezione: "Anomalie",
    titolo: "Cosa sono le anomalie e come si smaltiscono",
    testo: `Le anomalie sono i movimenti su cui il portale non è sicuro: manca la tipologia, o la classificazione è arrivata dalla riserva e nessuna regola l'ha mai confermata. Non sono errori: sono lavoro in attesa.

Il modo più veloce di smaltirle è a gruppi: si raggruppano per controparte o descrizione simile, si decide la classificazione giusta per il gruppo, si crea la regola e si preme "Riapplica tutte". Le anomalie coperte dalle regole nuove spariscono da sole. Quelle informative senza rimedio si possono scartare a mano.`,
    chiavi: "anomalie contatore rosso da verificare smaltire gruppi scartare",
  },

  // --- Resoconto ------------------------------------------------------------------
  {
    id: "res-lettura",
    sezione: "Resoconto e incassi",
    titolo: "Come si legge il Resoconto",
    testo: `Il Resoconto guarda le fatture aperte alla data scelta ("Situazione al…"): quanto c'è da incassare, quanto da pagare, con le fasce di ritardo e la colonna che dice da quanti giorni una fattura è scaduta (o tra quanti scade). Le passive sono col segno meno, così incollando in Excel i totali si sommano da soli.

Sotto ci sono anche gli elenchi completi — tutte le fatture da incassare e da pagare, in ritardo o no. I giorni nella colonna sono rossi quando la scadenza è già passata e verdi quando deve ancora arrivare. Ogni lista ha il suo bottone Esporta CSV, che scarica la lista intera (non solo le 200 righe mostrate a schermo).`,
    chiavi:
      "resoconto situazione ritardi fasce scaduto da incassare da pagare verde rosso giorni colori",
  },
  {
    id: "res-esclusioni",
    sezione: "Resoconto e incassi",
    titolo: 'Il toggle "Applica esclusioni"',
    testo: `Accanto alle fasce c'è l'interruttore che applica le stesse esclusioni configurate nei Flussi di cassa: le controparti escluse spariscono da conteggi e ritardi. Spento di default — se i numeri ti sembrano diversi dal solito, controlla prima di tutto in che posizione è.`,
    chiavi: "esclusioni toggle resoconto numeri diversi controparte esclusa",
  },
  {
    id: "res-compensazione",
    sezione: "Resoconto e incassi",
    titolo: "Compensare attive e passive di una controparte",
    testo: `Nell'elenco del Resoconto puoi spuntare più fatture, anche miste attive e passive: in fondo compare il netto della compensazione ("tanto a incassare meno tanto da pagare = netto"). Utile quando con una controparte si è sia clienti che fornitori.`,
    chiavi: "compensazione spunta netto cliente fornitore saldo",
  },

  {
    id: "res-quattro-numeri",
    sezione: "Resoconto",
    titolo: "I quattro numeri della controparte e il saldo verde/rosso",
    testo: `Dalla 1.102.0 (Simone 09/11/2026, dopo il caso Posta Doc) in cima al Resoconto, sopra lo specchietto Aruba, c'è il riquadro "I quattro numeri della controparte", valido per qualunque filtro o vista salvata: Incassato in banca (i bonifici ricevuti dalle controparti selezionate), Fatturato attivo al netto delle note di credito, Fatturato passivo al netto delle NC, Pagato in banca (i nostri bonifici a loro). In fondo il saldo = attivo − incassato − (passivo − pagato): verde con "ci devono" quando è a nostro favore, rosso con "dobbiamo noi" quando è a loro favore. È la stessa logica con cui si è quadrata Posta Doc (5.222.635,93 − 4.166.947,72 − 371.112,28 + 1.500 = 686.075,93). Banca e Aruba qui non si mischiano: incassato e pagato vengono dai movimenti bancari, le fatture da Aruba; lo specchietto sotto continua a dire se Aruba è aggiornata rispetto alla banca.`,
    chiavi:
      "resoconto quattro numeri incassato in banca fatturato attivo passivo pagato saldo verde rosso ci devono dobbiamo noi controparte postadoc",
  },
  {
    id: "res-saldo-controparte",
    sezione: "Resoconto",
    titolo: "Saldo per controparte: attive e passive affiancate",
    testo: `Dalla 1.101.0 (Simone 04/11/2026) sotto il quadro del Resoconto c'è la tabella "Saldo per controparte": per ogni cliente o fornitore della selezione (o di tutti, se non c'è filtro) le fatture attive e le passive stanno sulla stessa riga: fatture, note di credito, incassato o pagato (anche in compensazione, com'è registrato su Aruba), aperto, e il saldo = da incassare meno da pagare. Serve per chi è cliente e fornitore insieme (Univex, Nolvex, Posta Doc): si vede subito quanto ci deve al netto di quello che gli dobbiamo. Scegliendo un gruppo di controparti nei filtri si ottiene il saldo del gruppo società per società, con il totale in fondo. Nel quadro sopra c'è anche "Passive totali" con pagate/compensate e da pagare, come per le attive. Le righe sono ordinate per saldo; con più di 25 controparti il bottone apre l'elenco completo.

ACCORDO E RESIDUO (1.119.0, Simone 16/11/2026: "l'accordo deve comparire anche nel resoconto per avere il quadro generale di ogni società"). Quando nella Cassa proprietà c'è almeno un acconto (colonna "Entra ora") la tabella ha due colonne in più: "Acconto · entra ora", cioè quanto la società paga adesso, e "Residuo dopo l'acconto" = saldo meno quello che entra ora. Il saldo è già al netto di quello che le dobbiamo noi, quindi il residuo è quello che resta davvero da incassare dopo l'acconto. Un acconto a 0,00 vuol dire che per ora non entra nulla. Se l'acconto è più alto del saldo entra il saldo, e accanto si legge quanto. In fondo: il totale di quello che entra con gli acconti e il saldo complessivo che resta dopo. Le società con un acconto si vedono sempre, anche oltre le prime 25. ATTENZIONE alla differenza con la Cassa: qui contano TUTTE le fatture aperte, anche quelle non ancora scadute; la Cassa guarda solo le scadenze fino alla data dei prossimi giorni. Per questo il residuo del Resoconto può essere più alto dello Standby della Cassa. L'acconto si scrive solo nella Cassa. Se nella Cassa le entrate sono unite per gruppo, l'acconto di gruppo ha una riga sua in fondo alla tabella, col conto del gruppo intero. Le due colonne le vede chi può aprire la Cassa proprietà (direzione e amministratore).`,
    chiavi:
      "resoconto saldo controparte attive passive affiancate compensazione univex nolvex postadoc passive totali quanto ci deve acconto entra ora residuo dopo l'acconto quadro generale società",
  },
  {
    id: "res-pagamenti-prima-2025",
    sezione: "Resoconto",
    titolo: "Fatture di prima del 2025: perché sono contate per intero",
    testo: `Dalla 1.121.1 (Simone 18/11/2026, caso MS Logistic: "perché non mi trovo la situazione a 0?").

IL CASO. I quattro numeri di MS Logistic davano saldo zero: fatturato passivo 125.268,00, pagato in banca 129.768,00, rientrati 4.500,00. Ma il riquadro "Situazione fatture vs Estratto conto" segnava una differenza di 38.500,00: pagate 86.768,00 su 125.268,00, con niente da pagare.

LA CAUSA. Il portale legge da Aruba due cose: lo stato della fattura (pagata o no) e le rate dei pagamenti, cioè quanto è stato pagato e quando. Le rate le legge solo dal 2025 in poi. La fattura FPR 84/24 del 09/09/2024 è stata pagata nel 2024, tranne una rata da 6.457,00 registrata su Aruba con la data 24/09/2026. Il portale vedeva quella rata sola e contava pagati 6.457,00 invece dell'intera fattura. La fattura era chiusa (Aruba la dà per saldata), quindi non compariva nemmeno tra quelle da pagare: i 38.500,00 non stavano da nessuna parte.

COSA FA ORA. Nel Resoconto una fattura di prima del 2025 che Aruba dà per saldata è contata per intero, anche se il portale ha letto solo una parte delle rate. Vale per il riquadro del confronto con la banca e per la tabella "Saldo per controparte". Sotto i numeri una riga dice quanto è stato aggiunto e per quali fatture: controparte, numero, quanto era stato letto e quanto è stato aggiunto.

COSA NON CAMBIA. Le fatture dal 2025 in poi: lì le rate sono lette tutte e una differenza è una differenza vera. Le fatture non saldate su Aruba: restano da pagare o da incassare. La ritenuta d'acconto: il dovuto è il netto. Le altre pagine (Fatture, Flussi, Cassa) non cambiano.

DA CONTROLLARE SU ARUBA. La data 24/09/2026 su una fattura del 09/09/2024 è con ogni probabilità un anno sbagliato (2024): conviene correggerla.`,
    chiavi:
      "resoconto situazione estratto conto differenza non torna a zero ms logistic fatture 2024 prima del 2025 rate pagamenti non letti saldata aruba contata per intero",
  },
  {
    id: "res-estratto-gruppo",
    sezione: "Resoconto e incassi",
    titolo: "L'estratto conto di gruppo (Univex e simili)",
    testo: `Finanze → Estratto conto (dalla 1.91.0). Serve per i clienti che sono un gruppo di società e regolano per compensazione, come Univex: Healthcare e Freight ci pagano, Nolvex e Univex Srl ci fatturano, e i loro bonifici coprono le nostre fatture al netto di quello che dobbiamo. Il portale ricostruisce l'estratto conto come lo vede il cliente: per società e mese di competenza, fatturato (al netto delle note di credito), bonifici ricevuti, compensazioni e aperto, con lo scaduto alla data scelta.

La regola delle compensazioni si imposta una volta per gruppo: le fatture passive di una società che ci fattura si scaricano sulle sue stesse fatture; quelle di chi non ci fattura (Nolvex, Univex Srl) vanno sulla "società che assorbe", scelta in alto (per Univex: Freight). I bonifici si attribuiscono per competenza, dal più vecchio; un bonifico pari esatto a una fattura (non tondo) va su quella fattura.

Accanto c'è la vista Aruba (quello che il portale registra oggi) e la colonna Differenza: quando le compensazioni sono registrate sulla stessa società del cliente è zero; se non lo è, è lì che il cliente e Sabrina non si capiranno. Il controllo mensile fa il conto che ha scoperto il caso del 17 settembre: incassi registrati su Aruba meno bonifici in banca deve fare le passive pagate per compensazione; rosso sopra i 10.000, giallo sopra i 1.000. La previsione mostra l'aperto per mese di scadenza al netto di quanto il cliente tratterrà. Esporta CSV come le altre pagine.

I gruppi sono quelli del Resoconto (Resoconto → Gruppi, membri separati da virgola, match per parole del nome). Le scadenze seguono i termini di pagamento del cliente come nel Resoconto.`,
    chiavi:
      "estratto conto gruppo univex healthcare freight nolvex compensazioni assorbe società competenza bonifici scaduto aruba banca semaforo previsione incassi",
  },
  // --- Fatture -------------------------------------------------------------------
  {
    id: "res-overview-incassi",
    sezione: "Resoconto e incassi",
    titolo: "Overview incassi: gruppi, nomi della banca e scorrimento",
    testo: `L'Overview incassi mette un cliente per riga e un mese per colonna (o un anno, se sono scelti più anni), dal totale più grande. Dalla 1.131.1 (Simone 21/12/2026: "unifica le univex che poi si aprono con un +, quelle che finiscono con competenza mettile sulla stessa riga, metti una barra di scorrimento, e quando scorro a destra deve rimanere bloccato il nome a sinistra"):

UN TOTALE PER IL GRUPPO. Le società Univex stanno sotto una riga sola, "Univex", col numero delle società dentro e il totale mese per mese. Il "+" davanti al nome le apre, una sotto l'altra e rientrate; il "−" le richiude. L'apertura non si salva. Il totale in fondo non cambia: la riga del gruppo è la somma delle sue società, non un incasso in più. Vale solo per la vista Incassi.

IL NOME COME LO SCRIVE LA BANCA. La banca a volte attacca una parola in fondo al nome di chi paga: "univex freight srl competenza", "univex healthcare srl in conto". Prima ogni variante faceva una riga a parte. Ora "competenza" e "in conto" in fondo al nome si ignorano e gli incassi vanno sulla riga della società. Caso vero: cinque righe Univex diventate due società sotto un totale.

SCORRERE. La tabella sta in un riquadro con le sue barre: quella orizzontale è sempre in vista in fondo al riquadro, senza scendere fino all'ultima riga. Scorrendo a destra il nome del cliente resta fermo a sinistra; scorrendo in giù restano fermi i mesi in alto e la riga dei totali in basso.

ESPORTA CSV. Nel file c'è una riga per società, senza la riga del gruppo, così sommando la colonna non si conta due volte.`,
    chiavi:
      "overview incassi univex gruppo totale più apri società competenza in conto nome banca barra di scorrimento scorrere nome bloccato colonna ferma esporta csv",
  },
  {
    id: "fat-stati",
    sezione: "Fatture",
    titolo: "Stati e residuo: come leggerli",
    testo: `Le attive sono Incassate o Non incassate, le passive Pagate o Non pagate; il residuo è quanto manca all'appello dopo incassi parziali e note di credito collegate. Una fattura con residuo zero è chiusa anche se formalmente lo stato testuale di Aruba non è ancora arrivato.

Caso particolare già gestito: quando su Aruba una fattura di un consulente risulta pagata ma le rate sommano meno del totale, la differenza è la ritenuta d'acconto (che viaggia con l'F24) e la fattura viene considerata saldata.`,
    chiavi: "incassata pagata residuo parziale nota credito ritenuta acconto saldata",
  },
  {
    id: "fat-aruba",
    sezione: "Fatture",
    titolo: '"Su Aruba risulta pagata ma sul portale no"',
    testo: `Gli stati di pagamento vivono solo sul sito di Aruba, non sulle API: li porta il "giro" che parte dal PC aziendale quattro volte al giorno (e il bottone "Sincronizza da Aruba" per il giro su richiesta). Se il PC è spento, gli stati non viaggiano.

Quindi: primo, Ctrl+F5 (magari è la pagina vecchia); secondo, guarda quando è passato l'ultimo giro; terzo, se serve subito lancia il giro su richiesta. Se dopo un giro completo lo stato ancora non torna, allora sì che è una segnalazione.

Il caso contrario, "su Aruba l'ho riaperta ma sul portale resta incassata", è voluto: il giro non riduce mai un incasso e non riporta mai una fattura indietro, per non farsi ingannare da un report sbagliato. Dalla 1.90.0 la correzione fatta apposta su Aruba si porta nel portale così: in Fatture, matita "Stato incasso" sulla fattura → "Non incassata", che azzera anche l'importo delle rate; poi, se su Aruba restano incassi parziali (acconti, compensazioni), lo script di scarico lanciato a mano come "incassi forza" scrive anche le riduzioni. Il giro delle 7:15 resta prudente come prima.

Dalla 1.96.0 per gli incassi tolti del tutto non serve più la matita: a fine corsa il giro conta le fatture che hanno un incasso nel portale ma non compaiono più nel report di Aruba (nel log del PC: "N con incassi assenti dal report") e "incassi forza" le azzera da solo, come farebbe la matita. Il giro schedulato conta e non tocca; con un blocco perso per strada o più di 40 fatture in una volta non si azzera niente, perché è il report a essere sospetto. Le copie scartate dallo SdI di una fattura reinviata non tengono l'incasso, che sta sulla copia valida; una fattura stornata resta stornata e perde solo l'importo fantasma.

Il giro parte dal PC che ha le due attività pianificate di Windows ("DR Portal - Aruba giornaliero" e "DR Portal - giro su richiesta"). Dalla 1.96.4 spostarle su un altro PC è un'operazione guidata: nel repo, cartella scripts/aruba-prima-nota/trasloco, c'è installa.bat con le istruzioni (LEGGIMI.txt). Controlla Python, Playwright ed Edge, registra le attività per l'utente che lo lancia e fa una corsa di prova; l'unico file da portare a mano è config.json (credenziali Aruba e indirizzo del portale), che non sta nel repo. Le attività partono senza la finestra nera del prompt (tramite wscript). Regola: mai attive su due PC insieme, prima si spengono sul vecchio.`,
    chiavi:
      "aruba pagata portale aperta stato giro pc sincronizza incasso non aggiornato riaperta riduzione forza matita non incassata sparite azzerate corsa report assenti trasloco pc nuovo installa attivita pianificate finestra nera",
  },
  {
    id: "fat-completa-xml",
    sezione: "Fatture",
    titolo:
      'Una fattura ha il tipo vuoto, un importo a zero o caratteri strani: il pulsante "Completa dagli XML"',
    testo: `Dalla 1.133.4 (Simone 23/12/2026, trovato esportando le fatture del 2026) il pulsante "Completa dagli XML", accanto a Sincronizza nella scheda Fatture, non riempie solo le descrizioni che mancano: corregge anche le fatture rimaste rovinate.

LA CAUSA. Le fatture firmate arrivano da Aruba dentro una busta (il file .p7m) che divide il testo in blocchi da mille caratteri e mette un segno all'inizio di ogni blocco. Dall'11 al 18 agosto 2026, i primi giorni della sincronizzazione automatica, il portale leggeva la busta senza togliere quei segni, che restavano in mezzo al testo. Se il segno cadeva dentro un valore, il valore usciva sporco (un metodo di pagamento o una descrizione con caratteri strani in mezzo). Se cadeva dentro il nome di un campo, il campo non veniva riconosciuto e restava vuoto (il tipo documento) o a zero (l'imponibile, l'IVA). Dal 18 agosto (1.52.1) la busta viene ricomposta per intero e il difetto non si ripete, ma le fatture entrate in quei giorni erano rimaste com'erano: nel 2026 sono dieci attive e due passive, tutte con data tra il 3 e il 10 agosto.

COSA FA ORA IL PULSANTE. Tra le fatture in vista prende anche quelle con il tipo documento vuoto, con un testo sporco (tipo, metodo di pagamento, controparte, oggetto, descrizione) oppure con imponibile o IVA a zero mentre la somma non fa il totale. Per ognuna riscarica l'XML da Aruba, controlla che il numero sia lo stesso e corregge soltanto i campi vuoti o sporchi. Un dato buono già in archivio non viene mai toccato; se anche la rilettura arriva incompleta la fattura viene saltata e segnalata.

COME SI USA. Si filtra prima (per esempio l'anno, o il mese di agosto), poi si preme il pulsante, una volta nelle attive e una volta nelle passive. Alla fine il messaggio dice quante fatture sono state aggiornate. Se Aruba risponde "limite richieste" basta ripremere dopo qualche minuto: riparte da quelle che mancano.

COSA NON È UN DANNO. Lo Stato SdI vuoto. Lo stato (consegnata, scartata) non sta nell'XML della fattura: lo portava solo l'Excel di Aruba che si caricava a mano fino a luglio 2026. Tutte le fatture attive entrate con la sincronizzazione automatica, da fine luglio in poi, hanno quella colonna vuota, e il pulsante non la riempie.`,
    chiavi:
      "completa dagli xml tipo documento vuoto imponibile zero iva zero caratteri strani caratteri di controllo rovinata sporca p7m busta firmata firma digitale agosto 2026 rileggi ripara correggi metodo pagamento stato sdi vuoto",
  },
  {
    id: "fat-termini-opzioni",
    sezione: "Fatture",
    titolo:
      "Scadenza dal 1° del mese, competenza al mese prima, scadenza in fattura ignorata, arrotondamento al giorno 1-5-10-15, fatture a vista senza regola (acconti per controparte)",
    testo: `Nei Termini di pagamento (Finanze → Regole, scheda Clienti) ogni cliente ha i suoi giorni. Dalla 1.81.0 ci sono due opzioni in più, pensate per l'acconto con Univex (24/09) ma valide per chiunque le abbia:

"Scadenza dal 1° del mese della fattura": se la fattura NON dichiara una scadenza propria, i giorni partono dal primo del mese in cui è stata emessa, non dalla data fattura. Una fattura del 21/07 a 65 giorni scade il 4/09, non il 24/09. Se invece nell'XML c'è una scadenza vera (diversa dalla data fattura), vince quella. Per i clienti senza l'opzione resta la regola di sempre: termini dalla data fattura.

"Competenza = mese precedente": quando il mese non è scritto nella descrizione della fattura, la competenza è il mese prima dell'emissione, qualunque sia il giorno (senza l'opzione vale la regola del giorno 15). Se il mese è scritto in fattura ("competenze giugno"), vince sempre quello.

Le opzioni si vedono come etichette accanto al cliente nell'elenco dei termini ("dal 1° del mese", "mese prec.") e si tolgono rientrando nel termine con la matita. Cambiano solo scadenze, ritardi e mese di competenza: importi e stati d'incasso non si toccano.

Dalla 1.98.0 c'è una terza spunta, per clienti E fornitori: "Ignora la scadenza scritta in fattura". Con la spunta la data dichiarata nell'XML non conta mai e valgono solo i giorni della regola (dalla data fattura, oppure dal 1° del mese se c'è anche quell'opzione). Serve soprattutto ai fornitori, dove di norma vince la scadenza scritta in fattura, e ai clienti con "dal 1° del mese"; per gli altri clienti i termini contrattuali valgono già da soli. Nell'elenco si riconosce dall'etichetta "solo giorni regola". Le scadenze cambiano ovunque: Fatture, Flussi, Cassa proprietà, solleciti.

Dalla 1.106.0 (Simone 11/11/2026) c'è "Arrotonda la scadenza al", con i quattro giorni 1, 5, 10 e 15 da accendere, per clienti E fornitori. Serve per chi paga in giorni fissi del mese: la scadenza, sia quella calcolata dai giorni della regola sia quella scritta in fattura, si sposta IN AVANTI al primo dei giorni accesi, uguale o successivo. Con il solo 10 acceso: una scadenza del 23/11 diventa 10/12, una dell'8/11 diventa 10/11, una del 10/11 resta 10/11. Con più giorni accesi vale il primo che capita: con 1, 5, 10 e 15 una scadenza del 12/11 diventa 15/11 e una del 20/11 diventa 1/12. Nessun giorno acceso = nessun arrotondamento. L'arrotondamento si applica per ultimo, dopo i giorni, il "dal 1° del mese" e la scadenza ignorata. Nell'elenco si riconosce dall'etichetta "arrotonda al 10" (o "arrotonda al 1-5-10-15"); si toglie rientrando nella regola con la matita e spegnendo i giorni. Attenzione in Cassa proprietà: quando una regola cambia le date, le righe degli entranti cambiano scadenza e le scelte fatte su quelle righe (standby, da sollecitare, note) vanno rimesse.

SENZA REGOLA: FATTURE A VISTA (1.108.0, Simone 11/11/2026: "per le fatture a vista, senza data scadenza o regole venga presa la data fattura"). Quando la controparte NON ha una regola nei termini di pagamento, una fattura a vista (scadenza scritta uguale alla data fattura) o senza scadenza scade alla DATA FATTURA: prima il portale le metteva a 30 giorni dalla data. Vale per le attive e per le passive. Restano com'erano: le controparti con una regola (vincono sempre i giorni e le opzioni della regola); le passive senza regola con una scadenza scritta in fattura (vale quella); le attive senza regola con una scadenza scritta diversa dalla data (fino alla 1.108.0 andavano a 30 giorni dalla data fattura; dalla 1.109.0 vale la scadenza scritta, vedi sotto). Effetti da conoscere: le fatture a vista dei clienti senza regola entrano subito tra gli entranti della Cassa proprietà e contano come scadute dal giorno della fattura; le fatture dei fornitori senza scadenza e senza regola risultano da pagare subito, e se il fornitore è in RID o RiBa la Cassa le considera già addebitate dalla banca. Se una controparte paga (o va pagata) più tardi, basta darle una regola con i suoi giorni.

LA SCADENZA SCRITTA IN FATTURA VINCE (1.109.0, Simone 11/11/2026: "quelle che hanno una scadenza scritta seguono la scadenza, a meno che non abbiano una regola che dica di non seguire la scadenza"). Da questa versione la scadenza si decide così, uguale per clienti e fornitori, in ordine: 1) la regola della controparte ha la spunta "Ignora la scadenza scritta in fattura": valgono solo i giorni della regola; 2) in fattura c'è una scadenza scritta: vale quella (per le fatture attive conta solo se è diversa dalla data fattura, perché Aruba scrive la data fattura quando non si indica nulla); 3) c'è una regola: valgono i suoi giorni, dalla data fattura o dal 1° del mese; 4) non c'è nessuna regola: vale la data fattura. In coda si applica l'eventuale arrotondamento al giorno. COSA CAMBIA rispetto a prima: per i CLIENTI con una regola, fino alla 1.108.0 vincevano sempre i giorni della regola, anche se in fattura era scritta un'altra data; ora vince la data scritta. Se per un cliente devono valere sempre e solo i giorni del contratto, basta mettere la spunta "Ignora la scadenza scritta in fattura" sulla sua regola (etichetta "solo giorni regola"). Per i fornitori non cambia nulla: era già così.`,
    chiavi:
      "termini scadenza primo del mese decorrenza competenza mese precedente univex acconto ritardo sollecito ignora scadenza fattura solo giorni regola fornitori xml arrotonda arrotondamento giorno fisso 1 5 10 15 al 10 del mese a vista senza regola senza scadenza data fattura default 30 giorni",
  },
  {
    id: "fat-aruba-alert",
    sezione: "Fatture",
    titolo:
      "Da correggere su Aruba: fatture pagate o incassate in banca ma non ancora segnate, pagate con carta, date sbagliate",
    testo: `Dalla 1.113.0 (Simone 12/11/2026: "Bin Consulenze è stato pagato, perché lo trovo ancora in cassa? … metti una pagina di alert con tutte le fatture che vanno corrette su Aruba"). Il portale considera chiusa una fattura quando ARUBA la dà per pagata o incassata: è Aruba la fonte dello stato. La banca però arriva prima: tra il bonifico e la registrazione su Aruba passano ore o giorni, e in quel tempo la fattura contava due volte (il saldo era già sceso, e la fattura stava ancora tra le uscite).

La scheda Finanze → "Da correggere su Aruba" elenca le fatture in cui banca e Aruba non tornano, in quattro gruppi, ognuno col numero e il totale: 1) PAGATE IN BANCA: fatture passive ancora "da pagare" su Aruba, ma col pagamento già uscito dal conto; 2) INCASSATE IN BANCA: fatture attive ancora "da incassare" su Aruba, ma con l'accredito già arrivato; 3) PAGATE CON CARTA: fatture passive chiuse nel portale col flag della scheda fornitore (vedi sotto); 4) DATE NEL FUTURO: fatture che Aruba dà per pagate o incassate con una data che deve ancora arrivare (di solito una data scritta male). Per ogni riga c'è cosa fare su Aruba ("segnare pagata il …") e il perché ("bonifico del …", "un solo bonifico insieme alle fatture …", "2 movimenti: …"). "Esporta CSV" scarica l'elenco da girare all'amministrazione. La correzione si fa su Aruba: il portale la rilegge col giro del pomeriggio e la riga sparisce da sola.

COME SI AGGANCIA UN PAGAMENTO A UNA FATTURA. Regole strette, per non sbagliare: stessa controparte (le parole del nome, tollerando i nomi troncati dalla banca e leggendo anche la descrizione del bonifico); stesso importo al centesimo, cioè il residuo della fattura oppure il netto a pagare quando c'è la ritenuta; movimento non prima della data della fattura; ogni movimento vale per una cosa sola, quindi prima si tolgono quelli già spiegati dalle fatture che Aruba dà per pagate (così dodici canoni mensili uguali non si confondono). Oltre al caso semplice si riconoscono il bonifico unico che paga più fatture dello stesso fornitore e la fattura pagata in due o tre bonifici vicini. Restano fuori gli acconti e gli importi arrotondati: quelli non si agganciano da soli. Sono proposte da guardare, non certezze.

IN CASSA PROPRIETÀ le fatture passive agganciate a un pagamento escono da sole dalle uscite: sotto il foglio c'è la riga "Già pagate in banca, fuori dalle uscite" con fornitore, fattura, importo e data. Se un aggancio è sbagliato (non era quel pagamento), la × accanto alla fattura la rimette tra le uscite.

PAGATA CON CARTA. I pagamenti con la carta di credito non passano dal conto fattura per fattura, quindi non si agganciano da soli. Nella scheda fornitore (clic sul nome del fornitore), nell'elenco delle fatture aperte, c'è la colonna "Carta": la spunta chiude la fattura nel portale (esce da cassa, flussi e scheda fornitori) in attesa che venga chiusa su Aruba, e la riga resta in elenco con la data e l'importo barrato. Finché Aruba non la dà per pagata, la fattura sta nel gruppo "Pagate con carta" della pagina di alert; da lì "Riapri" toglie il flag, come togliere la spunta dalla scheda. Lo stato di Aruba non viene toccato.`,
    chiavi:
      "aruba correggere alert pagata in banca incassata bonifico non segnata doppio conteggio cassa carta di credito cdc flag chiudere fattura data futuro allineamento amministrazione",
  },
  {
    id: "fat-colonne",
    sezione: "Fatture",
    titolo: "Colonne, filtri ed export",
    testo: `Le tabelle attive e passive hanno le stesse colonne del CSV (regola della casa: ogni colonna nuova va in entrambi), con gli imbuti sulle intestazioni. La classificazione gestionale (tipologia, sottocategoria, allocazioni) si corregge con la matita fattura per fattura, e come sui movimenti il manuale vince campo per campo.`,
    chiavi: "colonne csv export imbuti matita fattura classificazione",
  },
  {
    id: "fat-attivita-in-fatturazione",
    sezione: "Fatture",
    titolo: "Attività in fatturazione: cosa manca da fatturare, per capo progetto",
    testo: `Dalla 1.128.0 (Simone 09/12/2026: "serve una scheda attività in fatturazione per verificare quali sono le attività da fatturare manualmente divise per capo progetto") in Finanze, accanto a Fatture attive, c'è la scheda "Attività in fatturazione". Serve a non dimenticare una fattura: per ogni mese elenca le attività che di solito fatturiamo e dice quali sono state fatturate e quali no. Riguarda solo le fatture attive. La vedono l'amministratore e la direzione.

DA DOVE ARRIVA L'ELENCO. Non si scrive niente a mano: il portale lo ricostruisce dalle fatture attive in archivio. Un'attività è una riga di fattura che si ripete per lo stesso cliente, tolti il mese, l'anno e le frasi di rito ("svolti per vostro ordine e conto", "nel mese di"): "Servizi di trasporto Savona" di Univex Freight è un'attività, "Adeguamento fuel" un'altra. Il MESE è quello scritto in fattura, non la data della fattura: la fattura del 2 novembre che dice "nel mese di ottobre 2026" vale per ottobre. Se la riga non scrive un mese vale il periodo scritto con due date ("01.10.2026 - 31.10.2026"); se non c'è nemmeno quello, la fattura dei primi 15 giorni vale per il mese prima e quella dopo il 15 per il mese stesso. Una fattura con più righe che nominano un mese conta per più attività (accanto all'importo c'è un asterisco: l'importo è di tutta la fattura).

QUANDO UN'ATTIVITÀ È ATTESA. Un'attività esce nell'elenco di un mese quando, all'ultima fatturazione, si ripeteva (due mesi negli ultimi tre, oppure tre negli ultimi sei) e da allora non sono passati più di sei mesi. Le fatture di una volta sola (la vendita di un mezzo, un riaddebito isolato) non sono attese: stanno fuori dal conto e si vedono con "anche le fatture occasionali".

LA SPUNTA. La colonna Fatturata si spunta DA SOLA, in verde, quando in archivio c'è la fattura di quell'attività per quel mese: accanto ci sono numero, data e imponibile. Una fattura stornata per intero da una nota di credito non conta (resta scritta, barrata). Dove la spunta non c'è, la riga è rossa e dice "manca": la deve spuntare il capo progetto, e il portale non salva la spunta senza una NOTA di almeno 10 caratteri che dica perché la fattura non c'è ("attività da non fatturare questo mese perché…", "si fattura insieme a novembre", "in attesa del benestare del cliente"). La riga diventa gialla, "a mano", con la nota, chi l'ha scritta e quando. Un clic sulla spunta gialla riapre la nota: si corregge o si toglie. Quando poi la fattura arriva in archivio la riga diventa verde da sola e la nota resta scritta.

ATTIVITÀ CONCLUSA. Se un lavoro è finito, nella nota c'è la spunta "Attività conclusa: non riproporla dai mesi dopo". Senza, il portale continuerebbe a chiederla per sei mesi. Se dopo viene fatturata di nuovo, torna in elenco da sola per quel mese.

IL CAPO PROGETTO. Le attività sono divise in un blocco per capo progetto, con il conto di attese, fatturate, con nota e da verificare. Il nome parte dalla scheda Fornitori: il portale guarda "Chi se ne occupa" dei fornitori con lo stesso appalto del cliente (appalto "Univex Savona" per i clienti Univex, "iMile" per iMile, e così via) e prende il nome più frequente. I clienti senza un appalto con quel nome finiscono nel blocco arancione "Da assegnare". Il capo progetto si cambia dalla tendina sulla riga: vale per quell'attività. Sotto la tendina compare "applica a tutto" seguito dal nome del cliente: un clic e vale per tutte le attività di quel cliente. La scelta vuota torna al nome proposto dalla scheda Fornitori. Le scelte fatte qui non cambiano la scheda Fornitori.

LEGGERE LA PAGINA. In alto il mese, con le frecce (si apre sul mese appena chiuso), e quattro numeri: attese, fatturate, con nota, da verificare. La barra dice quanta parte è a posto. La riga "Fatture attive in archivio fino al" ricorda l'ultima fattura letta: nei primi giorni del mese quasi tutto risulta da verificare solo perché le fatture non sono ancora state emesse. La colonna "Ultimi 6 mesi" ha un quadratino per mese: verde fatturata, giallo con nota, rosso mancante, vuoto non attesa. Dove la fattura manca, al suo posto c'è l'ultima fatturata, con mese, numero e importo. Filtri: ricerca, capo progetto, "solo da verificare". Esporta CSV e Stampa portano fuori quello che si vede.

LE ULTIME FATTURE DEL CLIENTE (Simone 09/12/2026: "quando ci clicco compaiono le ultime fatture presenti su Aruba"). Il nome del cliente è un link: un clic apre la finestra con le sue ultime fatture attive presenti su Aruba, dalla più recente. In alto tre numeri: l'ultima fattura emessa, l'imponibile degli ultimi 12 mesi al netto delle note di credito, e l'ultimo mese fatturato dell'attività da cui hai aperto la finestra. Sotto, le ultime 15 fatture con numero, data, mese a cui si riferiscono, descrizione, imponibile e totale; "Mostra tutte" apre l'elenco intero. Le fatture dell'attività di partenza sono in evidenza, con la riga colorata: così si vede subito se quel mese manca davvero o se la fattura è uscita con un'altra descrizione. Le note di credito hanno l'etichetta NC, le fatture stornate per intero sono barrate. Passando sulla descrizione si legge il testo intero della fattura. La finestra si chiude con Chiudi, con Esc o con un clic fuori. L'incasso non c'è: per quello valgono Fatture attive e la Cassa.

COSA NON FA. Non controlla gli importi: dice se la fattura c'è, non se è giusta. Un'attività nuova, mai fatturata, non può saperla: compare dal secondo mese in cui viene fatturata. Se in fattura la descrizione cambia molto da un mese all'altro il portale la prende per un'attività diversa, e la vecchia risulta mancante: in quel caso basta la nota, oppure "attività conclusa" sulla vecchia. Un refuso di una lettera viene riconosciuto.`,
    chiavi:
      "attività in fatturazione da fatturare capo progetto spunta automatica flag nota obbligatoria manca fattura non fatturata mese competenza conclusa da assegnare referente chi se ne occupa occasionale ultimi sei mesi dimenticata",
  },

  // --- Pivot ----------------------------------------------------------------------
  {
    id: "piv-uso",
    sezione: "Pivot",
    titolo: "Usare la Pivot: gruppi, colonne e scorrimento",
    testo: `La Pivot raggruppa movimenti e fatture per i campi che scegli tu (allocazioni, tipologia, sottocategoria, cliente, anno, mese, fiscal week), coi mesi in colonna e il totale in fondo. I filtri in alto restringono i dati prima del raggruppamento.

Per comprimere o espandere un gruppo clicca sul suo nome in una riga qualsiasi, oppure sulla riga del suo totale; "Comprimi tutto" ed "Espandi tutto" fanno tutto in un colpo. Per scorrere i mesi usa i bottoni ◀ ▶ sopra la tabella — sono più affidabili delle freccine della barra di Windows. Ogni vista si esporta in CSV così com'è.`,
    chiavi:
      "pivot gruppi comprimere espandere aprire chiudere non si apre frecce scorrere mesi laterali colonne subtotali",
  },

  // --- Flussi ---------------------------------------------------------------------
  {
    id: "flu-ripartizione-appalti",
    sezione: "Flussi di cassa",
    titolo: "Un fornitore su più appalti: la ripartizione in percentuale, anche dai mezzi",
    testo: `Dalla 1.103.0 (Simone 09/11/2026: "assegnare un fornitore a più appalti per dividere meglio le spese") la scheda fornitore (Flussi → clic sul nome, o Cassa proprietà) ha il blocco "Ripartizione tra appalti": una riga per appalto con la sua percentuale, totale 100. Serve per i costi dei mezzi che stanno su più appalti: noleggi, carburante, pedaggi, multe, officine.

"Bilancia dai mezzi" la calcola il portale dal modulo Mezzi: se il fornitore ha contratti di noleggio attivi (il noleggiatore del contratto è lui), ogni mezzo pesa col suo canone sull'appalto del mezzo; se non ha contratti (carburante, pedaggi, multe) pesa il parco attivo per appalto, un peso per mezzo. Con la spunta accesa le quote restano agganciate ai mezzi e si aggiornano da sole quando un mezzo cambia appalto; "Proponi dai mezzi" le scrive una volta sola e poi si correggono a mano. I mezzi resi, dismessi, venduti o rottamati non contano; quelli senza appalto finiscono in "Altri".

Dove si vede: nella tab Fornitori sotto l'appalto ("Zingali 60% · Univex 40%", con "dai mezzi" se automatica) e in Cassa proprietà con "Uscite per cliente", dove la riga del fornitore si divide tra gli appalti secondo le quote (nel dettaglio del gruppo ogni fornitore porta la sua percentuale). Senza ripartizione vale, come prima, l'appalto unico della scheda.`,
    chiavi:
      "fornitore più appalti ripartizione percentuale quote mezzi noleggio carburante pedaggi multe bilancia dai mezzi uscite per cliente dividere spese",
  },
  {
    id: "flu-cassa-proprieta",
    sezione: "Flussi di cassa",
    titolo: "La vista Cassa proprietà (il foglio)",
    testo: `Dalla 1.92.0 i Flussi hanno una seconda vista, "Cassa proprietà", col bottone in alto accanto al titolo; dalla 1.93.0 è IL FOGLIO del commercialista, tale e quale, perché la proprietà legge solo quello: colonne Entrate | Note | Saldo | Uscite | 1-5 del mese dopo | Standby | Note | Note2, e in fondo i suoi totali con le sue etichette. Niente cruscotti né elenchi: tutto sta nel foglio.

Come si legge. ENTRATE a sinistra, in due blocchi col loro totale: "Già entrate" = gli incassi arrivati in banca dal primo del mese (con la data accanto, sono già nel saldo) ed "Entranti" = in corsivo grigio con la scritta "attesa", quello che i clienti devono ancora pagare entro la data limite, una riga per cliente con la somma delle fatture aperte: l'importo si corregge a mano con quello che il cliente annuncia (clic sul numero). SALDO: dal collegamento bancario; se la banca non risponde si scrive nella casella in alto e resta salvato. USCITE in tre colonne: "Uscite" = da pagare ora (scadenze del mese, scadute comprese), "1-5 novembre" = i prossimi giorni fino alla data che scegli (il giorno resta salvato), "Standby" = parcheggiate apposta. Una riga per fornitore, non per fattura (il ×3 dice quante sono; "auto" = RID/RiBa, esce da sola), più gli stipendi netti da pagare per appalto dal file paghe (le spunte Pagato della tab Stipendi li tolgono; gli arretrati si guardano solo fino al mese di paga precedente, più indietro si considera pagato), "Fiscale + BPM" con le scadenze non pagate del consulente (le "previsionali" non entrano) e i costi fissi del mese non ancora usciti. Note = il nome, Note2 = una cella libera dove scrivere ("contestare", "compensazione", "sentire Marelli").

Come si lavora. Per spostare un'uscita di colonna si clicca la cella vuota della colonna dove la si vuole; per correggere un importo (stipendi, fiscale, fissi, attesi) si clicca il numero; la × a bordo riga toglie la riga dal foglio; "+ aggiungi" in fondo a ogni lato aggiunge una riga a mano (divisione utili, compensazioni, incassi annunciati) e la spunta CDC segna una spesa passata dalla carta Amex, che nel foglio compare con "CDC" in Note2. Una riga aggiunta a mano può essere "ogni mese": si ripresenta da sola allo stesso giorno di ogni mese finché non la si elimina — è il modo per tenere nel foglio quello che non ha una fattura nel portale (gli stipendi iMile, che non stanno nel file paghe, i buoni pasto, il commercialista bimestrale). Quello che scade oltre la data limite sta sotto il foglio, "Oltre il 5/11", con i bottoni per portarlo dentro o parcheggiarlo. Le esclusioni dei Flussi valgono anche qui.

Dalla 1.95.0 si distingue a colpo d'occhio cosa è calcolato e cosa no: le righe scritte a mano hanno la tinta viola e la pillola "manuale" (e "ogni mese" se ricorrenti); gli stipendi dei mesi che Lucrezia non ha ancora caricato sono STIMATI sulla media degli ultimi due mesi di netti per appalto, con la pillola "stima", e si correggono a mano (gli appalti chiusi — Postadoc e Ceva dal 30/09/2026, Univex Savona dal 31/10/2026 — non si stimano); le fatture con RID o RiBa hanno il lucchetto e non si possono spostare di colonna, perché l'addebito arriva da solo alla scadenza. Il nome del fornitore si clicca e apre la sua scheda, come nei Flussi classici. La legenda sta sotto il foglio.

Sotto il foglio, dalla 1.94.0, due riquadri. CALENDARIO ENTRATE: le entrate attese in ordine di data con il progressivo; la data di ogni attesa è quella di scadenza finché non la si cambia con un clic sull'etichetta "attesa · gg/mm" (quando il cliente dice quando paga: l'etichetta diventa piena), le date passate sono in rosso. AGENDA · COSE DA FARE: il pallino accanto a ogni nota in Note2 dà una priorità alla nota — un clic bassa (verde), due media (ambra), tre alta (rosso), quattro la toglie — e la nota compare in agenda, ordinata per priorità e data; si aggiungono anche voci libere con priorità e data, da spuntare quando fatte, e la × le elimina.

I totali sono quelli del foglio: "standby incasso" = le entrate attese; "da pagare", "da pagare 1-5/11", "standby da pagare", "totale da pagare" (= da pagare + standby), "cassa+standby incassi-standby da pagare" (= saldo − da pagare − prossimi + attese − standby); sotto, "saldo dopo incassi e pagamenti" (= saldo − da pagare) e accanto lo stesso tolti anche i prossimi giorni. Le entrate arrivate NON si sommano: sono già nel saldo. "Salva fotografia" congela il foglio del giorno con una nota e lo mette fra le linguette sotto il foglio, come i fogli "1210" e "1510" di Excel: si riapre in sola lettura. In alto, sopra il foglio, il saldo in banca grande (si scrive lì se la banca non risponde) e i tre numeri che contano: da pagare, saldo dopo incassi e pagamenti, cassa con gli standby. Esporta CSV con la stessa griglia. I Flussi classici non cambiano.

Dalla 1.97.0 (richieste della proprietà del 02/11/2026) il foglio ha quattro cose in più. REALE: una colonna accanto al Saldo con "saldo + entranti del mese − da pagare − prossimi giorni", cioè quello che resta davvero; sotto il numero c'è il campo "acconti": se un cliente ha già versato un acconto sugli entranti, lo si scrive lì e viene tolto dal totale entrante (è già nel saldo). STANDBY DELLE ENTRATE (in soldoni: quello che non ci pagheranno mai): ogni attesa ha la pillola "⏸ Standby" accanto alla data; messa in standby finisce nel terzo blocco "Standby" della colonna Entrate, in fondo all'elenco degli entranti, resta in vista ma non conta né tra le entranti né nella cassa (↩ la rimette tra le entranti); il totale "entrate in standby" sta nella riga dei totali. STANDBY 2 delle uscite (quello che non pagheremo mai): una quarta colonna, "standby prolungato", per le spese parcheggiate a lungo: non entrano in "totale da pagare" né nella cassa. Le date delle attese portano anche l'anno ("attesa · 16/07/26").

Tre regole nuove sui numeri. Le righe fiscali sono tre: "Fiscale" (F24 e tutte le rateizzazioni, anche quelle dell'IVA), "IVA" (l'IVA corrente, che si parcheggia o si paga) e "Banca" (le rate di finanziamento), ognuna nella sua colonna per scadenza ma una sotto l'altra nel foglio, in quest'ordine. I RID/RiBa già scaduti (e le rate di finanziamento ad addebito già scadute) non stanno più tra le uscite: la banca li ha già presi e il saldo li ha già dentro; sotto il foglio una riga dice quanti sono e per quanto. Una fattura che scade l'ultimo giorno del mese vale come scadenza il primo del mese dopo (quindi va nei "prossimi giorni", non in "da pagare"); dalla 1.131.0 questo vale solo per i bonifici, RID e RiBa restano al loro giorno (vedi sotto).

Due comodità: il bottone "Uscite per" sopra il foglio raggruppa le spese per tipologia di costo (dalle fatture, poi dalla macrovoce del fornitore) o per cliente/appalto (ClienteRif, poi l'appalto del fornitore, gli stipendi per appalto), in sola lettura con l'elenco dei fornitori nel dettaglio; "fornitore" riporta al foglio normale. Il nome di una riga scritta a mano si cambia con un clic (così "Stipendi iMile" è diventata "Acconto per DR Logistics (Aldo)"). Il foglio scorre dentro la sua cornice con le testate fisse.

Dalla 1.98.0 (richieste di Simone del 04/11/2026) i nomi del foglio sono link, come nella vista classica: il cliente di un'entrata (attesa o già in banca) apre la scheda con le sue fatture aperte (numero, data, scadenza con la regola di fine mese, importo, residuo, stato Aruba, giorni di ritardo); il fornitore di un'uscita apre la scheda fornitore dei Flussi, anche dalla lista "oltre il limite" e dagli addebitati; con "Uscite per" tipologia o cliente, il nome del gruppo apre l'elenco dei fornitori dentro, ognuno cliccabile. Le entrate attese stanno su UNA RIGA PER CLIENTE E SCADENZA: le fatture dello stesso cliente con la stessa data restano insieme, quelle con date diverse vanno su righe diverse (standby, nota e data scelta sulla vecchia riga unica si ereditano). Sulle uscite, accanto al nome del fornitore, il foglietto mostra al passaggio il promemoria scritto nella sua scheda (cosa fa davvero, regole da ricordare); nel dettaglio della riga c'è anche la causale scritta su ogni fattura.

UN "+" PER CLIENTE (1.104.0, Simone 10/11/2026: "unire i clienti, ad esempio mettendo un + per cliente"). Tra gli entranti ogni cliente con più fatture attese sta su una riga sola: totale, "dal" prima scadenza, numero di fatture, e il "+" davanti al nome che apre le singole fatture (una per scadenza, con importo, data attesa, standby e × come prima); il "−" le richiude. Le decisioni (standby, nota, data) si prendono sulle singole fatture; la riga del cliente è solo la somma. L'apertura non si salva: al ricaricamento tutto richiuso.

SPOSTARE CON LA FRECCIA SI PUÒ ANNULLARE (1.133.1, Simone 21/12/2026: una riga delle uscite era tornata tra quelle da pagare e nessuno sapeva di averla spostata). Nelle caselle vuote di una riga delle uscite c'è una freccia che compare passandoci sopra: un clic sposta tutta la riga in quella colonna, senza chiedere conferma. È comodo, ma basta un clic sbagliato per togliere una riga dallo Standby. Ora, subito dopo lo spostamento, in alto a destra compare per otto secondi un avviso col nome della riga e la colonna dove è andata, con il pulsante "Annulla": un clic e la riga torna dov'era, nella colonna di prima e, se era divisa tra più colonne, con la divisione di prima. L'annulla rimette solo la colonna: nota, priorità e importo restano come sono, e le altre righe non vengono toccate. Se la stessa riga si sposta due volte di fila resta un avviso solo, quello dell'ultimo spostamento. Passati gli otto secondi la riga si rimette a mano con la freccia, come sempre. Nel registro delle modifiche restano tutte e due le voci, lo spostamento e il ritorno, con l'ora e l'utente. Il registro dice con quale utente è stata fatta una modifica, non quale persona: se più persone entrano con lo stesso utente, non le distingue.

DIVIDERE UNA RIGA TRA LE COLONNE (1.132.0, Simone 21/12/2026: "dammi la possibilità nella stessa riga di mettere importi da pagare subito, dal 1 al 15, stand by e stand by2, così posso suddividerli"). Passando col mouse su una riga delle uscite, accanto al nome compare il pulsante "÷". Un clic apre quattro caselle sulla riga, una per colonna: Uscite, 1-N del mese dopo, Standby, Standby 2. In ognuna si scrive quanto va lì. Accanto al nome si leggono il totale della riga e quanto resta ancora da mettere; lo stesso resto compare in grigio nelle caselle vuote, e Invio lo mette nella casella dove si è. Esempio: fattura da 18.029,26, si scrive 8.000 nelle Uscite, ci si sposta su 1-15 gennaio e si preme Invio: ci finiscono 10.029,26. "Salva" (o di nuovo Invio) registra; "Annulla" o Esc lascia tutto com'era. Si salva solo se la somma delle colonne fa il totale della riga: altrimenti il foglio dice quanto manca o quanto c'è in più.

COME SI VEDE UNA RIGA DIVISA. Resta una riga sola, con un importo in ogni colonna scelta, l'etichetta azzurra "divisa" e il totale accanto al nome. I totali in alto contano ogni parte nella sua colonna. Un clic su uno degli importi riapre le caselle. Con "Ordine uscite: per colonna" ogni parte sta nel blocco della sua colonna, con la stessa etichetta. Nota, priorità e × valgono per la riga intera.

RIUNIRE. La freccia su una colonna vuota della riga ("Sposta qui tutto l'importo") rimette tutto in quella colonna. Oppure si aprono le caselle e si scrive l'intero importo in una sola.

SE IL TOTALE CAMBIA DOPO. La divisione è scritta in euro, non in percentuale. Se arriva un'altra fattura dello stesso fornitore, la differenza va nella colonna dove la riga starebbe da sola. Se una parte viene pagata, si toglie dalla colonna più vicina: prima Uscite, poi 1-N, Standby, Standby 2; chi ha diviso "8.000 subito e il resto a gennaio" e paga gli 8.000 ritrova il resto a gennaio. In tutti e due i casi la riga porta l'etichetta gialla "da rivedere", con scritto com'era il totale e com'è ora. Passato il mese, la parte messa in "1-N del mese dopo" diventa "Uscite": quel periodo è arrivato. La divisione segue il fornitore quando la fattura scivola da una colonna all'altra, come lo standby e la nota.

COSA NON SI DIVIDE. Le entrate, i RID e le RiBa (escono da soli alla scadenza) e le righe delle viste raggruppate per tipologia o per cliente. La divisione finisce nel Registro modifiche, colonna per colonna, e nelle fotografie.

LE RIGHE A MANO SI CAMBIANO SUL FOGLIO (1.131.1, Simone 21/12/2026: "queste manuale dammi la possibilità di modificarlo direttamente su portale"). Una riga scritta a mano, quella con la pillola MANUALE, si cambia tutta dalla sua riga: clic sul numero per l'importo, clic sul nome per rinominarla, clic su "attesa" per la data (sulle entrate), la × a bordo riga per eliminarla; sulle uscite le frecce la spostano di colonna. Fino alla 1.131.0 due righe a mano con lo stesso nome finivano chiuse sotto una riga sola col totale e il "+", e quel totale non si poteva toccare: caso vero, i due acconti Postadoc letti come 35.000 non cliccabili. Ora le righe a mano non si chiudono più sotto un totale: restano una sotto l'altra, ognuna modificabile. I clienti con più fatture restano col loro "+" come prima. ENTRATA A MANO CON LA DATA LONTANA (Simone 21/12/2026: "entrante da Galileo al 27 Febbraio"): un'entrata a mano segue la sua data come le fatture. Entro fine mese sta tra gli Entranti; dopo la fine del mese ma dentro il periodo sta tra gli Incassi del periodo; oltre il periodo sta nel blocco delle fatture future, in fondo alle entrate, fuori dal conto e dal Reale. Prima finiva comunque tra gli Incassi del periodo e gonfiava il Reale con soldi che arrivano dopo. Per farla contare basta scriverle una data dentro il periodo.

IL REGISTRO DELLE MODIFICHE (1.131.0, Simone 18/12/2026: "hanno fatto un sacco di roba manuale, se non li aggiorni io non ci capisco più nulla"). Sotto il foglio, dopo la legenda, c'è la riga "Registro modifiche" col numero delle modifiche registrate e l'ultimo salvataggio. Un clic la apre. Dentro c'è una riga per ogni cosa cambiata, dalla più recente: quando, chi, quale riga, che cosa, com'era prima e com'è dopo. Si registrano: l'importo corretto a mano (accanto a quello di prima si legge "calcolato" quando era il numero del programma), lo spostamento di colonna, lo Standby 2 delle entrate, le note, la data e la priorità, le righe tolte dal foglio e rimesse, le righe a mano aggiunte, cambiate ed eliminate, l'acconto di "Entra ora", gli acconti già in banca, il saldo scritto a mano, il periodo dopo la fine del mese, le fotografie salvate ed eliminate, gli agganci in banca e le compensazioni rifiutati. La casella in alto cerca per riga o per persona. Il registro lo scrive il server confrontando il foglio di prima con quello che arriva: non dipende dalla pagina di chi salva e nessuno lo può ritoccare. Tiene le ultime 600 modifiche. Parte con la 1.131.0: quello che è stato cambiato prima non c'è. Non si vede nello schermo TV, nelle fotografie e in stampa.

LA STIMA DICE QUANDO ARRIVA L'ADDEBITO (1.131.0, Simone 18/12/2026: "mi dicono che i rid che sono passati non erano aggiornati"). Il 17/12/2026 le due righe di stima dei carburanti sono state azzerate a mano. Dicevano solo "fattura attesa il 15/12" e sono state prese per il RID del 15/12, appena uscito dalla banca. Erano invece l'addebito di fine mese, quello della fattura che doveva ancora arrivare. Ora accanto al nome la riga di stima dice due cose: quando è previsto l'addebito e qual è l'ultimo che la banca ha già preso da quel fornitore, con data e importo. Esempio: "addebito previsto il 30/12 · ultimo in banca il 15/12: 15.146,38". Se l'ultimo in banca è di ieri, il RID appena passato è quello e la riga è il prossimo.

LA STIMA RESTA FINO AL GIORNO DELL'ADDEBITO (1.133.3, Simone 22/12/2026: "ma i 15000 enilive che passano il 30/12"). La stima di una fattura ricorrente resta nel foglio finché succede una di queste due cose. Arriva la fattura vera: entra lei, con la sua scadenza, e la stima di quella data sparisce. Oppure arriva il giorno dell'addebito: quel giorno la stima esce, come ogni RID, e l'uscita si vede in banca. Non esce più quando passa il giorno in cui la fattura era attesa. Se quel giorno è passato e la fattura non c'è, la riga lo dice accanto al nome: "fattura del 15/12 non ancora arrivata · addebito previsto il 30/12". Caso vero: con la regola della 1.131.0 ("passato il giorno della stima, la stima va a zero") la stima Enilive di metà dicembre era uscita dal foglio il 16/12. La fattura non era ancora arrivata e l'addebito del 30/12, circa 15.000, non stava più da nessuna parte. Da sapere: se su una riga di stima è rimasto un importo scritto a mano, anche zero, vale quello finché non lo si cambia. Per tornare al calcolo basta riscrivere l'importo calcolato, che si legge fermandosi col mouse sul numero.

RID E RIBA DI FINE MESE RESTANO NEL MESE (1.131.0, Simone 21/12/2026: "perché la riba me le dà dal 1 al 15 gennaio quando la riba scade il 31/12?"). La regola "scade l'ultimo giorno del mese, si paga il primo del mese dopo" vale per i bonifici. Un RID o una RiBa la banca li prende il giorno scritto. Quindi una RiBa che scade il 31/12 sta tra le Uscite di dicembre e non nel periodo 1-15 gennaio, e dal 31/12 passa tra i "RID/RiBa già scaduti". Caso vero del 21/12/2026: la RiBa di Califano Carrelli (4.048,39) e il RID di Kion (4.599,40), tutti e due al 31/12, stavano nel periodo 1-15 gennaio: 8.647,79 in tutto. Gli addebiti con scadenza scritta al primo del mese restano dove sono. I bonifici di fine mese restano al primo del mese dopo.

ADDEBITI CHE LA BANCA SCRIVE CON UN ALTRO NOME (1.131.0). Una fattura esce dalle uscite quando in banca c'è un pagamento dello stesso fornitore e dello stesso importo. Tre addebiti non venivano riconosciuti per via del nome. I carburanti: la banca scrive "Eni Spa", le fatture sono di Enilive. TIM: un nome di tre lettere veniva scartato. CON.S.A.T.: la sigla coi punti si perdeva e restava solo "consorzio". Ora Enilive si legge come Eni. Le sigle coi punti si leggono anche come una parola sola. Un nome corto vale se è tutto il nome, da una parte e dall'altra: "TIM SPA" con "tim spa" sì, "PARK SRL" con "park hotel srl" no. Serve sempre l'importo uguale al centesimo. Vale per la Cassa e per la pagina "Da correggere su Aruba". Le regole di prima restano tutte: quello che combaciava combacia ancora. Il riconoscimento degli incassi dei clienti non cambia.

IL FOGLIO DEGLI STIPENDI COMPILATO A METÀ (1.129.0, Simone 11/12/2026: "aggiungi la protezione"). Il foglio del mese di "Stipendi Dr" si compila un po' alla volta, appalto per appalto. Letto a metà, la Cassa contava solo le righe già scritte. Caso vero dell'11/12/2026: col foglio di novembre fermo a 4 righe su 94, gli stipendi di novembre sarebbero scesi da 74.521,74 a 7.600,00 e la stima di dicembre a 8.234,50. Ora vale questa regola, solo per l'ultimo mese caricato: in un appalto dove le righe senza importo sono più di quelle compilate, chi non ha ancora l'importo resta stimato con la media dei suoi ultimi due netti. La stima sta su una riga a parte, col nome dell'appalto e la scritta "senza importo nel foglio", accanto alla riga vera, e pesa anche nella stima dei mesi dopo. Quando le righe compilate dell'appalto diventano la maggioranza, la riga della stima sparisce da sola. Contano solo le persone pagate il mese prima e gli appalti non chiusi. La cella vuota vuol dire da compilare. Lo zero scritto vuol dire che quel mese la persona non prende niente, e non viene stimata. Sui fogli completi qualche riga vuota resta sempre, e non cambia niente. La regola vale per la Cassa proprietà: la riga Stipendi dei Flussi classici prende ancora il totale del foglio com'è.

IL TFR NON SI CONTA DUE VOLTE (1.129.0, 11/12/2026). Nel foglio di "Stipendi Dr" il saldo ora comprende già il TFR: stipendio più TFR, meno anticipo e addebito. La Cassa sommava anche la colonna TFR e lo contava due volte: sul foglio di novembre 2026 erano 6.292,43 in più. Ora il portale lo capisce riga per riga dai conti. Se il saldo torna col TFR dentro, la riga del TFR prende la parte del saldo che lo copre e la riga degli stipendi prende il resto. Se il saldo torna senza il TFR, o è scritto a mano, vale la regola di prima e il TFR è in più. Quando l'anticipo copre anche il TFR e il saldo è a zero, il TFR è versato: esce dalla Cassa e dal resto da liquidare anche senza la spunta Pagato. Nella scheda Stipendi il riquadro del mese scrive "di cui TFR da liquidare" quando è dentro al saldo, e "+ TFR da liquidare" quando è in più.

IL PRIMO MESE DI UN APPALTO NUOVO È PARZIALE (1.129.1, Simone 11/12/2026: "è un mese parziale, quello di novembre"). La stima degli stipendi dei mesi non ancora caricati è la media degli ultimi due netti di ogni persona. Per un appalto appena partito non funziona: iMile è cominciato a novembre 2026, nel foglio di novembre vale 9.715,00 e la stima di dicembre usciva uguale. Ora il portale sa che novembre 2026 per iMile è un mese parziale e non lo usa come base. Finché novembre è l'ultimo mese caricato, iMile si stima col suo mese pieno: 20.320,00 su 16 persone, il conto dato dalla direzione sulle ore del mese, la paga oraria e gli straordinari previsti. Sulla riga della Cassa c'è scritto "mese pieno". Quando arriva il foglio di dicembre, la stima di gennaio si fa su dicembre da solo, senza la media con novembre. Dal foglio di gennaio in poi torna la media di sempre e la regola non pesa più. Vale anche per il foglio compilato a metà: se nel foglio di dicembre gli iMile senza importo sono la maggioranza, ognuno vale la sua parte del mese pieno, 1.270,00. Se il conto del mese pieno cambia, va cambiato nel portale: basta dirlo. La riga si corregge a mano come tutte le altre, ma la correzione a mano resta attaccata anche alla riga vera del mese: quando arriva il foglio va tolta, riscrivendo l'importo d'origine.

POSTA DOC MAGAZZINO APERTO FINO A DICEMBRE (1.129.1, Simone 11/12/2026: "per ora fino al 31/12"). L'appalto Posta Doc è chiuso con settembre 2026 e la stima non lo conta più. Tre persone del Magazzino però restano fino al 31/12: nel foglio di novembre hanno ancora lo stipendio. Ora la chiusura guarda il nome più preciso: "Posta Doc Magazzino" è aperto fino a dicembre 2026, il resto di Posta Doc resta chiuso a settembre. La Cassa quindi stima il Magazzino anche per dicembre, con la media di ottobre e novembre, e da gennaio non lo stima più. Se la data si sposta ancora, va cambiata nel portale.

LE SCADENZE FISCALI SI SPOSTANO UNA PER UNA (1.129.0, Simone 11/12/2026: "metti in stand by del fiscale per questo mese irap, redditi e tassazione sugli utili", "rendimele anche separabili manualmente"). La riga Fiscale, e così IVA e Banca, si spostava solo tutta insieme. Ora un clic sul nome della riga apre la finestra con le sue scadenze e, per ognuna, tre pulsanti: "Con le altre", "Standby" e "Standby 2". Standby o Standby 2 toglie la scadenza dalla riga e la mette su una riga a parte del foglio, col nome "Fiscale · IRAP ANNUALE", nella colonna scelta: la riga del gruppo scende della stessa cifra e il totale dello standby sale. "Con le altre" la riporta nella riga, e cancella la nota e l'importo scritti su quella riga a parte. Per spostarne più insieme si spuntano e si usano i pulsanti in cima. In cima alla finestra tre riquadri dicono quante scadenze e quanti euro stanno con le altre, in Standby e in Standby 2. La riga a parte è una riga come le altre: si sposta con le frecce, prende nota e priorità, e un clic sul suo nome riapre la stessa finestra. La finestra mostra sempre tutta la famiglia dello stesso periodo, cioè le scadenze di questo mese insieme e quelle di 1-N insieme, comprese quelle già spostate. La decisione è legata a voce, anno, periodo e data di pagamento della scadenza. Se nel file dello scadenzario cambia l'importo, la scadenza resta dov'è con la cifra nuova. Se cambia la data, per il portale è un'altra scadenza e torna con le altre. Quando viene segnata pagata esce dal foglio. Due scadenze con lo stesso nome e la stessa data si spostano una per una (caso vero: due "IVA II TRIMESTRE" al 31/12/2026). Se la riga del gruppo ha l'importo scritto a mano, la finestra lo dice in fondo. Caso vero dell'11/12/2026: Redditi annuale 10.317,20, Tassazione utili annuale 1.882,51 e IRAP annuale 1.191,59, in tutto 13.391,30 sui 51.139,88 di dicembre. Nella stessa versione l'appalto MS Express è chiuso con ottobre 2026 (Simone 11/12/2026: "ms stipendi da novembre non ci sono più"): da novembre la stima degli stipendi non lo conta più.

LA SPUNTA PAGATO SUL TFR (1.127.2, Simone 04/12/2026: "spunta pagato sui tfr di ottobre"). Nella scheda Stipendi il riquadro "TFR da liquidare" ha ora la colonna Pagato, una spunta per persona, e in testa dice quanti sono pagati e quanto resta da pagare. È la stessa spunta Pagato della tabella: vale per tutto il mese della persona, stipendio e TFR insieme, quindi chi ha anche un saldo ancora da pagare si spunta solo quando è pagato tutto. Chi ha una riga nella tabella si accende anche lì. Chi non ce l'ha, per esempio un cessato che non è più nel file dei costi, prima non si poteva spuntare da nessuna parte e il suo TFR restava nella Cassa proprietà: ora si spunta dal riquadro. Seconda cosa: la spunta vale anche quando lo stesso nome è scritto in due modi nei due file. La spunta si salva col nome del file dei costi, la Cassa leggeva il nome di "Stipendi Dr" e i due non si trovavano. Caso vero: una persona scritta ANNA MARIA nei costi e ANNAMARIA in "Stipendi Dr", riga spuntata e TFR ancora tra le uscite. Ora la Cassa proprietà e i Flussi usano lo stesso abbinamento dei nomi che la scheda Stipendi usa per mostrare il netto sulla riga: prima il nome identico, altrimenti i pezzi del nome in ordine libero, e se il nome somiglia a due persone non si abbina a nessuna. Controllo fatto il 04/12/2026: i 18 TFR di ottobre, 5.167,33 in tutto, 16 di Posta Doc Magazzino per 4.619,99 e 2 di Posta Doc Colleferro per 547,34, sono usciti dal conto il 03/12/2026 con 18 bonifici degli stessi importi. Le 18 persone avevano solo il TFR, niente stipendio di ottobre.

LE DECISIONI SEGUONO LA RIGA QUANDO CAMBIA IL MESE (1.127.1, Simone 04/12/2026: "mi dà SG Logistics e Innovative in entranti ma non è vero, c'è un miscuglio tra standby e standby 2"). Le decisioni prese sulle entrate attese (Standby 2, nota, data scritta a mano, priorità) erano salvate insieme al mese. Il 1° dicembre il foglio non ha più ritrovato quelle di novembre: 15 clienti messi nello Standby 2 sono tornati tra gli entranti, 52 righe per 1.022.130,95 (SG Logistics 500.283,45, Vally Trasporti 173.872,61, SAI Transport 107.081,40, VID 72.082,34, Global Multiservizi 63.350,00, Innovative 55.340,85 e altri), e la data 5/12 scritta su Ceva è sparita. Ora una decisione vale finché non la si cambia: al cambio del mese il foglio la riporta da solo sul mese nuovo, senza rifare nulla a mano. Non passano al mese nuovo l'importo corretto a mano, che era quello annunciato per quel mese, e la × che toglie una riga dal foglio: la riga torna visibile col suo importo vero. Lo stesso vale per le uscite. Lì la decisione era legata alla colonna in cui la fattura cadeva da sola: quando col passare dei giorni una fattura scivolava da "oltre" a "1-N" a "Uscite", lo standby e la nota restavano indietro (il 04/12/2026: F.lli Chadid 28.029,26, Jungheinrich 2.976,80, Modyf 1.844,88). Ora la riga senza decisioni proprie riprende Standby, Standby 2, nota e priorità rimasti sulle colonne più lontane dello stesso fornitore, se lì non c'è più nessuna fattura. Se l'ultima scelta era stata di rimetterla tra le uscite, resta tra le uscite e riprende solo la nota. Alla prima modifica la riga fa sue quelle decisioni: tolto uno standby, non torna.

IL TFR DA LIQUIDARE (1.127.0, Simone 30/11/2026: "procedi", sulla proposta di far leggere al portale la colonna TFR). Dal foglio di ottobre 2026 il file "Stipendi Dr" ha una colonna TFR: è la liquidazione di chi ha chiuso il rapporto, in più rispetto al saldo dello stipendio. Prima il portale non la leggeva e quei soldi non arrivavano al foglio. Ora nelle uscite c'è una riga a parte per appalto, "TFR POSTA DOC MAGAZZINO ott 2026 · 16 dip.", accanto a quella degli stipendi dello stesso appalto. Si sposta, si mette in standby, si corregge e si toglie come le altre. La spunta Pagato messa su una persona nella scheda Stipendi toglie dal foglio sia il suo stipendio sia il suo TFR. Nella scheda Stipendi il riquadro "TFR da liquidare" elenca le persone e gli importi, e il totale è sotto il "Netto da pagare". Chi ha solo il TFR non finisce più tra i netti da chiarire. Il dato entra alla prossima lettura dei file: da sola, oppure col pulsante "Aggiorna dai file" della scheda Stipendi. La tredicesima NON è stimata: a dicembre 2025 e a gennaio 2026 sul conto non c'è stato un pagamento in più oltre agli stipendi del mese.

LA DATA DEL CLIENTE NON ANTICIPA LE FATTURE CHE SCADONO DOPO (1.126.1, Simone 20/11/2026: "il totale è 8776, le altre scadono dopo il 15/12"). Il 17/11/2026 su Ceva era stata scritta la data 5/12 per tutto il cliente ("Ceva ci paga il 5/12"). Quella data tirava al 5/12 tutte le sue fatture, anche la FPR 272/26 che scade il 18/12 e la FPR 320/26 che scade il 09/01/2027: negli incassi 1-15 dicembre Ceva faceva 9.225,67 invece di 8.776,37. Ora la data scritta sul cliente sposta solo le fatture già scadute o che scadono prima di quel giorno; quelle che scadono dopo tengono la loro scadenza e stanno nel blocco giusto, anche tra le fatture future. La data scritta sulla singola riga, dall'etichetta "attesa", vale sempre com'è scritta, anche quando anticipa.

DA INCASSARE, COMPENSAZIONE E NETTO SULLA RIGA (1.126.0, Simone 20/11/2026: "la compensazione mettila vicino, in maniera tale che so sempre qual è il totale da incassare reale e quello al netto della compensazione"). Sotto il nome di ogni cliente con una compensazione c'è scritto il conto, sempre in vista: "da incassare 97.696,88 − compensazione 12.000,00 = netto 85.696,88". Da incassare sono le sue fatture attese al lordo, compensazione è quello che gli dobbiamo noi e che si toglie, netto è quello che resta. Prima si leggeva solo passando il mouse sulla pillola "al netto". Il conto è della società intera, lo stesso del riquadro "Acconti e compensazioni": se la società ha righe in più blocchi, o un acconto, il numero grande della riga può essere diverso dal netto, ed è per questo che il netto è scritto. Aprendo il cliente col +, sulle singole fatture la pillola dice quanto è stato tolto da quella fattura ("al netto di 5.000,00").

FATTURE FUTURE, DOPO IL PERIODO (1.125.0, Simone 19/11/2026: "mi deve comparire un riquadro con le fatture future da incassare oltre data e oltre periodo aggiuntivo, quindi dal 15/12 in poi"). In fondo alle entrate, sotto lo Standby 2, c'è il blocco "Fatture future · dal 16/12 in poi, fuori dal conto" (il giorno segue quello che hai impostato in alto). Ci stanno le fatture attive aperte che scadono dopo il periodo: prima non si vedevano affatto. Un + per cliente apre le singole scadenze, come negli altri blocchi; il nome del cliente apre la scheda con le sue fatture. Sono FUORI DAL CONTO: non entrano negli entranti, né nel Reale, né nella Cassa. Il loro totale si legge nella testata del blocco, nella riga dei totali in alto e tra le voci "fuori dal conto". Non le toccano né gli acconti né le compensazioni: una società con un acconto ha nello Standby solo le fatture fino alla fine del periodo, quelle dopo restano tra le future. Il blocco dipende dalla data della riga. Scrivendo nell'etichetta "attesa" una data dentro il periodo, la fattura passa in Incassi 1-N e conta; scrivendo una data dopo il periodo su una fattura che c'era, passa tra le future e non conta più. Dalla scheda del cliente una fattura futura si può comunque mandare in Standby o in Standby 2. In stampa ed esportazione è una sezione a sé. Le fotografie salvate non le portano: fotografano il conto, e le future ne sono fuori.

NASCONDERE UN CLIENTE NON NASCONDE PIÙ LE SUE FATTURE NUOVE (1.125.0, Simone 19/11/2026: "perché Number 1 non compare tra le fatture da incassare nel periodo 1/15 dicembre? scade il 15/12"). Il 17/11/2026, per togliere dal foglio due fatture di Number 1 già pagate, era stato messo un "nascondi" su tutto il cliente per il mese. Quando il periodo è passato da 1-5 a 1-15 dicembre, quel segno ha nascosto anche la FPR 319/26 da 27.249,46 che scade il 15/12. Ora il "nascondi" vale solo per la riga su cui è messo (la × sulla riga): quello scritto sul cliente non si eredita più. Dalla chiave del cliente si ereditano ancora standby, nota e data. Le fatture già pagate non hanno più bisogno di essere nascoste a mano: le toglie il riconoscimento degli incassi dalla banca. ATTENZIONE: se a inizio novembre 2026, quando la riga era una sola per cliente, era stato nascosto un cliente intero, le sue fatture tornano nel foglio; quelle che non servono si tolgono di nuovo con la × sulla riga.

ACCONTO, NON PIÙ ACCORDO (1.124.0, Simone 19/11/2026: "L'accordo sarebbe un acconto, consideriamolo così"). Quello che scrivi nella colonna "Entra ora" è un ACCONTO: quanto il cliente paga adesso. Fino alla 1.123 il portale lo chiamava accordo. Ora la parola accordo resta solo per lo Standby, che è "in attesa di accordo": così le due cose non si confondono. Sono cambiate solo le parole: la pillola sulla riga dice "acconto", il riquadro sotto il foglio si chiama "Acconti e compensazioni", nel Resoconto le colonne sono "Acconto · entra ora" e "Residuo dopo l'acconto". Il campo che nel conto in alto si chiamava "acconti" ora si chiama "acconti già in banca": è un'altra cosa, sono i soldi già arrivati che scrivi a mano e che si tolgono dagli entranti. I conti non cambiano.

I BLOCCHI DELLE ENTRATE: COSA VOGLIONO DIRE (1.124.0, Simone 19/11/2026: "non mi schiacciare lo stand by con quelle da incassare in futuro. Ho bisogno che le standby siano considerate in attesa di accordo per poterle recuperare, le standby 2 considerate come perse. Poi ci deve essere una voce con incassi nel periodo che viene preso come riferimento anche dalle uscite"). GIÀ ENTRATE: in banca dal primo del mese, dentro il saldo. ENTRANTI: le attese entro la fine del mese, comprese quelle già scadute. INCASSI 1-N DEL MESE DOPO (per esempio "Incassi 1-15 dicembre"): le attese con la data dopo la fine del mese, fino al giorno che hai impostato in alto. È lo stesso periodo della colonna "1-N" delle uscite, e ha lo stesso colore: così entrate e uscite di quei giorni si leggono affiancate. STANDBY: in attesa di accordo, per poterle recuperare. Ci stanno il resto degli acconti scritti in "Entra ora" e le fatture che mandi in Standby una per una dalla scheda del cliente. Non è "da incassare in futuro": sono soldi che vanno ancora trattati. STANDBY 2: perse. COME SI CONTA. Entranti e Incassi 1-N entrano tutti e due nel conto in alto, alla voce "+ entranti": sotto quella voce una riga dice quanto di quel totale cade nel periodo 1-N. Standby e Standby 2 restano fuori dal conto. DA COSA DIPENDE IL BLOCCO. Dalla data della riga: la scadenza della fattura, oppure la data che scrivi tu nell'etichetta "attesa". Scrivendo una data di dicembre una riga passa da Entranti a Incassi 1-N, e viceversa. Una fattura che scade l'ultimo giorno del mese vale come il primo del mese dopo, quindi sta in Incassi 1-N. Cambiando il giorno in alto (da 1-5 a 1-15, per esempio) cambia insieme il periodo delle uscite e quello degli incassi. Nella stampa e nell'esportazione gli Incassi 1-N sono una sezione a sé.

UNIVEX SOTTO UN TOTALE SOLO (1.123.0, Simone 19/11/2026: "Univex uniscilo tutto sotto un unico Cliente Univex totale, si apre poi con il + e si vedono i clienti come ora"). Tra le entrate attese Univex Srl, Univex Freight, Univex Healthcare e Nolvex stanno sotto una riga sola, "Univex totale", con la somma di tutte e quattro e quante società ha dentro. Il + la apre e si vedono le società come prima, ognuna col suo + per le fatture, la sua casella "Entra ora" e i suoi pulsanti. Vale in ogni blocco delle entrate dove ci sono almeno due di quelle società: Entranti, Standby e Standby 2 hanno ognuno il suo "Univex totale". È solo il modo di mostrarle: acconti, compensazioni e scelta delle fatture restano della singola società, e i totali del foglio non cambiano. Con un filtro acceso sulle entrate il totale si apre da solo, così quello che cerchi non resta nascosto. Passando sul nome si leggono gli importi società per società.

LA LINEA TRA ENTRATE E USCITE (1.122.1, Simone 19/11/2026: "fammi una bella linea tra entrate e uscite, deve essere evidente"). Tra le tre colonne delle entrate e le colonne delle uscite c'è una fascia scura che corre per tutta l'altezza del foglio, intestazioni e riga dei totali comprese: resta al suo posto anche mentre si scorre.

SCEGLIERE LE FATTURE UNA PER UNA (1.122.0, Simone 19/11/2026: "devo poter selezionare per cliente quali fatture mettere in stand by e quali lasciare come entranti … solo alcune fatture per cliente"). Un clic sul nome del cliente nel foglio, o sul quadratino con le spunte accanto al nome, apre la scheda con tutte le sue fatture aperte. Per ogni fattura ci sono tre pulsanti: ENTRANTI (entra nel conto del mese), STANDBY (in attesa di accordo, da recuperare) e STANDBY 2 (persa). Quello acceso dice dove sta adesso. Per spostarne più insieme si spuntano le fatture a sinistra (la spunta in testa le prende tutte) e si usa uno dei tre pulsanti in alto, quelli con la freccia. In cima tre riquadri danno il totale di ogni blocco per quel cliente, e si aggiornano a ogni scelta. Nel foglio le fatture scelte fanno una riga loro nel blocco dove le hai messe, con l'etichetta "scelta": le altre dello stesso cliente restano tra le entranti, anche se scadono lo stesso giorno. Sulla riga "scelta" il pulsante ↩ Entranti le riporta tra le entranti, il pulsante ⏸ Standby 2 le sposta nello Standby 2. SE LA SOCIETÀ HA UN ACCONTO (1.124.2). In cima alla scheda compare un riquadro giallo: dice di quanto è l'acconto e ha il pulsante "Togli l'acconto". Finché c'è l'acconto, tra le entrate conta solo quello e tutte le altre fatture della società stanno nello Standby: nella scheda quelle fatture hanno acceso "Standby" con l'etichetta "per l'acconto", e il pulsante "Entranti" è spento. Per riportarle tra le entranti si toglie l'acconto: tornano ognuna nel suo blocco per data. Prima la scheda le mostrava come "Entranti" anche se nel foglio erano nello Standby, e premendo "Entranti" non succedeva nulla. REGOLE. Le fatture in standby non entrano nel conto del mese. L'acconto scritto in "Entra ora" e le compensazioni lavorano solo sulle fatture lasciate tra le entranti: la scheda lo ricorda in fondo quando c'è un acconto. La scelta è della singola fattura e resta finché non la cambi; quando la fattura viene incassata sparisce da sola. Una fattura che scade dopo la data fino a cui guarda il foglio è segnata "non ancora nel foglio": la scelta si può già fare, varrà quando ci entra. Lo standby di tutta la riga (il ⏸ sulla riga del foglio) funziona come prima. Se dalla scheda sposti una fattura di una riga messa in standby tutta insieme, quello standby si scioglie nelle singole fatture: quelle che non tocchi restano nello Standby 2, una per una.

GLI INCASSI GIÀ ARRIVATI IN BANCA (1.121.0, Simone 17 e 18/11/2026: "occhio che Number 1 è entrato", "prova a vedere se lo riconosce dai movimenti di banca"). Quando un cliente paga, il saldo della banca sale subito, ma la fattura resta tra le entrate attese finché l'incasso non viene registrato su Aruba: in quei giorni l'importo contava due volte. Ora il foglio guarda gli accrediti degli ultimi 45 giorni. Per ognuno cerca di chi è (dal nome del movimento) e quanto di quell'importo Aruba conosce già (gli incassi registrati per quel cliente da cinque giorni prima a trenta dopo). Quello che Aruba non conosce ancora viene tolto dalle fatture attese di quel cliente. DA QUALI FATTURE. Nell'ordine: quelle che hanno lo stesso importo dell'accredito, da sole o sommate; quelle citate nel bonifico col numero ("FPR 264/26"); quelle del mese citato ("Competenza Agosto 2026"); altrimenti dalla più vecchia. Esempi veri. Number 1 il 16/11/2026 ha mandato 19.316,07 citando la FPR 264/26: la 264/26 (18.751,23) esce per intero, della 271/26 (603,40) restano 38,56, che sono una loro fattura compensata. Univex Healthcare il 13/11/2026 ha mandato 69.192,30 per la "competenza agosto": si scalano dalle fatture del 31/08 (74.853,10 in tutto), non dalle più vecchie; restano 5.660,80, le compensazioni. DOVE SI VEDE. Sotto il foglio c'è la riga "Già incassate in banca, tolte dalle entrate attese": cliente, importo, data dell'accredito e numeri delle fatture; passando sopra si legge il criterio e la causale del bonifico. La × accanto dice "questo accredito non pagava queste fatture" e le rimette tra le entrate attese. Quando l'incasso viene registrato su Aruba la voce esce dall'elenco da sola. Nel riquadro "Acconti e compensazioni" la società porta l'etichetta verde "già in banca" con l'importo. PRUDENZA. Scalare "dalla più vecchia" è il criterio più debole, quindi vale solo se il nome del movimento è per intero quello del cliente ("postadoc srl"); con un'etichetta corta ("number") serve un appiglio: importo uguale, numero o mese citato. Se due società hanno lo stesso nome nel movimento, non si tocca nulla. Se il bonifico cita fatture che Aruba ha già chiuso, l'accredito è considerato registrato e non si scala altro. GLI ACCORDI. Un acconto scritto in "Entra ora" ora ricorda il giorno in cui è stato scritto. Quello che quella società manda in banca da quel giorno lo scala: acconto 12.000, arrivano 12.000, entra ora 0 e il resto delle fatture va nello Standby. Arrivano 5.000: ne devono entrare ancora 7.000. Conta l'accredito in banca, che Aruba lo sappia o no: il numero non cambia quando l'incasso viene registrato. Dal primo del mese dopo l'acconto riparte intero, perché vale ogni mese. Riscrivere l'importo fa ripartire il conto da quel giorno. Gli acconti scritti prima della 1.121.0 non hanno il giorno e non si scalano: per attivarli basta riscrivere l'importo. COSA NON FA. Non registra nulla su Aruba: l'incasso va comunque registrato lì. Non capisce un acconto scritto su un'altra società dello stesso gruppo (acconto su Univex Freight, bonifico da Univex Healthcare): quello si corregge a mano. Guarda solo gli ultimi 45 giorni: un accredito più vecchio mai registrato è una storia da sistemare in Finanze, "Da correggere su Aruba".

IL FISCALE SI AGGIORNA DA SOLO (1.120.0). Le righe Fiscale, IVA e Banca vengono dallo scadenzario di Sabrina, che ora il portale legge da solo dalla cartella condivisa "Fiscale" ogni volta che il file viene salvato: una scadenza segnata pagata nel file esce dalle uscite alla prima apertura della Cassa. Un clic sulla riga mostra in fondo da quale file vengono le scadenze e quando è stato letto. Vedi la voce "Lo scadenzario si aggiorna da solo dal file della cartella".

I TOTALI SEMPRE IN VISTA (1.119.1, Simone 17/11/2026: "falli scorrere insieme all'intestazione così rimangono sempre visibili anche scendendo con le varie entrate/uscite"). Sotto le intestazioni delle colonne c'è una riga con i totali che resta ferma mentre il foglio scorre. A sinistra, per le entrate, un riquadro per ogni blocco che ha voci: Già entrate, Entranti, Standby, Standby 2. A destra, per le uscite, il totale di ognuna delle quattro colonne: Uscite, 1-5 del mese dopo, Standby, Standby 2. Sono gli stessi numeri delle testate dei blocchi dentro il foglio, che restano al loro posto. Con un filtro acceso i totali sono quelli delle voci filtrate. Il pulsante + e − che richiude tutte le uscite ora sta in questa riga, accanto a "Totali uscite". La riga dei totali che prima era la prima delle uscite non c'è più: scorrendo spariva. Nel file esportato i totali restano come prima.

ACCORDI E COMPENSAZIONI, IL CONTO SOCIETÀ PER SOCIETÀ (1.119.0, Simone 16/11/2026: "quando metto un accordo deve ragionare sul movimento delle compensazioni e del debito residuo"). Sotto il foglio c'è il riquadro "Acconti e compensazioni": una riga per ogni società che ha un acconto scritto in "Entra ora" oppure una compensazione. Le colonne si leggono in fila, come un conto: FATTURE ATTESE (quelle con scadenza entro la data dei prossimi giorni, al lordo), meno COMPENSAZIONE (quello che le dobbiamo noi, tolto dalle sue fatture), uguale DEBITO RESIDUO; poi ENTRA ORA (l'acconto; senza acconto entra tutto il residuo) e RESTA DA INCASSARE (quello che va nello Standby delle entrate). Esempio del 16/11/2026: Postadoc ha fatture attese per 289.023,73, le dobbiamo 203.326,85, il debito residuo è 85.696,88; con l'acconto a 0,00 non entra nulla e restano 85.696,88 nello Standby. Univex Freight: 195.212,67 meno 173,85 fa 195.038,82; entrano 74.853,00, restano 120.185,82. L'ultima riga dà i totali: la colonna "Resta da incassare" è lo stesso numero del blocco Standby delle entrate. Prima le fatture coperte per intero da una compensazione uscivano dal foglio e si leggeva solo una riga di testo in fondo: adesso si vede da dove viene ogni numero. La × accanto alla compensazione la toglie dal conto (le fatture tornano al lordo), la freccia la rimette. L'etichetta gialla "le dobbiamo ancora" compare quando quello che dobbiamo alla società è più delle sue fatture attese: quella parte non trova da cosa scalarsi, resta fuori dal foglio e non è tra le uscite. Se l'acconto scritto è più alto del debito residuo entra il debito residuo, non di più, e accanto si legge l'acconto scritto. Un acconto rimasto senza fatture attese compare con "nessuna fattura attesa" e la × per toglierlo: altrimenti tornerebbe a valere da solo all'arrivo di fatture nuove. Nel foglio la pillola "al netto" ora compare anche sulla riga del cliente (non solo sulle singole fatture): passandoci sopra si legge tutta la catena. L'acconto si scrive sempre nella colonna "Entra ora" del foglio; il riquadro lo spiega soltanto. Lo stesso acconto compare nel Resoconto, tabella "Saldo per controparte".

ORDINE DELLE USCITE: DI NUOVO UNA LISTA SOLA (1.118.0, Simone 13/11/2026: "non ordinare più per uscite, data, standby, standby 2; quando sposta i movimenti non si devono riordinare automaticamente; l'ordine rimettilo come era prima"). Le uscite sono tornate come sono sempre state: UNA lista sola, in ordine di scadenza e poi di nome, qualunque sia la colonna in cui sta l'importo (Uscite, 1-5 del mese dopo, Standby, Standby 2). Spostando una voce da una colonna all'altra con le frecce l'importo cambia colonna ma la riga resta al suo posto: niente più salti in un altro blocco. In cima alle uscite c'è una riga sola coi totali delle quattro colonne e quante voci sono; il suo "−" richiude tutte le uscite, il "+" le riapre. I quattro blocchi della 1.110.0 (uscite imminenti in alto, poi 1-5 del mese dopo, standby, standby 2, ognuno col suo totale e richiudibile) non sono spariti: in alto, accanto a "Uscite per", c'è "Ordine uscite" con due pulsanti, "per scadenza" e "per colonna". "Per colonna" rimette i blocchi finché si resta sulla pagina; riaprendo la Cassa si riparte sempre da "per scadenza", perché l'ordine non si ricorda: chi apre la cassa la trova come l'ha sempre vista. Le ENTRATE non cambiano: restano nei loro blocchi (già entrate, entranti, standby, standby 2). L'export CSV del foglio segue l'ordine che si sta guardando; "Stampa / esporta voci" esce sempre sezione per sezione.

DUE STANDBY ANCHE PER LE ENTRATE (1.115.0, Simone 12/11/2026: "lo standby che c'è attualmente sarebbe lo standby 2, importi che non incasseremo mai; il nuovo standby sarà ciò che comunque riusciremo ad incassare in futuro"). Le entrate ora hanno due blocchi di standby, come le uscite. STANDBY · DA INCASSARE PIÙ AVANTI: è il resto degli acconti della colonna "Entra ora", cioè soldi veri che non entrano questo mese ma che incasseremo. Ci si arriva solo dalla colonna "Entra ora": scrivendo l'importo che entra (il resto delle fatture di quel cliente va lì da solo) oppure scrivendo 0 (ci vanno tutte). STANDBY 2 · NON LI INCASSEREMO: è lo standby di prima, con le stesse voci di prima: le entrate messe da parte a mano col pulsante, che ora si chiama "Standby 2". Sono scritte barrate; quelle dello Standby no. Su una riga dello Standby il pulsante "Standby 2" la sposta tra quelle perse, e l'acconto si ricalcola sulle altre fatture del cliente; "↩ Entranti" la riporta indietro. Nessuno dei due standby entra nel conto in alto: lo Standby ha il suo totale a parte nella banda (dalla 1.116.0), lo Standby 2 si legge sotto, in "Fuori dal conto". Lo stesso nei filtri (tendina del blocco), nell'export CSV e in "Stampa / esporta voci", dove le sezioni sono diventate otto. Nelle fotografie salvate prima di questa versione lo standby delle entrate compare tutto come Standby 2.

COMPENSAZIONI: MAI NUMERI NEGATIVI TRA LE ENTRATE (1.116.0, Simone 13/11/2026: "le compensazioni devono seguire l'entra ora e devono sparire dalla parte degli incassi, non ci devono essere numeri negativi"). Fino alla 1.115.0 ogni fornitore che paga in compensazione era una riga rossa negativa tra gli entranti, e il totale Entranti poteva andare sotto zero. Ora quelle righe non esistono più. Quello che dobbiamo a un cliente si toglie direttamente dalle SUE fatture attese, partendo dalla più vecchia: tra le entrate si legge già il netto. Una fattura coperta per intero dalla compensazione esce dal foglio (non porterà soldi); quella coperta in parte resta col netto e porta l'etichetta "al netto", col mouse si legge quanto è stato tolto. Viene prima degli acconti: l'importo scritto in "Entra ora" è al netto, e anche il resto che va nello Standby è al netto. Esempio: Number 1 deve 19.354,06 e noi gli dobbiamo 1.662,06: le sue fatture attese sommano 17.692,00; scrivendo 17.692,00 in Entra ora non resta nulla nello Standby. Il portale riconosce la stessa società anche se è scritta diversa tra fatture emesse e ricevute (spazi, punti, forma societaria); due società diverse restano diverse (Univex Srl non è Univex Freight Srl), a meno che "Entrate per gruppo" non le unisca. Non si toccano gli importi corretti a mano (sono già quello che ha detto il cliente) né le attese messe nello Standby 2. Sotto il foglio c'è la riga COMPENSAZIONE con l'elenco: per ogni fornitore l'importo e cosa ne è stato, "scalata" (tolta dalle fatture del cliente) oppure "fuori dal foglio" (il cliente non ha fatture attese da cui toglierla: non diventa mai un numero negativo). La × accanto a una voce la esclude (non si scala più), la freccia la rimette; il nome apre la scheda del fornitore. Le fatture di chi paga in compensazione restano fuori dalle uscite, come prima.

TOTALE STANDBY A PARTE (1.116.0, Simone 13/11/2026: "standby 1 come standby 2, magari per standby creiamo un totale a parte non sommato a niente"). Lo Standby delle entrate (quello che è in attesa di accordo) resta fuori dal conto, come lo Standby 2. In alto, dopo la Cassa, ha il suo riquadro tratteggiato "Standby · in attesa di accordo" col totale e la scritta "a parte, non sommato": non entra nel Reale né nella Cassa.

AVVISO "DATI NON CARICATI" (1.115.0, dopo l'incidente del 12/11/2026). Quel giorno, per qualche minuto, Microsoft 365 ha rifiutato le letture del portale per troppe richieste insieme: la Cassa è comparsa quasi vuota, senza entrate e col saldo a zero, e sembrava che le voci fossero sparite. Non era stato cancellato nulla. Da questa versione il portale lo dice: in testa ai Flussi e alla Cassa (anche nella vista TV) compare un riquadro rosso "Dati non caricati" con l'elenco di quello che non è arrivato (fatture emesse, fatture ricevute, movimenti di banca, regole, stipendi, scadenziario fiscale…) e il pulsante "Riprova", che rilegge solo quello che manca. Il portale riprova anche da solo, due volte, dopo mezzo minuto e dopo un altro minuto. Se la lettura fallisce mentre la pagina è già aperta, quello che era a schermo resta. Se non si legge il foglio salvato della Cassa, al posto del foglio c'è l'avviso "Foglio della cassa non caricato" con "Riprova": così non si lavora su un foglio vuoto. Se non si legge il saldo, la scritta sotto il saldo diventa rossa, con "Riprova" accanto. COSA FARE quando compare: aspettare un minuto e premere Riprova, una volta; ricaricare la pagina a raffica peggiora, perché sono altre richieste.

ACCORDI SUGLI ENTRANTI: LA COLONNA "ENTRA ORA" (1.114.0,Simone 12/11/2026: "abbiamo accordi per avere solo acconti, o pagamenti futuri"). Tra le entrate c'è la colonna "Entra ora". Sulla riga di un cliente che deve pagare (se ha più fatture, sulla riga col "+") si scrive quanto entra davvero: un acconto, la rata del mese. Esempio: Posta Doc deve 500.000 ma ne dà 20.000 al mese; si scrive 20.000 e nel blocco Entranti resta una riga sola, "Posta Doc" con l'etichetta ACCORDO e 20.000, mentre le sue fatture passano da sole nel blocco Standby con il resto (480.000). L'acconto si scala dalle fatture più vecchie: quelle coperte per intero non compaiono più, sono dentro la riga dell'acconto; quella coperta in parte compare in standby col residuo. Tra gli entranti, nel conto in alto e nel Reale conta solo l'importo dell'acconto. Scrivendo 0 non entra nulla e tutte le fatture di quel cliente vanno in standby (per i pagamenti rimandati); svuotando la casella l'acconto si toglie e torna tutto com'era. L'acconto è per cliente e vale ogni mese, finché non lo si toglie: il mese dopo ripropone gli stessi 20.000. Se l'importo scritto copre tutto quello che il cliente deve, non cambia nulla. Le fatture già messe in standby a mano restano dove sono. Con "Entrate per gruppo" l'acconto è del gruppo. Sulla riga dell'acconto resta la data attesa; lo standby e la × non servono: per toglierlo si svuota la casella.

GIÀ PAGATE IN BANCA (1.113.0, Simone 12/11/2026). Una fattura passiva ancora aperta su Aruba ma col pagamento già uscito dal conto (stesso fornitore, stesso importo, dopo la data fattura) non è più un'uscita: il saldo è già sceso. Esce da sola dal foglio e compare nella riga sotto, "Già pagate in banca, fuori dalle uscite", finché Aruba non la chiude; la × rimette tra le uscite una fattura agganciata per sbaglio. L'elenco completo, con cosa fare su Aruba, è in Finanze → "Da correggere su Aruba" (vedi la voce del manuale con lo stesso nome). Le fatture pagate con la carta si chiudono dalla scheda fornitore, colonna "Carta".

SCHERMO TV E FOGLIO CHE NON SI TAGLIA (1.112.0, Simone 12/11/2026: "ottimizza la vista per la tv, me la taglia sempre a destra"). Due cose. PRIMA: il foglio ora si adatta da solo alla larghezza. Se è più largo dello spazio che ha (schermo piccolo, menù aperto, tanti pulsanti sulle righe) si rimpicciolisce quanto basta per starci tutto, senza più la parte destra nascosta; solo sotto il 75% della grandezza, dove non si leggerebbe, resta la barra di scorrimento. SECONDA: in alto a destra c'è il pulsante "Schermo TV", pensato per la TV della sala riunioni. Apre la cassa a tutto schermo, senza il menù di sinistra né la testata del portale, e la disegna sempre alla stessa larghezza per poi portarla a quella dello schermo: su una TV grande i numeri diventano più grandi, su uno schermo stretto più piccoli, ma non resta mai tagliata. Dalla 1.113.1 nella vista TV si lavora come sempre: si spostano le voci tra le colonne, si correggono gli importi, si mettono gli standby (nella 1.112.0 la vista partiva in sola lettura e sembrava bloccata). Accanto a "Esci dalla TV" c'è la spunta "modifica", accesa: togliendola la vista diventa in sola lettura, senza i pulsanti di lavoro (frecce, standby, ×, riga per aggiungere), per un foglio più pulito da mostrare; restano i filtri, i "+" e i "−" dei blocchi, i link sui nomi e la stampa. Si esce con "Esci dalla TV" o col tasto Esc. Il pulsante prova anche a mettere il browser a schermo intero: se il browser non lo concede, la vista TV funziona lo stesso.

SCHEDA FORNITORE, CAUSALE INTERA (1.112.0, Simone 12/11/2026: "la causale viene tagliata, la voglio vedere tutta"). Nella scheda fornitore (clic sul nome di un fornitore, dal foglio o dai Flussi) la colonna "Causale in fattura" dell'elenco delle fatture aperte non è più troncata: il testo va a capo e si legge per intero. Per farle posto la scheda è più larga e l'elenco delle fatture più alto.

ALTRE SPESE ANCHE NEL FOGLIO (1.111.0, Simone 12/11/2026: "sposta altre spese anche su cassa proprietà, con il + per vedere da cosa è composto"). Tra le uscite c'è la riga "Altre spese", con l'etichetta STIMA: è la stessa stima della vista classica dei Flussi, cioè le spese che non passano dalle fatture (trasferte, acquisti, pranzi, commissioni, multe, prelievi…), calcolate sulla media degli ultimi due mesi pieni, con le stesse tipologie accese o spente nel pannello "Altre spese" dei Flussi. Nel foglio però conta solo quello che deve ANCORA uscire, perché quanto è già uscito nel mese è già dentro il saldo: una riga nelle Uscite imminenti per i giorni che restano del mese (media × giorni che restano / giorni del mese) e una nella seconda colonna per i primi giorni del mese dopo, fino al limite. Il "+" davanti al nome apre le tipologie che la compongono, ognuna col suo importo, la media mensile e quanto è già uscito nel mese; il "−" le richiude. I costi fissi (affitti e simili) NON sono qui dentro: nel foglio hanno già le loro righe, per questo il numero è più basso di quello della vista classica, che li comprende. L'importo si può correggere a mano come le altre stime, e la riga si può spostare in standby o togliere con la ×. Attenzione ai doppioni: se una spesa è già scritta a mano nel foglio (per esempio la carta), va spenta quella tipologia nel pannello dei Flussi oppure tolta la riga manuale. Nelle fotografie salvate la riga resta col suo totale, senza il dettaglio.

LETTURA PULITA: BLOCCHI RICHIUDIBILI E IL CONTO IN FILA (1.110.0, Simone 11/11/2026: "dobbiamo pulire la lettura"). Il foglio ora è fatto di BLOCCHI, a sinistra e a destra, ognuno con la sua testata colorata che porta il nome, quante voci ha sotto e la loro somma. ENTRATE: Già entrate, Entranti, Standby. USCITE: Uscite imminenti (in alto), Uscite 1-5 del mese dopo, Standby, Standby 2; dentro ogni blocco le voci restano in ordine di scadenza. Davanti a ogni testata c'è il "−" che richiude il blocco (resta la testata col totale) e il "+" che lo riapre; nella barra dei filtri, a destra, "apri tutti" e "chiudi tutti". Con tutto chiuso il foglio diventa un riepilogo di otto righe. I blocchi richiusi li ricorda il browser (è una preferenza di chi guarda, non cambia per gli altri); i blocchi senza voci non compaiono; se si accende un filtro, i blocchi di quel lato si aprono da soli per non nascondere quello che si cerca. Spostando un'uscita in un'altra colonna con la freccia, la riga passa nel blocco di quella colonna. LE SOMME: sono le stesse di prima, con le stesse formule, ma dette una volta sola. La testata di ogni blocco è la somma delle sue voci. In alto, accanto al saldo in banca, c'è il conto in fila: saldo − uscite imminenti = saldo dopo le uscite imminenti; − uscite 1-5 del mese dopo = saldo dopo quelle uscite; + entranti (meno gli acconti scritti lì sotto) = REALE; − standby uscite = CASSA. Sotto, "Fuori dal conto": standby entrate, standby 2 uscite e le entrate già arrivate nel mese (che sono già dentro il saldo). Per questo sono sparite dal foglio le colonne Saldo e Reale, la prima riga col "totale entrate" e le righe dei totali in fondo: ripetevano numeri che ora si leggono nelle testate e nel conto in alto, e il foglio è più stretto. L'export CSV del foglio intero segue la stessa forma (blocchi, poi il conto in fila).

STAMPA ED EXPORT DELLE VOCI (1.109.0, Simone 11/11/2026). In alto a destra, accanto a "Esporta CSV" e "Stampa" del foglio intero, c'è "Stampa / esporta voci": apre l'elenco delle sette sezioni del foglio, ognuna col numero di voci e il totale: 1) Uscite imminenti (la colonna Uscite), 2) Uscite della seconda colonna (1-5 del mese dopo), 3) Entrati (già in banca), 4) Entranti, 5) Standby entrate, 6) Standby uscite, 7) Standby 2 uscite. Accanto a ogni sezione ci sono due pulsanti: la freccia esporta il CSV (si apre in Excel: sezione, voce, dettaglio, data, importo, tipologia, cliente/appalto, priorità, nota, e in fondo il totale); la stampante apre la sezione in una finestra sua, pronta da stampare, con intestazione, data, voci in ordine di data e totale (dal riquadro di stampa si sceglie "Salva come PDF" per avere il PDF). In fondo all'elenco, "Tutte le sezioni insieme" fa lo stesso con tutte le sezioni una dopo l'altra. Se i filtri del foglio sono accesi, escono solo le voci filtrate e la stampa lo scrive nell'intestazione: per avere tutto, togliere prima i filtri. Le uscite escono sempre fornitore per fornitore, anche quando il foglio è raggruppato per tipologia o per cliente. Se la finestra di stampa non si apre, il browser sta bloccando i popup: consentirli per il portale.

FILTRI E BARRA IN ALTO (1.107.0, Simone 11/11/2026). Sopra il foglio c'è la barra dei filtri, in due gruppi. ENTRATE: una casella di ricerca (cliente, numero di fattura, importo, nota) e la tendina del blocco (già entrate, entranti, standby). USCITE: una casella di ricerca (fornitore, voce, causale, importo, nota), i quattro pulsanti delle colonne (Uscite, 1-5 del mese dopo, Standby, Standby 2: si accendono una o più), le tendine della tipologia e del cliente/appalto, quella della priorità e la spunta "solo con nota". I filtri si sommano; più parole nella ricerca devono comparire tutte. Con "Uscite per tipologia" o "per cliente" si filtra prima e si raggruppa poi, quindi i gruppi sommano solo le voci filtrate. Quando un filtro è acceso compare una riga gialla con quante voci restano e quanto sommano (per le uscite anche colonna per colonna) e i blocchi delle entrate mostrano la somma delle voci visibili; "Togli filtri" riporta tutto com'era. I filtri sono solo vista: non si salvano, e i totali in fondo al foglio, il saldo e l'export restano sempre quelli di tutte le voci. Sopra il foglio, sotto i filtri, c'è anche una barra di scorrimento orizzontale: quando il foglio è più largo dello schermo ci si sposta a destra da lì senza scendere fino in fondo; si muove insieme a quella in basso.

DA SOLLECITARE: TOLTO (1.123.0, Simone 19/11/2026: "da sollecitare non l'ho mai chiesto"). Il pulsante "Sollecita" sulle fatture attese e il blocco "Da sollecitare" non ci sono più: le fatture che erano state segnate sono di nuovo tra le entranti, dove già contavano. Il "+" per cliente resta in tutti i blocchi delle entrate.

ENTRATE PER GRUPPO (sempre 1.104.0). Accanto a "Uscite per" c'è "Entrate: per società / per gruppo". Per gruppo, le società che stanno nello stesso gruppo di controparti del Resoconto (Resoconto → Gruppi, oppure una vista salvata: Univex Healthcare, Freight e Srl dentro "Univex") finiscono su una riga sola col nome del gruppo, sempre una riga per scadenza; nel dettaglio si leggono le società e le fatture, e il clic sul nome apre le fatture di tutte. Vale anche per gli incassi già in banca. La scelta resta salvata nel foglio. Le righe unite partono senza standby né note: si decidono da capo. Dalla stessa versione gli acconti scritti nella colonna Reale restano salvati (prima sparivano ricaricando la pagina).

Dalla 1.99.0 (Simone 04/11/2026). COMPENSAZIONI: nella scheda fornitore c'è la spunta "Paga in compensazione" (Ceva, Number1, Univex, Posta Doc…): le fatture di quel fornitore non stanno più tra le uscite ma diventano una riga NEGATIVA tra gli entranti, col suo nome e l'etichetta rossa "compensazione" (il dettaglio elenca le fatture; la riga si parcheggia come le altre attese). Gli entranti netti scendono di conseguenza e il "da pagare" non le conta più; sotto il totale entranti c'è "di cui compensazioni". Un clic su Fiscale, IVA o Banca apre il popup con le scadenze dentro la riga (data, voce, modalità, importo), così il numero si riscontra con lo scadenziario di Sabrina. Nella riga IVA (1.99.1) sta solo l'IVA da pagare, cioè la liquidazione alla sua scadenza naturale (16 del mese dopo per le mensili, 16/05, 20/08, 16/11 e 16/03 per le trimestrali, acconto 27/12, con 45 giorni di tolleranza): le rateizzazioni dell'IVA stanno nel Fiscale. La stima degli stipendi dei mesi non ancora caricati (1.99.1) è per persona: solo chi è nell'ultimo mese caricato, con la media del suo netto sugli ultimi due mesi e l'appalto dell'ultimo mese; il numero accanto alla riga ("N dip.") è quante persone ci sono dentro.

CARBURANTI E ALTRE FATTURE RICORRENTI (1.100.0, Simone 04/11/2026: "arrivano ogni 15 giorni, guarda l'andamento e replicalo"). Nella scheda fornitore c'è il campo "Fatture ricorrenti: stima le prossime ogni N giorni" (ENI e Kuwait = 15). Con quel numero la Cassa, dopo l'ultima fattura arrivata, aggiunge tra le uscite una riga stimata per ogni fattura attesa entro il limite: importo = media delle ultime sei fatture, data = il 15 e l'ultimo del mese (con la cadenza di 15 giorni), scadenza = data più il ritardo tipico delle ultime (per ENI e Kuwait 15 giorni, RID). Le righe sono in corsivo con "stima" nel dettaglio, l'importo si corregge a mano; quando la fattura vera arriva la stima di quella data sparisce da sola. Dalla 1.131.0 la riga dice anche quando è previsto l'addebito e sparisce da sola passato il giorno in cui la fattura era attesa (vedi sopra).`,
    chiavi:
      "annulla spostamento freccia riga spostata per sbaglio tornata tra quelle da pagare uscita da standby dividere riga tra le colonne suddividere importo una parte subito il resto dopo divisa da rivedere riunire quattro caselle cassa proprietà foglio commercialista link scheda cliente fatture aperte gruppo fornitori promemoria causale fattura una riga per scadenza compensazione compensa ceva number1 univex postadoc scala entranti popup fiscale scadenze dentro la riga fotografia saldo banca standby parcheggiate prossimi giorni 1-5 novembre scadenze imminenti divisione utili amex cdc carta credito stipendi non pagati niente previsioni entrate attese incassi arrivati da pagare totale da pagare calendario entrate data attesa agenda cose da fare priorità alta media bassa ogni mese ricorrente stipendi imile reale acconti standby 2 prolungato entrate in standby fiscale iva banca rid addebitati fine mese primo del mese raggruppa tipologia cliente rinomina acconto dr logistics registro modifiche chi ha cambiato cosa storico addebito previsto ultimo in banca stima azzerata riba fine mese eni enilive tim consat riga a mano modificare importo nome data entrata a mano data lontana fatture future",
  },
  {
    id: "flu-lettura",
    sezione: "Flussi di cassa",
    titolo: "Come si legge la tabella dei Flussi",
    testo: `Ogni colonna è un mese (o una settimana), la prima colonna è lo Scaduto: quello che era già in ritardo oggi. Le entrate vengono dalle scadenze delle fatture attive aperte, le uscite dalle passive, più le righe che le fatture non conoscono: Stipendi, Consulenze, Costo fiscale rate, Costo fiscale corrente, Altre spese. In fondo il saldo per colonna.

Le voci dei singoli clienti e fornitori sono chiuse: il "+" accanto a Entrate e a ogni blocco delle uscite (RiBa, RID, senza) apre quel gruppo, il "−" lo richiude; "Mostra dettaglio" in alto apre tutto in un colpo. Il CSV esce sempre completo.

Il bottone Cumulato trasforma le colonne in progressivo: ogni mese somma tutto quello che c'è fino a quel punto, Scaduto compreso.`,
    chiavi:
      "flussi cassa colonne mese settimana scaduto saldo cumulato lettura più aprire chiudere voci fornitori gruppo",
  },
  {
    id: "flu-due-tabelle",
    sezione: "Flussi di cassa",
    titolo: "Perché ci sono due tabelle",
    testo: `La tabella principale è la cassa attesa vera: scala gli incassi già arrivati, segue le spunte dei pagamenti e per gli stipendi mostra ciò che è segnato pagato. La seconda ("Solo fatturazioni") è la stessa fotografia ma a fatturato pieno: ogni fattura conta per intero alla sua scadenza, incassate e pagate comprese. Serve a confrontare il fatturato con la cassa: partono dallo stesso Scaduto e divergono sui mesi.`,
    chiavi: "solo fatturazioni due tabelle differenza fatturato pieno cassa",
  },
  {
    id: "flu-voci",
    sezione: "Flussi di cassa",
    titolo: "Le quattro voci e il click sul nome",
    testo: `Stipendi, Consulenze, Costo fiscale rate, Costo fiscale corrente e Altre spese si riempiono da sole: gli stipendi dai netti caricati e dalle spunte Pagato, le Consulenze dai pagamenti con quella tipologia nei movimenti (riga propria dalla 1.86.0, perché non sono costi ricorrenti), le voci fiscali dallo scadenzario, le Altre spese dalla media degli ultimi due mesi di costi generali non fatturati più i costi fissi (affitti) al loro importo. Il simbolo ≈ segnala il valore automatico.

Il mese corrente è il REALE, non una stima (dalla 1.85.0): le voci fiscali contano le scadenze pagate nel mese più quelle da pagare entro il mese; le Altre spese contano quanto è già uscito dalla banca più la media per i giorni che mancano, quindi all'ultimo giorno del mese la cella coincide con la spesa vera. I mesi futuri restano stime (media, scadenze in agenda).

Cliccando sul nome della voce si apre il dettaglio di cosa c'è dentro; nelle Altre spese puoi includere o escludere le singole tipologie con le spunte, e la media si aggiorna. Se scrivi un importo a mano nella cella, il tuo numero vince sull'automatico per quel mese — per tornare all'automatico svuota la cella.`,
    chiavi:
      "voci stipendi fiscale altre spese drill click dettaglio automatico manuale cella mese corrente reale",
  },
  {
    id: "flu-costi-fissi",
    sezione: "Flussi di cassa",
    titolo: "Costi fissi (affitti) nelle Altre spese",
    testo: `Gli affitti e le altre uscite fisse non vanno stimati con la media: dalla 1.85.0 si impostano nel pannello delle Altre spese (clic sul nome della riga, blocco "Costi fissi") con nome, importo mensile, parola con cui riconoscerli nei movimenti bancari (es. "poggi" per l'affitto di Fiano) ed eventuale finestra di mesi. Da lì in poi i loro pagamenti escono dalla media dei costi variabili e la riga li conta al loro importo: nel mese corrente quello davvero uscito dalla banca (con la spunta ✓ e la data), altrimenti quello impostato. Nel pannello vedi per ogni costo fisso se nel mese è già stato pagato.

Impostati il 29/09/2026 dai file di Sabrina: Affitto Fiano 1.200, Zekaj Rovena 2.000, Liza Perlala 2.100 (fino ad aprile 2027), Biagi Mara 950.`,
    chiavi: "costi fissi affitto affitti fiano zekaj perlala biagi importo reale media altre spese",
  },
  {
    id: "flu-anomalie",
    sezione: "Flussi di cassa",
    titolo: "Anomalie: i pagamenti fuori misura non entrano nella media",
    testo: `Le medie di Altre spese e Consulenze servono a stimare i mesi futuri, e un pagamento fuori misura le falserebbe (le disposizioni da 25.000 di settembre non sono la spesa di un mese normale). Dalla 1.86.0 un movimento è "anomalo" quando da solo supera del 25% la spesa di un mese tipico della sua tipologia (la mediana dei totali mensili dei sei mesi precedenti), con un minimo di 1.000 €: una parcella pari al mese tipico è la normale rata mensile, una disposizione da due mesi no. Le anomalie contano nel reale del mese corrente (sono soldi usciti davvero) ma non nella media dei mesi dopo.

Nel pannello delle Altre spese (blocco "Anomalie") e in quello delle Consulenze vedi i movimenti più grandi dei tre mesi con la spunta Anomalia: la regola la mette da sola, tu puoi forzarla in un senso o nell'altro e la scelta resta salvata (il simbolo ✎ segnala le tue).`,
    chiavi:
      "anomalie anomalia media fuori misura una tantum consulenze zekaj soglia mediana forzare spunta",
  },
  {
    id: "flu-stipendi-scaduto",
    sezione: "Flussi di cassa",
    titolo: "Arretrati nello Scaduto: stipendi e scadenze fiscali",
    testo: `Quando in un mese di pagamento arrivato (compreso quello corrente) restano stipendi non segnati pagati, il residuo compare nella colonna Scaduto della riga Stipendi: la cella del mese mostra i pagati, lo Scaduto il resto, e la somma torna al totale. Funziona dove la spunta Pagato è in uso nella tab Stipendi; i mesi vecchi senza spunte non contano, perché sono storia già regolata in banca.

Le due voci fiscali fanno lo stesso (dalla 1.85.0): le scadenze non pagate con data già passata stanno nella colonna Scaduto della loro riga, non nel mese corrente. Clic sul nome della voce per l'elenco.`,
    chiavi: "stipendi scaduto arretrati non pagati residuo scadenze fiscali scadute",
  },
  {
    id: "flu-esclusioni",
    sezione: "Flussi di cassa",
    titolo: "Escludere controparti dai Flussi",
    testo: `Dal pannello Esclusioni togli dalla vista le controparti che non vuoi contare (partite interne, casi particolari), con eventuale finestra di mesi. L'esclusione vale nei Flussi e, se accendi il toggle, anche nel Resoconto. Le stesse righe si possono raggruppare in preset per accenderle e spegnerle in blocco.`,
    chiavi: "esclusioni escludere controparte preset finestra mesi",
  },
  {
    id: "flu-girate",
    sezione: "Flussi di cassa",
    titolo: "Le girate ai fornitori",
    testo: `Una girata dice: "quando incasso da questo cliente, giro una percentuale a questo fornitore". Nei Flussi diventa una riga di uscita con il nome del fornitore. La quota matura a incasso avvenuto — si calcola sugli incassi registrati, note di credito comprese — e resta nello Scaduto finché non è coperta dai bonifici reali verso quel fornitore.`,
    chiavi: "girata quota percentuale fornitore incasso avvenuto dr logistics",
  },
  {
    id: "flu-modalita",
    sezione: "Flussi di cassa",
    titolo: "Uscite divise per RiBa, RID e senza",
    testo: `Dalla 1.84.0 le uscite dei Flussi sono divise in tre blocchi: "di cui con RiBa", "di cui con RID / addebito automatico" e "di cui senza RID né RiBa" (le fatture che partono solo se fai il bonifico). Ogni fattura passiva pesa nel blocco della modalità dichiarata nel suo XML (RiBa = MP12; RID = RID, SDD e domiciliazioni: Kuwait, Consat, Arval, Kion, BNP…), quindi un fornitore con fatture miste — TIM, Jungheinrich — compare in più blocchi. Col dettaglio acceso sotto ogni blocco ci sono i suoi fornitori; il CSV esce con la stessa struttura.

Per forzare un fornitore intero (es. DKV: bonifico in fattura ma addebito automatico in banca) vai nella tab Fornitori e scegli RID, RiBa o Nessuna nella colonna Modalità: "Auto" torna alle fatture.`,
    chiavi:
      "riba rid sdd addebito automatico modalità pagamento uscite divise bonifico forzare fornitore",
  },
  {
    id: "flu-simulazione",
    sezione: "Flussi di cassa",
    titolo: "Se non pago: simulare i mancati pagamenti",
    testo: `Il bottone "Se non pago…" apre tre leve che si sommano: scegli le singole fatture da non pagare (con ricerca, spunte, "Seleziona le visibili"), togli in un colpo tutte quelle senza RID né RiBa, scegli le scadenze fiscali da non pagare. Le due tabelle si ricalcolano subito, il banner giallo dice quante fatture e quanti euro hai tolto e come cambiano uscite scadute e delta saldo, e sotto ogni saldo compare la riga "Delta saldo senza simulazione" per il confronto mese per mese.

È solo una prova: non si salva nulla, non tocca fatture, spunte né scadenze, e sparisce chiudendo la pagina o con "Azzera simulazione". Il CSV esportato durante una simulazione lo dichiara nella prima riga e nel nome del file.`,
    chiavi: "simulazione se non pago non pagare fatture scadenze fiscali confronto saldo prova",
  },

  // --- Fornitori -------------------------------------------------------------------
  {
    id: "for-scheda",
    sezione: "Fornitori",
    titolo: "La scheda Fornitori del flusso di cassa",
    testo: `La tab Fornitori (Finanza) ha una riga per ogni fornitore con almeno una fattura passiva aperta nei Flussi (stesse regole: esclusioni comprese, DR Logistics fuori). Dalle fatture arrivano scaduto, aperto totale (scaduto + a scadere), numero di fatture scadute, aperte e totali in archivio, prima e ultima fattura, prossima scadenza (in rosso se già passata), fatture pagate e importo pagato ad oggi.

Le colonne Modalità, Chi se ne occupa, Macrovoce e Appalto sono tendine (dalla 1.87.0) e si salvano da sole appena scegli: Chi se ne occupa ha le persone di DR (Gabelli, Russo, Pratesi, Guidarelli, Marelli, Spera, Notaro, Carlone), Macrovoce le tipologie dei movimenti bancari (Carburante, Consulenze, Noleggio, Utenze…), Appalto le allocazioni degli appalti usate nelle regole di movimenti e fatture (iMile, Postadoc Hub, Ufficio Fiano Romano…). "Altro…" apre la casella libera per una voce nuova. Nelle tendine vuote la proposta tra parentesi viene dalla classificazione delle fatture. Cerca, ordina (aperto, scaduto, prossima scadenza, nome), Esporta CSV e Stampa come nelle altre pagine.

Gli appalti hanno un nome solo, lo stesso dell'anagrafica dipendenti (CEVA Logistics, iMile, Number1, Postadoc Colleferro (Distribuzione), Postadoc Fiano Romano (Distribuzione), Postadoc Fiano Romano HUB, Ufficio Fiano Romano, Ufficio Milano, Univex Milano, Univex Savona, Zingali, più Widem e "Italia" per i costi generali). La ragione sociale del cliente non è un appalto: Univex Healthcare e Univex Freight fatturano per Milano e per Savona, Postadoc per tutte le sue sedi, quindi sulle loro fatture di addebito l'appalto si sceglie fattura per fattura. Un cliente di riferimento che è il nome del fornitore stesso (NOLVEX sulle fatture di Nolvex) viene ignorato: non entra in tendina né nella proposta.

Nei Flussi di cassa, aperto un gruppo col "+", il clic sul nome del fornitore apre la stessa scheda in un popup: le quattro tendine con Salva, i numeri dalle fatture e l'elenco delle fatture aperte nel flusso con scadenza, residuo e modalità.`,
    chiavi:
      "fornitori scheda chi se ne occupa referente macrovoce appalto scaduto aperto pagate pagato prima ultima fattura prossima scadenza",
  },

  // --- Costi appalti ---------------------------------------------------------------
  {
    id: "cos-file-settimanale",
    sezione: "Costi appalti",
    titolo: "Costi appalti: i file dei costi, settimana per settimana e cliente per cliente",
    testo: `Dalla 1.116.0 (Simone 13/11/2026: "integrare un nuovo tab con il foglio in allegato, che posso filtrare i vari clienti per vedere i costi") in Finanze c'è la scheda "Costi appalti". Mostra il file settimanale dei costi, quello con un foglio di Excel per appalto (Postadoc, iMile, MS Trasporti, Zingali, Univex Milano, Univex Savona, Widem, Number1) più il foglio Totale. La vedono l'amministratore e la direzione.

DA DOVE ARRIVANO I FILE: LA CARTELLA (1.117.0, Simone 13/11/2026: "non si può automatizzare? sono tutti qui"). I file settimanali non si caricano più a mano. Stanno nella cartella condivisa Operativo / Analisi (quella sincronizzata sul computer come "Documenti Condivisi - Documenti"), la stessa libreria da cui il portale legge già le paghe. Il portale la guarda da solo: aprendo la scheda, se l'ultima lettura ha più di sei ore, e subito col pulsante "Leggi dalla cartella". Prende i file che si chiamano "Costi WK" seguito dal numero della settimana ("Costi WK45.xlsx"); il modello e "Andamento DR" non li tocca. Legge SOLO i file nuovi o cambiati dall'ultima volta (guarda la data di modifica): se si corregge un file e lo si salva, alla lettura dopo la settimana si aggiorna. Quindi basta salvare il file della settimana nella cartella, come si fa già. Sotto il titolo una riga dice quando è stata letta la cartella l'ultima volta, quanti file ci sono e quali sono stati letti; se un file non si riesce a leggere compare in giallo col motivo. Si leggono sia il tracciato di oggi (VOCE, settimana, Descrizione) sia quello più vecchio della settimana 40 (Settimana, Incidenza, Note, Descrizione); se nell'intestazione non ci sono le date, la settimana viene dal numero nel nome del file, da lunedì a domenica.

I FILE MENSILI (1.133.0, Simone 21/12/2026: "spiegami perché non lo fa in automatico", poi "sì, prepara la lettura dei file mensili"). Da fine novembre i file settimanali non vengono più compilati: l'ultimo è "Costi WK47", quelli dopo sono copie vuote del modello col nome "(da fare)", che il portale salta. I numeri stanno in un file per mese nella sottocartella Costi di Operativo / Analisi: "Analisi costi appalti Dicembre.xlsx". Il portale ora legge anche quelli, alla stessa maniera: da solo all'apertura della scheda e col pulsante, solo i file nuovi o cambiati. Nel file mensile ogni appalto ha il suo foglio e ogni settimana la sua colonna ("SETTIMANA (07/12 - 13/12)"), tra TOTALE REALE e TOTALE a sinistra e Note e Descrizione a destra; le righe sono le stesse del file settimanale. Ogni colonna diventa una settimana del portale, con lo stesso numero di settimana di prima.

LE REGOLE DEI FILE MENSILI. Settimane a cavallo di due mesi: nel file sono spezzate (lunedì 30/11 sta nel file di novembre, dall'1 al 6/12 in quello di dicembre); il portale somma i due pezzi e mostra la settimana da lunedì a domenica, con i nomi dei due file. Finché il file del mese dopo non c'è, la settimana si vede coi soli giorni del primo. Settimane non ancora compilate: le colonne delle settimane future hanno già i costi mensili riportati ai giorni e nessun ricavo; non si leggono finché nessun appalto ha un ricavo. Una settimana compilata a metà si legge com'è: l'appalto senza ricavi resta senza margine, e la settimana si aggiorna quando il file viene salvato di nuovo. Quale tabella: il foglio Postadoc ha più tabelle una sotto l'altra (totale, Colleferro, HUB) e si legge la prima, che è il totale. I fogli Weekly, Stima, Real, Team Centrale e Altri Costi non si leggono, e nemmeno le colonne TOTALE REALE e TOTALE del mese: i totali si ricalcolano dagli appalti. A giugno e a luglio il foglio Weekly del file non somma tutti i fogli (a giugno restano fuori Lomag, Pamor e Innovative, a luglio Number 1): lì il totale del portale è più alto di quello del foglio. File mensile e file settimanale della stessa settimana: vince il mensile, perché è quello che si continua ad aggiornare; per questo le settimane dalla 40 alla 47 hanno cambiato numeri alla prima lettura dei mensili. Una settimana corretta nel portale non viene rimpiazzata. L'anno non è scritto nel file: il portale lo ricava dal calendario (le colonne cominciano di lunedì o il primo del mese e finiscono di domenica o a fine mese); se il nome del file ha l'anno ("… Gennaio 2027") vale quello. Un file mensile non si carica con "Carica un file": va salvato nella sottocartella.

QUANDO SI AGGIORNA DA SOLO. Non c'è un giro notturno. La lettura parte quando qualcuno apre la scheda e l'ultima lettura ha più di sei ore, oppure subito col pulsante. Se la pagina è ferma a una settimana vecchia, la riga sotto il titolo dice quando è stata letta la cartella e quanti file ha trovato: se la lettura è recente e non ha letto niente, nella cartella non c'è un file nuovo col nome giusto.

CARICARE UN FILE A MANO. Per un file che non sta nella cartella c'è "Carica un file": apre il file (per esempio "Costi WK45.xlsx"). Il portale lo legge e mostra un riquadro di conferma: la settimana capita dall'intestazione ("SETTIMANA (02/11 - 08/11)") e dal numero nel nome del file, con le date che si possono correggere; un rigo per appalto con ricavi, costi, MOL 1 e margine; e il controllo col file, cioè se i totali ricalcolati dalle voci sono uguali a quelli scritti nel file. Con "Salva la settimana" la settimana entra nel portale. Una settimana è un file: ricaricando la stessa settimana la si sostituisce (il portale avvisa). Il cestino in alto toglie la settimana che si sta guardando. Il foglio Totale non si carica: i totali si ricalcolano dai fogli degli appalti.

COME DEVE ESSERE IL FILE. Ogni foglio di appalto ha tre colonne: VOCE, la settimana, Descrizione. Le righe: WK e GG, poi i ricavi (RICAVO SERVIZI, RICAVO FUEL…), la riga RICAVI, poi i costi voce per voce (FORNITORE, COSTI ACCESSORI, ADDEBITI, FUEL, STIPENDI, NOLEGGI, PEDAGGI), la riga COSTI e il MOL 1. Quello che sta prima della riga RICAVI è un ricavo, quello che sta tra RICAVI e COSTI è un costo: aggiungendo una riga nuova nel file (per esempio ASSICURAZIONI) il portale la prende da sola. La colonna Descrizione viene caricata com'è ("dato di settembre", "10%", "0,85 € per km").

LEGGERE LA PAGINA. In alto i quattro numeri della settimana: ricavi, costi, MOL 1 e margine (MOL diviso ricavi), verdi se il margine regge, ambra sotto il 5%, rossi se si perde. Sotto ci sono i CLIENTI, un pulsante per appalto col suo margine: un clic ne isola uno, altri clic ne aggiungono, "Tutti" li riaccende. I quattro numeri e la tabella seguono i clienti accesi. La tabella è il conto voce per voce: la fascia verde dei ricavi, quella rossa dei costi, i totali, il MOL 1 e il margine; una colonna per il totale e una per ogni cliente acceso. Con UN cliente solo la tabella cambia: importo, quota sui ricavi e la descrizione scritta nel file per esteso. Con più clienti, il pallino accanto a un importo dice che c'è una descrizione: si legge passando col mouse. "Importi / % sui ricavi" cambia i numeri in quote sui ricavi di ogni cliente, per confrontarli; "anche le voci a zero" mostra le righe vuote. "Esporta CSV" e "Stampa" portano fuori quello che si vede.

ANDAMENTO. Dalla seconda settimana caricata compare in fondo la tabella dell'andamento: una riga per settimana con ricavi, costi, MOL 1, margine e la barra dei costi dentro i ricavi (la parte chiara è il margine; rossa se si perde). Segue i clienti accesi; un clic sulla settimana la apre.`,
    chiavi:
      "costi appalti file settimanale file mensile analisi costi appalti sottocartella costi colonna per settimana settimana a cavallo di due mesi non si aggiorna da solo wk settimana ricavi costi mol margine cliente appalto fornitore fuel stipendi noleggi pedaggi addebiti carica excel andamento",
  },

  // --- Utenze telefoniche ----------------------------------------------------------
  {
    id: "ute-pagina",
    sezione: "Utenze telefoniche",
    titolo: "Utenze telefoniche: i numeri dell'azienda, chi li usa e quanto costano",
    testo: `Dalla 1.130.0 (Simone 18/12/2026: "mi prepari una pagina con le utenze telefoniche", da mettere sul portale) in Finanze, accanto a Costi appalti, c'è la scheda "Utenze telefoniche". È il foglio Excel dell'ufficio portato sul portale: una riga per numero, con chi lo usa, le due voci di costo, l'IVA, il totale, le note e la rata. La vedono l'amministratore e la direzione.

COME SI CARICA. Non c'è niente da scrivere a mano. In Excel si seleziona la tabella con la riga dei titoli (Attive, Numero utenza, Utente, Voce, Importo, Voce 2, Importo, IVA, Totale, Note, Note 2, Rata), si copia, e sul portale si preme "Incolla da Excel" e si incolla nel riquadro. Sotto compare subito cosa è stato letto: quante linee attive, quanti numeri non attivi, i telefoni a rate, la linea fissa e il totale. Niente viene salvato finché non si preme "Carica l'elenco". Nel campo "A cosa si riferisce" si scrive il periodo, per esempio "Fatture di dicembre 2026": resta scritto in alto accanto al titolo. Se manca la riga dei titoli il portale usa l'ordine delle colonne del foglio dell'ufficio e lo dice. La riga dei totali in fondo al foglio non diventa un'utenza: il portale ne tiene solo il totale, per confronto.

I QUATTRO BLOCCHI. Linee attive: i numeri di cellulare che nel foglio hanno il contatore nella prima colonna, cioè quelli che pagano il canone. Numeri non attivi: i cellulari senza contatore, che pagano solo la rata del contributo di attivazione. Telefoni a rate: la riga che al posto del numero ha la descrizione del telefono. Linea fissa: i numeri che non cominciano per 3. Le colonne sono le stesse in tutti i blocchi e ogni blocco ha il suo totale.

COSA SI LEGGE IN ALTO. Il totale del mese IVA compresa, con accanto il senza IVA. Poi quattro riquadri: le linee attive, con quante hanno un nome e quante sono da identificare (il riquadro diventa giallo se ce ne sono); i numeri non attivi, con quanti sono arrivati all'ultima rata; i telefoni a rate; la linea fissa. In fondo la fascia dei totali: le due voci, il senza IVA, l'IVA e il totale.

DA IDENTIFICARE. Un cellulare senza nome (nel foglio "???" o la cella vuota) ha l'etichetta "da identificare"; sulle linee attive la riga è gialla, perché è una linea che si paga senza sapere di chi è. Un clic sull'etichetta, o sulla matita in fondo alla riga, apre la finestra dove si scrivono il nome e le due note. Nome, sede e note sono le uniche cose che si cambiano dal portale: numeri, importi e rate arrivano solo dal foglio incollato.

LA SEDE (1.130.1, Simone 18/12/2026: "aggiungi la colonna della sede"). Accanto all'utente c'è la colonna Sede, per dire a quale ufficio o appalto appartiene il numero. Si sceglie dalla tendina sulla riga: Ufficio Fiano Romano, Ufficio Milano, oppure "Altro (scrivi)" per scriverne una a mano (un appalto, per esempio). Una sede scritta a mano entra tra le scelte della tendina per le altre righe. Si salva da sola appena scelta, senza pulsanti; scegliendo la prima voce vuota la sede si toglie. Si può cambiare anche dalla finestra della matita. I telefoni a rate non hanno sede. Nel foglio Excel dell'ufficio la colonna non c'è: la sede scritta sul portale resta quando si incolla un elenco nuovo. Se un giorno nel foglio comparirà una colonna "Sede" o "Ufficio", il portale la legge, e dove è vuota resta quella del portale.

L'ULTIMA RATA. Una rata scritta "24 di 24" è in verde: è l'ultima, dal mese dopo quella voce non dovrebbe più esserci in fattura. È il punto da controllare sulla fattura successiva.

INCOLLARE DI NUOVO. Ogni mese si incolla il foglio aggiornato: l'elenco nuovo prende il posto del vecchio. Dove nel foglio il nome, la sede o una nota sono vuoti resta quello scritto sul portale: un numero identificato qui non torna "da identificare" solo perché il foglio non è stato aggiornato. Dove il foglio ha qualcosa di scritto vale il foglio. Un numero che nel foglio non c'è più esce dall'elenco. Un numero ripetuto due volte nel foglio viene preso una volta sola, e il portale lo segnala prima di caricare.

IL TOTALE E I CENTESIMI. Il totale della pagina è la somma delle righe così come sono scritte, al centesimo. Il foglio Excel somma invece l'IVA con tutti i decimali, quindi il suo totale può differire di qualche centesimo: quando succede, sotto la fascia dei totali c'è scritto il totale del foglio e di quanto differisce. Non è un errore di nessuno dei due.

COSA NON FA. Non legge le fatture del gestore: dice quello che c'è nel foglio, non controlla che la fattura dica lo stesso. Non sa da solo a quale ufficio appartiene un numero: la sede va scelta a mano. Non fa i totali per sede. Non tiene lo storico dei mesi passati: c'è sempre e solo l'ultimo elenco incollato, con scritto in fondo chi l'ha incollato e quando. Esporta CSV e Stampa portano fuori quello che si vede.

DOVE STANNO I DATI. Numeri e nomi stanno in un file dell'archivio del sito (FinanzaData/utenze.json), insieme agli altri di Finanze. Nel codice del portale non c'è nessun numero.`,
    chiavi:
      "utenze telefoniche telefoni telefonini cellulari numeri sim tim linea fissa canone contributo attivazione rata 24 di 24 da identificare chi usa incolla da excel foglio guardian apparati telefoni a rate non attivi sede ufficio fiano romano milano tendina",
  },

  // --- Stipendi --------------------------------------------------------------------
  {
    id: "sti-import",
    sezione: "Stipendi",
    titolo: "Caricare i file paghe",
    testo: `La tab Stipendi si nutre di due famiglie di file: il COSTI del mese (il costo del personale per dipendente, dal consulente paghe) e Stipendi Dr (i netti da bonificare, un foglio per mese).

Dalla versione 1.79.0 il portale li legge DA SOLO da SharePoint (cartella Personale del sito Documenti Condivisi, la stessa che vedi in OneDrive): ogni notte col giro giornaliero, e quando vuoi col bottone "Aggiorna dai file" in cima alla tab. Basta quindi tenere aggiornati i file al loro posto: Personale\\Stipendi Dr.xlsx e Personale\\MENSILITA'\\<MESE ANNO>\\COSTI <MESE> <ANNO>.xlsx. Le correzioni a mano (la M), le spunte Pagato e le mensilità dichiarate non vengono toccate; la riga Stipendi dei Flussi si aggiorna solo se il saldo del mese è cambiato.

I bottoni di import restano per i casi particolari (un file in un'altra cartella, un tracciato per-appalto): sempre con l'anteprima prima di salvare, che dice cosa ha letto e cosa aggiornerà, compresa la riga Stipendi dei Flussi.

Attenzione a non "sporcare" i file: nel file COSTI il portale legge il foglio con l'export del consulente; i fogli "Dettagli1, Dettagli2…" che Excel crea da solo quando si fa doppio clic su una cella della pivot vengono ignorati (dalla 1.79.1), ma altri fogli aggiunti a mano con la stessa struttura verrebbero letti. Le note scritte nella colonna del cognome ("COSTO EXTRA 1", "Nel costo sono inclusi…") non diventano dipendenti: una riga senza nemmeno una voce di indirizzamento (Costi ordinari, Totalizzazioni…) viene scartata (dalla 1.80.1) e conta tra le "righe scartate" dell'anteprima. Meglio comunque lasciare il file com'è arrivato.

Se un file non viene letto, quasi sempre è questione di tracciato: intestazioni diverse dal solito o foglio rinominato. Segnala il file esatto.`,
    chiavi: "import file costi stipendi dr netti anteprima carica mensile",
  },
  {
    id: "sti-pagato",
    sezione: "Stipendi",
    titolo: "La spunta Pagato e la selezione per sede",
    testo: `Nella tabella per dipendente la colonna Pagato segna chi ha ricevuto il bonifico. La tabella dei totali in alto conta solo i segnati pagati; quella sotto tutti. La spunta in testata marca o smarca tutte le righe filtrate: filtra per una sede e con un click segni l'appalto intero.

Le spunte guidano anche i Flussi: il mese mostra i pagati e il residuo va nello Scaduto.`,
    chiavi: "pagato spunta colonna sede appalto selezione multipla bulk",
  },
  {
    id: "sti-modifiche",
    sezione: "Stipendi",
    titolo: "Correggere un valore a mano (la M)",
    testo: `Dalla versione 1.77.0 le celle dei costi (ordinario, straordinario, ferie, mensilità aggiuntive, TFR, totale) e dei netti (stipendio, anticipo, saldo) si correggono col doppio clic: scrivi il numero, Invio salva, Esc annulla. Se lasci la cella vuota, torna il valore del file.

La cella corretta mostra una M: fermandoti col mouse vedi chi l'ha cambiata, quando e quanto valeva nel file. È la traccia: il file paghe resta com'è, la correzione vive a parte e sopravvive anche a un nuovo import dello stesso mese. Le correzioni ai netti contano anche nei Flussi di cassa e nella stima degli stipendi futuri.

Serve anche a riempire un buco: se un dipendente ha la riga dei costi ma manca dal foglio Stipendi Dr del mese, scrivi stipendio e saldo nelle sue celle e la riga nasce da sola. Nel CSV la colonna "Modifiche manuali" elenca i campi corretti.`,
    chiavi:
      "modifica a mano correggere valore M manuale doppio clic traccia chi quando stipendio saldo costo",
  },
  {
    id: "sti-stipendio-vuoto",
    sezione: "Stipendi",
    titolo: "Un dipendente ha il costo ma lo Stipendio vuoto",
    testo: `Il costo viene dal file COSTI del mese, lo stipendio netto dal file Stipendi Dr: le due righe si agganciano per nome. Se lo Stipendio è "—" mentre il costo c'è, quasi sempre il nome è scritto diverso nei due file (un refuso, "Anna Maria" contro "Annamaria", una parola in più, l'ordine invertito).

Dalla versione 1.78.0 l'aggancio è tollerante: ordine delle parole, parole in più e troncamenti si risolvono da soli. I refusi veri no (è successo con "Giaggianesi" al posto di Gaggianesi): si corregge il nome nel file Stipendi Dr e alla lettura successiva torna tutto — le correzioni a mano (la M) e le spunte Pagato restano. In alternativa, col doppio clic scrivi stipendio e saldo direttamente nelle celle.

Poi ci sono i casi LEGITTIMI in cui il netto manca davvero: aspettativa non retribuita, infortunio, malattia, cessato, pagato fuori dal file. Dalla 1.80.0 in quella cella c'è un menù per scegliere il motivo: la riga smette di essere evidenziata e il motivo resta scritto (chi e quando). Le righe senza netto e senza motivo sono "da chiarire": il conteggio sta sopra la tabella ed è la lista da girare a HR. Sotto la tabella compaiono anche i nomi presenti in Stipendi Dr ma senza riga costi (liquidazioni, contanti), con lo stesso menù.

Le righe di Stipendi Dr intestate a una società (Pitagora SpA, Cofidis, Prestitalia, Sigla, UniCredit: le rate delle cessioni del quinto pagate con la distinta) dalla 1.80.2 vengono riconosciute da sole dal nome (SpA, Srl, S.A., "succursale", "finanz…") e stanno in un riquadro a parte "Finanziarie (cessioni del quinto)" col loro totale: non sono dipendenti, non c'è nessun motivo da scegliere, ma contano nel totale dei Flussi come prima. Se una finanziaria nuova non venisse riconosciuta (nome senza sigla societaria), finirebbe tra i "senza riga costi": segnala il nome esatto.`,
    chiavi:
      "stipendio vuoto trattino netto manca nome diverso refuso non combacia abbinamento ricaricare stipendi dr",
  },
  {
    id: "sti-versato",
    sezione: "Stipendi",
    titolo: '"Versato in banca" vuoto o basso',
    testo: `Il Versato si riempie con il dettaglio delle distinte stipendi, che la banca non manda col collegamento automatico: sta nel report "Esiti pagamenti" di YouBusiness, da esportare e caricare in Storico estratti. La banca lo conserva circa 90 giorni — l'export va fatto una volta al mese, altrimenti il dettaglio dei mesi vecchi non è più recuperabile.`,
    chiavi: "versato in banca vuoto esiti pagamenti youbusiness export 90 giorni distinta",
  },
  {
    id: "sti-sedi",
    sezione: "Stipendi",
    titolo: 'Sedi, etichette e la voce "Altri"',
    testo: `Il filtro per sede usa l'etichetta del file paghe quando c'è; quando il file non la porta (è successo con dei mesi arrivati senza colonna appalto), il portale ricava la sede dagli altri mesi della stessa persona o dall'appalto in anagrafica. Chi resta senza nulla finisce nella voce "Altri".

Se vedi troppa gente in "Altri", la cura è compilare il campo Appalto in anagrafica (Amministrazione → Appalti dipendenti): sistemato lì, si sistema ovunque.`,
    chiavi: "sede etichetta altri filtro appalto anagrafica",
  },
  {
    id: "sti-mensilita",
    sezione: "Stipendi",
    titolo: "Le mensilità (12, 13, 14…)",
    testo: `Il numero di mensilità per dipendente viene stimato dai ratei del file paghe, ma si può correggere a mano nella tabella: il valore dichiarato vince sulla stima e sopravvive ai ricaricamenti dei file.`,
    chiavi: "mensilità tredicesima quattordicesima ratei stima",
  },

  // --- Fiscale ---------------------------------------------------------------------
  {
    id: "fis-vista",
    sezione: "Fiscale",
    titolo: "La tab Fiscale in due parole",
    testo: `È lo scadenzario fiscale vivo: ogni riga una scadenza, con voce, importo, data di pagamento e lo stato pagata/da pagare. Le viste pivot mostrano il da pagare e il pagato per mese e per voce, la vista Piani raggruppa le rateazioni (con l'avanzamento rata per rata), e "Da registrare" tiene le posizioni ancora da definire.

Ormai la fonte è il portale: le scadenze si inseriscono, si modificano e si spuntano qui, e ogni tabella si esporta in CSV.`,
    chiavi: "fiscale scadenzario scadenze pivot piani rate da registrare sabrina",
  },
  {
    id: "fis-cartella",
    sezione: "Fiscale",
    titolo: "Lo scadenzario si aggiorna da solo dal file della cartella",
    testo: `Dalla 1.120.0 (Simone 17/11/2026: "sì, fallo automatico") il portale legge da solo lo scadenzario fiscale dalla cartella condivisa "Fiscale" (Documenti Condivisi), il file "SCADENZARIO FISCALE__aggiornato.xlsx" che tiene Sabrina. Non serve più caricarlo a mano.

QUANDO LO LEGGE. Ogni volta che si aprono i Flussi, la Cassa proprietà o la scheda Fiscale il portale guarda la data in cui il file è stato salvato. Se è la stessa dell'ultima lettura non fa nulla. Se il file è stato salvato dopo, lo scarica e lo legge con le stesse regole del caricamento a mano. Quando cambia qualcosa compare un avviso in basso: nome del file, quando è stato salvato e quante scadenze sono cambiate. La Cassa proprietà si ricalcola subito. Dallo stesso computer il controllo si fa al più una volta ogni tre minuti.

IL PULSANTE. Nei Flussi (vista classica), pulsante "Scadenziario fiscale": la riga in alto dice quando è stato salvato il file letto, e "Rileggi adesso dalla cartella" lo rilegge subito senza aspettare.

NELLA CASSA PROPRIETÀ. Un clic su Fiscale, IVA o Banca apre l'elenco delle scadenze dentro la riga: in fondo si legge da quale file vengono, quando è stato salvato e quando il portale lo ha letto.

PERCHÉ. Prima lo scadenzario entrava solo quando qualcuno caricava il file. Dopo ogni scadenza pagata (il 16 del mese) la Cassa continuava a tenerla tra le uscite da pagare, mentre il saldo della banca era già sceso: l'importo contava due volte. Caso del 17/11/2026: 96.110,32 di F24 del 16/11 già addebitati e ancora tra le uscite.

COSA NON CAMBIA. Vale quello che Sabrina scrive nel file: una scadenza esce dalla Cassa quando nel file è segnata pagata. Un F24 che passa in banca non segna pagata la scadenza da solo. Le scadenze create o corrette a mano nel portale non vengono toccate dal file: vince il portale. Una scadenza eliminata dal portale non torna.

SE QUALCOSA NON VA. Se il file non si riesce a leggere, o ha molte meno righe dell'archivio (foglio rovinato o tabella spostata), il portale non sostituisce nulla e avvisa: resta lo scadenzario di prima. Il caricamento a mano dai Flussi resta come ripiego.`,
    chiavi:
      "fiscale scadenzario automatico cartella sabrina file excel aggiornato rileggi f24 pagato cassa proprietà due volte si aggiorna da solo",
  },
  {
    id: "fis-rate",
    sezione: "Fiscale",
    titolo: "Rate o corrente: chi decide",
    testo: `Ogni scadenza è classificata come rateazione (piani di rientro, avvisi bonari, dilazioni) o costo corrente (l'ordinario del mese: IVA, INPS, F24 correnti). La classificazione è automatica dalle caratteristiche della scadenza e alimenta le due voci dei Flussi — Costo fiscale rate e Costo fiscale corrente. Le scadenze non pagate dei mesi passati scivolano sul mese corrente: non spariscono.`,
    chiavi: "rate corrente rateazione dilazione classificazione costo fiscale flussi",
  },

  // --- Storico estratti ---------------------------------------------------------------
  {
    id: "sto-import",
    sezione: "Storico estratti",
    titolo: "Cosa si carica in Storico estratti",
    testo: `Gli import manuali: estratti conto storici, il report Esiti pagamenti (il dettaglio delle distinte, da esportare ogni mese), archivi di altri conti. Ogni import mostra prima l'anteprima con i doppioni scartati: i duplicati non entrano due volte.

Se un import grosso si interrompe a metà, rilancialo con lo stesso file: quello già scritto viene riconosciuto e salta, entra solo il mancante.`,
    chiavi: "storico estratti import esiti pagamenti estratto conto doppioni interrotto",
  },
  {
    id: "sto-distinte",
    sezione: "Storico estratti",
    titolo: "Distinte e aggancio ai movimenti",
    testo: `Le distinte caricate si agganciano ai movimenti di banca per importo e data, anche quando la banca spezza una distinta in più addebiti: il portale cerca la combinazione che quadra al centesimo e la propone. Il badge con gli omini sul movimento apre il dettaglio dei beneficiari con il riepilogo per appalto.

A QUALE MOVIMENTO È ABBINATA (1.126.0, Simone 20/11/2026: "ho bisogno di vedere a quale movimento sono collegati, devono essere cliccabili e riportarmi la lista dei movimenti abbinati"). In Storico estratti la scritta verde di ogni distinta ("agganciata al movimento del…", oppure "2 mov · importo") si clicca: in cima alla finestra c'è il riquadro "Movimenti di banca abbinati" con data, importo, controparte, causale e conto di ogni movimento, e quanti giorni passano dalla distinta. Dice anche come è stata abbinata: "abbinata da sola" (un'uscita con la stessa somma, più o meno 1 euro, entro 6 giorni) oppure "agganciata a mano o per tranche". Se nei 6 giorni ci sono altre uscite con la stessa somma, sono elencate sotto in giallo: servono a capire quando l'abbinamento può essere una coincidenza. Quando le uscite uguali sono più di una si abbina la più vicina per data (prima era la prima trovata nell'elenco). Sotto resta l'elenco delle disposizioni.

SOLO LE DISTINTE CON PIÙ PAGAMENTI (1.126.0, Simone 20/11/2026: "perché mi mostra anche i bonifici, dovrebbe mostrare solo le distinte con pagamenti multipli"). Il report "Esiti pagamenti" della banca porta tutte le disposizioni, anche i bonifici singoli: prima finivano in elenco come "1 × importo". Ora un pagamento singolo non è una distinta: resta in archivio ma non si elenca, non mette il badge sul movimento e nei Movimenti non lo sostituisce più (il movimento di un bonifico singolo porta già il suo beneficiario e la sua classificazione). Sotto l'elenco una riga dice quanti pagamenti singoli sono rimasti fuori. Due bonifici dello stesso giorno restano in elenco: sono due pagamenti.`,
    chiavi:
      "distinta aggancio tranche spezzata beneficiari appalto badge movimenti abbinati bonifici singoli pagamenti multipli",
  },

  // --- Amministrazione -----------------------------------------------------------------
  {
    id: "amm-stato",
    sezione: "Amministrazione",
    titolo: "Stato integrazione e log",
    testo: `La pagina Amministrazione mostra lo stato del collegamento a SharePoint, l'esito delle ultime operazioni (il log) e il check di salute con il self-test. Quando qualcosa sembra non aggiornarsi, il log è il primo posto dove guardare: dice cosa è passato, quando, e con che esito.`,
    chiavi: "amministrazione stato integrazione log salute test sharepoint errori",
  },
  {
    id: "amm-banca",
    sezione: "Amministrazione",
    titolo: "Il collegamento banca e il consenso",
    testo: `Il collegamento al conto è in sola lettura e il consenso va rinnovato circa ogni 89 giorni approvando dall'app della banca (la scadenza è scritta nella card). Il rinnovo con Banco BPM richiede DUE giri uguali (login, Autorizza, approvazione nell'app, "Torna al merchant"): il secondo serve a Enable Banking per lo storico oltre 90 giorni e si apre da solo come una nuova pagina di login della banca. Solo dopo il secondo "Torna al merchant" il portale torna con la scelta del conto (scegliere l'IBAN che finisce con 3681) e poi "Sincronizza ora". Fermarsi dopo il primo giro lascia il consenso in banca ma il portale senza sessione (è successo il 28/10/2026). Il codice vale pochi minuti e viene riconosciuto da qualunque finestra del portale, app installata compresa; l'esito del completamento resta scritto nella card. "Sincronizza ora" forza un giro; il "recupero da data" ripesca giorni saltati, per esempio movimenti contabilizzati tardi dalla banca.`,
    chiavi:
      "consenso 89 giorni rinnova sincronizza ora recupero data banca collegamento torna al merchant codice ritorno due giri secondo login",
  },
  {
    id: "amm-anagrafica",
    sezione: "Amministrazione",
    titolo: "Anagrafica dipendenti e appalti",
    testo: `L'import massivo incolla i dati da Excel; quello degli appalti aggancia ogni dipendente alla sua sede (e alimenta la regola salari e le sedi della tab Stipendi). Sempre prima l'anteprima, poi l'import. I PIN si assegnano scrivendo il valore in chiaro nella colonna PIN: il portale lo protegge da solo al primo uso.`,
    chiavi: "anagrafica import dipendenti appalti pin excel incolla",
  },
] as const;
