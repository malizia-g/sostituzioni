# Sostituzioni docenti — Google Spreadsheet + Apps Script

Foglio di lavoro per la gestione quotidiana delle sostituzioni in un istituto tecnico
superiore. Si registrano le assenze, si preme un bottone e viene generato un documento
Google con il prospetto delle sostituzioni, scegliendo i sostituti fra i docenti del
consiglio di quella classe o della stessa disciplina.

## Struttura del foglio di lavoro

| Foglio | A cosa serve | Chi lo compila |
|---|---|---|
| **Assenti** | Chi manca e quando; qui compaiono le proposte | ogni giorno, chi gestisce le sostituzioni |
| **Classi in uscita** | Classi fuori sede e accompagnatori | quando serve |
| **Disponibilità** | Ore a disposizione di ciascun docente | a inizio anno, aggiornato all'occorrenza |
| **Orario** | Lezioni di tutti i docenti | a inizio anno e a ogni cambio di orario |
| **Consigli di classe** | Docente / classe / disciplina | a inizio anno |
| **Archivio** | Assenze dei giorni passati | dal menu *Archivia i giorni passati* |
| **Storico** | Registro delle sostituzioni già disposte | automatico |
| **Impostazioni** | Intestazione, modello, cartella, pesi | una volta |
| *Elenchi* (nascosto) | Alimenta i menu a tendina | automatico |

### Assenti

| Data | Ora | Classe | Docente assente | Disciplina | Tipo assenza | Note | Sostituto | Criterio |
|---|---|---|---|---|---|---|---|---|
| 14/09/2026 | | | Bianchi Anna | | Malattia | | | |
| 14/09/2026 | 2-3 | | Rossi Mario | | Permesso orario | | | |

Con il foglio **Orario** compilato bastano **data e docente**: al momento del calcolo la riga
diventa una riga per ogni ora di lezione. Per un'assenza parziale si scrivono le ore (`3`,
`2-4`, `1, 3`) e il tipo *Permesso orario*: nelle altre ore il docente resta impiegabile.
Senza l'orario si può sempre scrivere a mano una riga per ora, con classe e disciplina.

Le ultime due colonne le compila lo script. Le righe rimaste scoperte si colorano di rosso,
le entrate posticipate e le uscite anticipate di giallo.

### Orario

| Docente | Giorno | Ora | Classe | Disciplina | Aula |
|---|---|---|---|---|---|
| Rossi Mario | Lunedì | 2 | 3A | Matematica | |

I compresenti hanno ciascuno la propria riga con la stessa classe e la stessa ora. Due classi
insieme si scrivono `3A MEC/3C EL`.

### Classi in uscita

| Data | Classe | Dalla ora | Alla ora | Accompagnatori | Note |
|---|---|---|---|---|---|
| 14/09/2026 | 4B, 5C | 2 | | Verdi Luca | teatro |

Le ore di quelle classi risultano «IN USCITA», i loro docenti diventano disponibili per le
sostituzioni e gli accompagnatori no. Se un accompagnatore ha lezione altrove, il riepilogo
lo segnala. L'avviso compare anche in testa al documento.

### Disponibilità

| Docente | Giorno | Ora | Tipo | Valida dal | Valida al | Note |
|---|---|---|---|---|---|---|
| Rossi Mario | Lunedì | 2 | Disposizione | | | |
| Neri Sara | 14/09/2026 | 3 | Recupero permesso | | | solo questa settimana |

La colonna **Giorno** accetta due cose: il nome del giorno della settimana, per la
disponibilità ricorrente da orario, oppure una data precisa, per una disponibilità
straordinaria. *Valida dal / al* permette di limitare una riga a un periodo (per esempio
un quadrimestre) senza doverla cancellare.

### Consigli di classe

| Classe | Docente | Disciplina | Ruolo |
|---|---|---|---|
| 3A | Rossi Mario | Matematica | Docente |
| 3A | Bianchi Anna | Italiano | Coordinatore |
| 3A | Gialli Paolo | Sostegno | Sostegno |

Una riga per ogni abbinamento docente-classe-disciplina. Chi ha solo ore a disposizione va
scritto una volta con la classe vuota, altrimenti non compare negli elenchi. È anche la fonte di tutti i
menu a tendina degli altri fogli: i nomi vanno scritti qui una volta sola e poi scelti
dall'elenco, così non nascono varianti di ortografia.

## Quando non serve un sostituto

Prima di cercare un sostituto lo script controlla, nell'ordine:

1. la classe è **in uscita**;
2. in classe resta un **compresente**, che non è a sua volta assente o accompagnatore;
3. la classe può **entrare dopo o uscire prima**: per le quinte alle prime e alle ultime ore è
   proposto comunque, per terze e quarte solo se non c'è nessun docente, per il biennio mai.
   Gli anni si cambiano nelle impostazioni.

## Come sceglie il sostituto

Fra i soli docenti che risultano disponibili in quell'ora, e che non siano assenti né
già impegnati altrove nella stessa ora, la preferenza è, nell'ordine:

1. docente del **consiglio di classe** che insegna anche la **stessa disciplina**;
2. docente del **consiglio di classe**;
3. docente della **stessa disciplina** in altre classi;
4. qualunque altro docente a disposizione.

A parità di profilo pesano il tipo di disponibilità (di norma prima i recuperi di
permesso, poi le ore di disposizione, poi chi è libero perché la sua classe è in uscita) e il carico già sostenuto, sia nella giornata sia
nei 30 giorni precedenti: a parità di titolo viene proposto chi ha sostituito di meno.
I docenti di sostegno sono impiegati solo se non resta nessun altro.

Due tipi di disponibilità fanno eccezione alla graduatoria e valgono come ultima
risorsa, perché hanno un costo — didattico o economico — che nessuna affinità compensa:

| Tipo | Quando viene proposto | Impostazione |
|---|---|---|
| ruolo **Sostegno** nei consigli di classe | solo se l'ora resterebbe scoperta | *Penalità docente di sostegno*, 500 |
| **A pagamento** | per ultimo, dopo ogni altra possibilità, sostegno compreso | *Penalità disponibilità a pagamento*, 1000 |

Le ore retribuite restano riconoscibili: la colonna *Criterio* riporta «(A pagamento)»,
il riepilogo a fine calcolo ne indica il numero e la stessa dicitura finisce nella
colonna *Motivazione* del documento. Se preferisci trattarle come le altre, basta azzerare la penalità.

Tutti i pesi sono numeri modificabili nel foglio **Impostazioni**, senza toccare il
codice. Le ore con meno candidati vengono assegnate per prime, così l'unico docente
possibile per un'ora difficile non viene consumato da un'ora che si sarebbe coperta
comunque.

## Installazione

1. Crea un nuovo foglio Google (`sheets.new`) e dagli un nome, per esempio *Sostituzioni
   2026/27*.
2. **Estensioni ▸ Apps Script**. Cancella il file `Codice.gs` che trovi già aperto.
3. Crea un file per ciascuno dei file in [src/](src/) (il pulsante **+ ▸ Script**),
   con lo stesso nome, e incollaci il contenuto. I prefissi numerici servono solo a
   tenere l'ordine leggibile.
4. In **Impostazioni progetto** spunta *Mostra il file manifest appsscript.json* e
   sostituisci il contenuto del manifest con quello di
   [src/appsscript.json](src/appsscript.json).
5. Salva e torna al foglio. Ricaricando la pagina compare il menu **📋 Sostituzioni**.
6. **📋 Sostituzioni ▸ Prepara il foglio**. Alla prima esecuzione Google chiede
   l'autorizzazione: è normale, lo script è tuo e gira con il tuo account.
7. **📋 Sostituzioni ▸ Crea documento modello**: genera un modello già impaginato e ne
   salva l'ID nelle impostazioni. Puoi aprirlo e personalizzarlo (logo, intestazione,
   firma del dirigente) purché lasci i segnaposto.
8. Compila **Consigli di classe**, **Disponibilità** e **Orario**.

Prima del punto 7 compila nelle impostazioni nome dell'istituto, intestazione e dirigente: il
modello li riporta così come sono scritti in quel momento.

### In alternativa, con clasp

```bash
npm install -g @google/clasp
clasp login
clasp create-script --title "Sostituzioni" --parentId ID_DEL_FOGLIO --rootDir src
clasp push --force
```

`.clasp.json` contiene l'ID del proprio script e non va pubblicato (è già in `.gitignore`).

### Il bottone

Nel foglio *Assenti*: **Inserisci ▸ Disegno**, disegna un rettangolo con la scritta
*Genera sostituzioni*, **Salva e chiudi**. Clicca il disegno, poi i tre puntini in alto
a destra ▸ **Assegna script** ▸ scrivi `calcolaECreaDocumento`.

## Uso quotidiano

1. Registri le assenze del giorno nel foglio **Assenti**: data e docente.
2. Premi il bottone. Lo script chiede la data (invio = oggi), riempie *Sostituto* e
   *Criterio* e crea il documento; una finestra riepiloga le ore coperte, quelle rimaste
   scoperte e il link al documento.
3. Se una proposta non va bene, scrivi tu il nome nella colonna *Sostituto* e **cancella
   il contenuto della colonna Criterio** (oppure scrivici la tua motivazione, che finirà nel
   documento): quella riga risulta decisa a mano e il calcolo
   non la tocca più. Poi usa *Solo documento* per rigenerare il prospetto.

Le altre voci di menu servono a separare i due passaggi: **Solo calcolo** scrive le
proposte nel foglio senza creare nulla su Drive, **Solo documento** genera il prospetto
da quello che c'è nel foglio, **Azzera le proposte del giorno** ricomincia da capo,
**Archivia i giorni passati** sposta nel foglio *Archivio* le righe con data precedente a oggi.

Rigenerare il documento per uno stesso giorno sostituisce le righe di quel giorno nello
Storico, quindi il conteggio dei carichi non viene falsato.

## Il documento modello

Un normale Google Doc con dei segnaposto fra doppie graffe. Quello creato dal menu riprende
il prospetto della vicepresidenza: numero di registro, avvertenze, righe raggruppate per
docente assente in ordine alfabetico, colonna per la firma. In più ha la **motivazione**,
cioè perché è stato scelto quel docente.

| Segnaposto | Contenuto |
|---|---|
| `{{REGISTRO}}` `{{ANNO_SCOLASTICO}}` | numero progressivo; rigenerando un giorno resta lo stesso |
| `{{GIORNO}}` `{{DATA}}` `{{DATA_ESTESA}}` `{{DATA_PUNTI}}` `{{GENERATO_IL}}` | date |
| `{{AVVISI}}` | classi in uscita; se non ce ne sono il paragrafo sparisce |
| `{{ISTITUTO}}` `{{LUOGO}}` `{{DIRIGENTE}}` | dalle impostazioni |
| `{{TOTALE_ORE}}` `{{ORE_SCOPERTE}}` | riepilogo |

Più una riga di tabella che contiene `{{DOCENTE_ASSENTE}}`, `{{ORA}}`, `{{CLASSE}}`,
`{{SOSTITUTO}}`, `{{MOTIVAZIONE}}`, `{{FIRMA}}` (facoltativi `{{DISCIPLINA}}` e `{{NOTE}}`):
viene ripetuta per ogni ora mantenendo la formattazione che le hai dato. I segnaposto generali
funzionano anche nell'intestazione e nel piè di pagina.

Il tipo di assenza (malattia, permesso…) non compare mai nel documento: resta nel foglio.

## Prove automatiche

I test simulano fogli e documento e si eseguono con Node, senza collegarsi a Google:

```bash
node test/prova_motore.js      # regole di scelta, orario, compresenze, uscite
node test/prova_documento.js   # modello, raggruppamento, registro, motivazione, storico
```

## Dati personali

Questo repository è pubblico: nomi dei docenti, orario e assenze stanno solo nel foglio
Google, non vanno mai aggiunti qui.
