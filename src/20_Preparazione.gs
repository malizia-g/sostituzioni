/**
 * Creazione e manutenzione della struttura del foglio di lavoro.
 * È sicura da rieseguire: non cancella i dati già inseriti.
 */

/** Voce di menu "Prepara il foglio". */
function preparaFoglio() {
  const ss = SpreadsheetApp.getActive();
  // Con un altro fuso, al mattino presto "oggi" sarebbe ancora il giorno prima.
  ss.setSpreadsheetTimeZone('Europe/Rome');

  preparaImpostazioni_(ss);
  const imp = leggiImpostazioni_(ss);
  const oreMax = Math.max(1, imp.numero('Numero di ore giornaliere') || 8);

  preparaConsigli_(ss);
  preparaOrario_(ss, oreMax);
  preparaElenchi_(ss); // prima dei fogli che ne usano le colonne per i menu a tendina
  preparaAssenti_(ss, oreMax);
  preparaDisponibilita_(ss, oreMax);
  preparaUscite_(ss, oreMax);
  preparaArchivio_(ss);
  preparaStorico_(ss);
  ordinaFogli_(ss);

  avvisa_('Foglio pronto',
    'Struttura creata o aggiornata.\n\n' +
    '1. Compila "Consigli di classe" (una riga per docente/classe/disciplina).\n' +
    '2. Compila "Disponibilità" con le ore a disposizione.\n' +
    '3. Incolla l\'orario delle lezioni in "Orario" (facoltativo, ma serve per compresenze e uscite).\n' +
    '4. Registra le assenze del giorno in "Assenti": con l\'orario bastano data e docente.\n' +
    '5. Usa il menu Sostituzioni ▸ Calcola e crea il documento.');
}

function foglioOCrea_(ss, nome) {
  let foglio = ss.getSheetByName(nome);
  if (!foglio) { foglio = ss.insertSheet(nome); }
  return foglio;
}

/** Scrive le intestazioni e applica lo stile della riga di testata. */
function intestazioni_(foglio, intestazioni) {
  const mancanti = intestazioni.length - foglio.getMaxColumns();
  if (mancanti > 0) { foglio.insertColumnsAfter(foglio.getMaxColumns(), mancanti); }
  foglio.getRange(1, 1, 1, intestazioni.length).setValues([intestazioni]);
  foglio.getRange(1, 1, 1, intestazioni.length)
    .setFontWeight('bold')
    .setBackground('#1f3864')
    .setFontColor('#ffffff')
    .setVerticalAlignment('middle');
  foglio.setFrozenRows(1);
  foglio.setRowHeight(1, 32);
  if (foglio.getMaxColumns() > intestazioni.length) {
    foglio.deleteColumns(intestazioni.length + 1, foglio.getMaxColumns() - intestazioni.length);
  }
}

function preparaAssenti_(ss, oreMax) {
  const foglio = foglioOCrea_(ss, FOGLI.ASSENTI);
  intestazioni_(foglio, INTESTAZIONI.ASSENTI);

  const righe = Math.max(foglio.getMaxRows() - 1, 1);
  foglio.getRange(2, COL_ASSENTI.DATA, righe, 1).setNumberFormat('dd/mm/yyyy');
  // Formato testo: "2-4" non deve diventare il 2 aprile.
  foglio.getRange(2, COL_ASSENTI.ORA, righe, 1).setNumberFormat('@').setHorizontalAlignment('center');
  // Niente menu a tendina: sono valide anche forme come "2-4" e "1, 3".
  foglio.getRange(2, COL_ASSENTI.ORA, righe, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireFormulaSatisfied('=REGEXMATCH(TO_TEXT($B2);"^ *[0-9]+ª?( *[-,;] *[0-9]+ª?)* *$")')
    .setHelpText('Un\'ora (3), un intervallo (2-4) o un elenco (1, 3). Vuoto = tutta la giornata.')
    .setAllowInvalid(true).build());
  foglio.getRange(1, COL_ASSENTI.ORA).setNote('Con il foglio "Orario" compilato bastano data e docente: ' +
    'le ore e le classi si aggiungono da sole.\nPer un\'assenza parziale scrivi le ore ("2-4" oppure "1, 3") ' +
    'e scegli il tipo "' + TIPO_PERMESSO_ORARIO + '".');
  foglio.getRange(1, COL_ASSENTI.CRITERIO).setNote('Diventa la colonna "Motivazione" del documento.\n' +
    'Se scrivi tu il sostituto, cancella il criterio o scrivi la tua motivazione: la riga non viene più ricalcolata.');
  validazioneDaRange_(foglio, COL_ASSENTI.CLASSE, 'A');     // classi
  validazioneDaRange_(foglio, COL_ASSENTI.DOCENTE, 'B');    // docenti
  validazioneDaRange_(foglio, COL_ASSENTI.DISCIPLINA, 'C'); // discipline
  validazioneElenco_(foglio.getRange(2, COL_ASSENTI.TIPO, righe, 1), TIPI_ASSENZA);

  // Le due colonne di output sono compilate dallo script: sfondo grigio per distinguerle.
  foglio.getRange(2, COL_ASSENTI.SOSTITUTO, righe, 2).setBackground('#f3f3f3');

  // Evidenzia in rosso le ore rimaste scoperte.
  // Evidenzia in giallo entrate posticipate e uscite anticipate: vanno comunicate alle famiglie.
  const intervallo = foglio.getRange(2, 1, righe, INTESTAZIONI.ASSENTI.length);
  const orarioRidotto = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=REGEXMATCH(TO_TEXT($H2);"^(ENTRA|ESCE)")')
    .setBackground('#fff2cc')
    .setRanges([intervallo])
    .build();
  const regola = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($D2<>"";$H2="")')
    .setBackground('#fce8e6')
    .setRanges([intervallo])
    .build();
  foglio.setConditionalFormatRules([regola, orarioRidotto]);

  larghezze_(foglio, [95, 55, 90, 200, 180, 130, 220, 200, 260]);
  return foglio;
}

function preparaDisponibilita_(ss, oreMax) {
  const foglio = foglioOCrea_(ss, FOGLI.DISPONIBILITA);
  intestazioni_(foglio, INTESTAZIONI.DISPONIBILITA);

  const righe = Math.max(foglio.getMaxRows() - 1, 1);
  validazioneDaRange_(foglio, 1, 'B'); // docenti
  // Il giorno accetta sia il nome del giorno (ricorrente) sia una data singola:
  // niente validazione rigida, solo una nota esplicativa.
  foglio.getRange(1, 2).setNote('Nome del giorno (es. "Lunedì") per una disponibilità ricorrente,\n' +
    'oppure una data gg/mm/aaaa per una disponibilità valida solo quel giorno.');
  validazioneElenco_(foglio.getRange(2, 3, righe, 1), serieOre_(oreMax));
  validazioneElenco_(foglio.getRange(2, 4, righe, 1), TIPI_DISPONIBILITA);
  foglio.getRange(2, 5, righe, 2).setNumberFormat('dd/mm/yyyy');
  foglio.getRange(1, 5).setNote('Facoltativi: limitano la validità della riga a un periodo (es. un quadrimestre).');

  larghezze_(foglio, [200, 120, 55, 170, 100, 100, 240]);
  return foglio;
}

function preparaConsigli_(ss) {
  const foglio = foglioOCrea_(ss, FOGLI.CONSIGLI);
  intestazioni_(foglio, INTESTAZIONI.CONSIGLI);

  const righe = Math.max(foglio.getMaxRows() - 1, 1);
  validazioneElenco_(foglio.getRange(2, 4, righe, 1), RUOLI);
  foglio.getRange(1, 1).setNote('Una riga per ogni abbinamento docente-classe-disciplina.\n' +
    'È la fonte degli elenchi a tendina degli altri fogli.\n' +
    'Chi ha solo ore a disposizione va scritto con la classe vuota.');

  larghezze_(foglio, [90, 220, 220, 140]);
  return foglio;
}

function preparaOrario_(ss, oreMax) {
  const foglio = foglioOCrea_(ss, FOGLI.ORARIO);
  intestazioni_(foglio, INTESTAZIONI.ORARIO);
  const righe = Math.max(foglio.getMaxRows() - 1, 1);
  validazioneElenco_(foglio.getRange(2, 2, righe, 1), GIORNI.slice(1));
  validazioneElenco_(foglio.getRange(2, 3, righe, 1), serieOre_(oreMax));
  foglio.getRange(1, 1).setNote('Una riga per ogni ora di lezione di ogni docente (i compresenti hanno ciascuno la propria).\n' +
    'Due classi insieme si scrivono "3A MEC/3C EL".');
  larghezze_(foglio, [220, 110, 55, 130, 220, 110]);
  return foglio;
}

function preparaUscite_(ss, oreMax) {
  const foglio = foglioOCrea_(ss, FOGLI.USCITE);
  intestazioni_(foglio, INTESTAZIONI.USCITE);
  const righe = Math.max(foglio.getMaxRows() - 1, 1);
  foglio.getRange(2, 1, righe, 1).setNumberFormat('dd/mm/yyyy');
  validazioneElenco_(foglio.getRange(2, 3, righe, 2), serieOre_(oreMax));
  foglio.getRange(1, 2).setNote('Una o più classi separate da virgola. I loro docenti si liberano e diventano disponibili.');
  foglio.getRange(1, 3).setNote('Vuoto = tutta la giornata.');
  foglio.getRange(1, 5).setNote('Cognome e nome come nel foglio "Orario", separati da virgola: non vengono proposti come sostituti.');
  larghezze_(foglio, [95, 180, 80, 80, 300, 260]);
  return foglio;
}

/** Assenze dei giorni passati, spostate qui dal menu "Archivia i giorni passati". */
function preparaArchivio_(ss) {
  const foglio = foglioOCrea_(ss, FOGLI.ARCHIVIO);
  intestazioni_(foglio, INTESTAZIONI.ASSENTI);
  const righe = Math.max(foglio.getMaxRows() - 1, 1);
  foglio.getRange(2, COL_ASSENTI.DATA, righe, 1).setNumberFormat('dd/mm/yyyy');
  foglio.getRange(2, COL_ASSENTI.ORA, righe, 1).setNumberFormat('@').setHorizontalAlignment('center');
  larghezze_(foglio, [95, 55, 90, 200, 180, 130, 220, 200, 260]);
  return foglio;
}

function preparaStorico_(ss) {
  const foglio = foglioOCrea_(ss, FOGLI.STORICO);
  intestazioni_(foglio, INTESTAZIONI.STORICO);
  foglio.getRange(2, 1, Math.max(foglio.getMaxRows() - 1, 1), 1).setNumberFormat('dd/mm/yyyy');
  foglio.getRange(1, 1).setNote('Compilato automaticamente a ogni documento generato.\n' +
    'Serve a distribuire equamente le sostituzioni: non modificarlo a mano.');
  larghezze_(foglio, [95, 55, 90, 200, 200, 260, 140, 260, 70]);
  return foglio;
}

/**
 * Foglio nascosto con gli elenchi univoci ricavati dai consigli di classe:
 * A = classi, B = docenti, C = discipline. Alimenta i menu a tendina.
 */
function preparaElenchi_(ss) {
  const foglio = foglioOCrea_(ss, FOGLI.ELENCHI);
  foglio.clear();
  foglio.getRange(1, 1, 1, 3).setValues([['Classi', 'Docenti', 'Discipline']]).setFontWeight('bold');

  // IFERROR: finché i fogli sono vuoti la formula non deve mostrare errori.
  // Gli argomenti sono separati da ";": con la virgola la formula non funziona nei fogli
  // in italiano, mentre il punto e virgola è accettato con qualunque impostazione.
  // Colonne corrispondenti in "Consigli di classe" e "Orario" (che contiene anche classi abbinate).
  [['A', 'D', ';"//"'], ['B', 'A', ''], ['C', 'E', '']].forEach(function (colonne, indice) {
    foglio.getRange(2, indice + 1).setFormula(formulaElenco_(colonne[0], colonne[1], colonne[2]));
  });

  foglio.hideSheet();
  return foglio;
}

/** Valori unici, in ordine, di una colonna dei consigli di classe e della corrispondente dell'orario. */
function formulaElenco_(colonnaConsigli, colonnaOrario, altro) {
  const area = function (foglio, colonna) { return "'" + foglio + "'!" + colonna + '2:' + colonna; };
  const valori = '{' + area(FOGLI.CONSIGLI, colonnaConsigli) + ';' + area(FOGLI.ORARIO, colonnaOrario) + altro + '}';
  return '=IFERROR(QUERY(SORT(UNIQUE(' + valori + '));"select Col1 where Col1 is not null and Col1 <> \'\'";0);"")';
}

function preparaImpostazioni_(ss) {
  const foglio = foglioOCrea_(ss, FOGLI.IMPOSTAZIONI);
  const esistenti = {};
  if (foglio.getLastRow() > 1) {
    foglio.getRange(2, 1, foglio.getLastRow() - 1, 2).getValues().forEach(function (riga) {
      const chiave = String(riga[0]).trim();
      if (chiave) { esistenti[chiave] = riga[1]; }
    });
  }

  foglio.clear();
  intestazioni_(foglio, ['Impostazione', 'Valore', 'A cosa serve']);

  const righe = IMPOSTAZIONI_DEFAULT.map(function (riga) {
    const valore = esistenti[riga[0]] !== undefined && String(esistenti[riga[0]]).trim() !== ''
      ? esistenti[riga[0]] : riga[1];
    return [riga[0], valore, riga[2]];
  });
  foglio.getRange(2, 1, righe.length, 3).setValues(righe);
  foglio.getRange(2, 2, righe.length, 1).setBackground('#fff2cc').setHorizontalAlignment('left');
  foglio.getRange(2, 3, righe.length, 1).setFontColor('#666666').setWrap(true);
  larghezze_(foglio, [300, 260, 520]);
  return foglio;
}

/** Mette i fogli nell'ordine di lavoro abituale. */
function ordinaFogli_(ss) {
  [FOGLI.ASSENTI, FOGLI.USCITE, FOGLI.DISPONIBILITA, FOGLI.ORARIO, FOGLI.CONSIGLI, FOGLI.ARCHIVIO, FOGLI.STORICO, FOGLI.IMPOSTAZIONI]
    .forEach(function (nome, indice) {
      const foglio = ss.getSheetByName(nome);
      if (foglio) {
        ss.setActiveSheet(foglio);
        ss.moveActiveSheet(indice + 1);
      }
    });
  ss.setActiveSheet(ss.getSheetByName(FOGLI.ASSENTI));
}

function serieOre_(oreMax) {
  const ore = [];
  for (let i = 1; i <= oreMax; i++) { ore.push(String(i)); }
  return ore;
}

function validazioneElenco_(range, valori) {
  range.setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(valori, true).setAllowInvalid(true).build());
}

/** Menu a tendina alimentato da una colonna del foglio Elenchi. */
function validazioneDaRange_(foglio, colonna, colonnaElenchi) {
  const righe = Math.max(foglio.getMaxRows() - 1, 1);
  const origine = foglio.getParent().getSheetByName(FOGLI.ELENCHI);
  if (!origine) { return; }
  foglio.getRange(2, colonna, righe, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInRange(origine.getRange(colonnaElenchi + '2:' + colonnaElenchi), true)
      .setAllowInvalid(true)
      .build());
}

function larghezze_(foglio, larghezze) {
  larghezze.forEach(function (larghezza, i) { foglio.setColumnWidth(i + 1, larghezza); });
}
