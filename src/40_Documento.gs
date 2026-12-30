/**
 * Generazione del documento giornaliero delle sostituzioni a partire da un
 * Google Doc usato come modello, e creazione del modello stesso.
 *
 * Il modello predefinito segue il prospetto della vicepresidenza (registro numerato,
 * righe raggruppate per docente assente, colonna per la firma) con in più la motivazione.
 *
 * Segnaposto riconosciuti nel modello (corpo, intestazione e piè di pagina):
 *   {{ISTITUTO}} {{REGISTRO}} {{ANNO_SCOLASTICO}} {{AVVISI}}
 *   {{DATA}} {{DATA_ESTESA}} {{DATA_PUNTI}} {{GIORNO}} {{GENERATO_IL}}
 *   {{LUOGO}} {{DIRIGENTE}} {{TOTALE_ORE}} {{ORE_SCOPERTE}}
 * e, in una riga di tabella che viene ripetuta per ogni ora:
 *   {{ORA}} {{CLASSE}} {{DOCENTE_ASSENTE}} {{DISCIPLINA}} {{SOSTITUTO}} {{MOTIVAZIONE}} {{NOTE}} {{FIRMA}}
 *
 * Il tipo di assenza (malattia, permesso...) non ha un segnaposto: il documento viene
 * letto da tutti i docenti e quel dato resta solo nel foglio "Assenti".
 */

/**
 * Crea il documento del giorno leggendo ciò che è scritto nel foglio Assenti
 * (comprese le correzioni manuali) e registra l'esito nello Storico.
 *
 * @param {!Date} data giorno di riferimento.
 * @return {{url: string, nome: string, righe: number, registro: string}}
 */
function creaDocumento_(data) {
  const ss = SpreadsheetApp.getActive();
  const imp = leggiImpostazioni_(ss);
  const assenze = leggiAssenzeDelGiorno_(ss, data);

  if (!assenze.length) {
    throw new Error('Nessuna assenza registrata per il ' + dataItaliana_(data) + '.');
  }

  const idModello = imp.testo('ID documento template');
  if (!idModello) {
    throw new Error('Manca l\'ID del documento modello.\n\n' +
      'Usa Sostituzioni ▸ Crea documento modello, oppure incolla l\'ID del tuo modello ' +
      'nel foglio "' + FOGLI.IMPOSTAZIONI + '".');
  }

  const registro = numeroRegistro_(ss, imp, data);
  const nome = (imp.testo('Prefisso nome documento') || 'Sostituzioni') + ' - ' + dataItaliana_(data);
  const copia = copiaModello_(idModello, nome, imp.testo('ID cartella di destinazione'));
  const doc = DocumentApp.openById(copia.getId());

  const generali = datiGenerali_(imp, data, assenze, registro.numero, leggiUscite_(ss, data).avvisi);
  const righe = righeDocumento_(assenze, nomiBrevi_(ss), indicizzaConsigli_(ss).ruoloPerDocente);

  if (!generali.AVVISI) { togliParagrafo_(doc.getBody(), '{{AVVISI}}'); }
  [doc.getBody(), doc.getHeader(), doc.getFooter()].forEach(function (sezione) {
    if (!sezione) { return; }
    Object.keys(generali).forEach(function (chiave) {
      sostituisci_(sezione, chiave, generali[chiave]);
    });
  });

  if (!riempiTabella_(doc.getBody(), righe)) {
    elencoDiRiserva_(doc.getBody(), righe);
  }

  doc.saveAndClose();
  registraStorico_(ss, data, assenze, copia.getUrl(), registro.numero);
  if (registro.nuovo) { scriviImpostazione_(ss, 'Prossimo numero di registro', registro.numero + 1); }

  return { url: copia.getUrl(), nome: nome, righe: righe.length, registro: String(registro.numero) };
}

/** Valori dei segnaposto che non dipendono dalla singola riga. */
function datiGenerali_(imp, data, assenze, numero, avvisi) {
  const scoperte = assenze.filter(function (a) { return !a.sostituto && !senzaClasse_(a.classe); });
  return {
    ISTITUTO: imp.testo('Nome istituto').split('|').map(function (p) { return p.trim(); }).join(' '),
    REGISTRO: String(numero),
    ANNO_SCOLASTICO: imp.testo('Anno scolastico'),
    AVVISI: (avvisi || []).join(' '),
    DATA: dataItaliana_(data),
    DATA_ESTESA: dataEstesa_(data).toUpperCase(),
    DATA_PUNTI: dataItaliana_(data).replace(/\//g, '.'),
    GIORNO: giornoSettimana_(data).toUpperCase(),
    GENERATO_IL: Utilities.formatDate(new Date(), fusoOrario_(), 'dd/MM/yyyy HH:mm'),
    LUOGO: imp.testo('Luogo'),
    DIRIGENTE: imp.testo('Dirigente scolastico'),
    TOTALE_ORE: String(assenze.filter(function (a) { return !senzaClasse_(a.classe); }).length),
    ORE_SCOPERTE: scoperte.length
      ? scoperte.map(function (a) { return a.ora + 'ª ' + a.classe; }).join(', ')
      : 'nessuna'
  };
}

/**
 * Righe della tabella: docenti assenti in ordine alfabetico, ore in ordine, nome del
 * docente solo sulla sua prima riga, come nei prospetti della vicepresidenza.
 * ITP, sostegno e compresenti le cui ore restano tutte al collega occupano una riga sola.
 */
function righeDocumento_(assenze, breve, ruoli) {
  const daUnire = {};
  assenze.forEach(function (a) {
    const chiave = normalizza_(a.docente);
    const unibile = /^(itp|sostegno|compresenza)$/.test(normalizza_((ruoli || {})[chiave])) && inCompresenza_(a.sostituto);
    daUnire[chiave] = daUnire[chiave] !== false && unibile;
  });
  const visti = {};
  const elenco = assenze.map(function (a) {
    const chiave = normalizza_(a.docente);
    if (!daUnire[chiave]) { return a; }
    if (visti[chiave]) { return null; }
    visti[chiave] = true;
    return Object.assign({}, a, { ora: 0, ore: [], classe: '//', disciplina: '', sostituto: 'COMPRESENZA', criterio: '', unita: true });
  }).filter(function (a) { return a; });

  const ordinate = elenco.sort(function (a, b) {
    return normalizza_(a.docente).localeCompare(normalizza_(b.docente)) || a.ora - b.ora;
  });
  let precedente = null;
  return ordinate.map(function (a) {
    const docente = normalizza_(a.docente);
    const primo = docente !== precedente;
    precedente = docente;
    const vuota = senzaClasse_(a.classe);
    return {
      ORA: a.ore.length ? a.ore.join(', ') : '//',
      CLASSE: a.classe,
      DOCENTE_ASSENTE: primo ? breve(a.docente) : '',
      DISCIPLINA: a.disciplina,
      SOSTITUTO: a.unita ? a.sostituto : vuota ? '' : (sostitutoBreve_(a.sostituto, breve) || 'DA ASSEGNARE'),
      MOTIVAZIONE: vuota ? '' : motivazione_(a.criterio),
      NOTE: a.note,
      FIRMA: ''
    };
  });
}

function sostitutoBreve_(sostituto, breve) {
  const testo = String(sostituto).trim();
  if (inCompresenza_(testo) && testo.slice(-SUFFISSO_COMPRESENZA.length) === SUFFISSO_COMPRESENZA) {
    return breve(testo.slice(0, -SUFFISSO_COMPRESENZA.length)) + SUFFISSO_COMPRESENZA;
  }
  return breve(testo);
}

/**
 * Motivo della scelta, leggibile da chi riceve il prospetto. Un criterio scritto a mano
 * viene riportato così com'è.
 */
function motivazione_(criterio) {
  const testo = String(criterio || '').trim();
  if (testo.indexOf(MARCA_AUTO) !== 0) { return testo; }
  const m = testo.slice(MARCA_AUTO.length).match(/^(.*?)(?: \(([^)]*)\))?$/);
  const tipo = m[2] || '';
  let motivo = m[1] === 'docente a disposizione' ? '' : m[1];
  // "A disposizione" è il caso normale: si scrive solo se non c'è altro da dire.
  if (tipo && (normalizza_(tipo) !== 'disposizione' || !motivo)) {
    const voce = normalizza_(tipo) === 'disposizione' ? 'a disposizione'
      : (tipo === TIPO_CLASSE_IN_USCITA ? 'libero per uscita' : tipo.toLowerCase());
    motivo += (motivo ? '; ' : '') + voce;
  }
  return motivo.charAt(0).toUpperCase() + motivo.slice(1);
}

/** Numero di registro: quello già usato se il giorno era stato generato, altrimenti il prossimo. */
function numeroRegistro_(ss, imp, data) {
  const foglio = ss.getSheetByName(FOGLI.STORICO);
  if (foglio) {
    const chiave = chiaveData_(data);
    const gia = leggiFoglio_(ss, FOGLI.STORICO).filter(function (r) {
      return chiaveData_(r['Data']) === chiave && Number(r['Registro']) > 0;
    })[0];
    if (gia) { return { numero: Number(gia['Registro']), nuovo: false }; }
  }
  return { numero: Math.max(1, imp.numero('Prossimo numero di registro')), nuovo: true };
}

/** Elimina il paragrafo che contiene il testo indicato. */
function togliParagrafo_(corpo, testo) {
  corpo.getParagraphs().forEach(function (p) {
    if (p.getText().trim() === testo) { p.removeFromParent(); }
  });
}

/** Copia il modello nella cartella indicata (o nel Drive principale se non impostata). */
function copiaModello_(idModello, nome, idCartella) {
  const modello = DriveApp.getFileById(idModello);
  if (idCartella) {
    return modello.makeCopy(nome, DriveApp.getFolderById(idCartella));
  }
  return modello.makeCopy(nome);
}

/** Sostituisce un segnaposto, con le parentesi graffe protette dal motore delle espressioni regolari. */
function sostituisci_(sezione, chiave, valore) {
  sezione.replaceText('\\{\\{' + chiave + '\\}\\}', String(valore === null || valore === undefined ? '' : valore));
}

/**
 * Trova la riga di tabella che contiene {{ORA}} e la ripete per ogni sostituzione.
 * @return {boolean} true se la tabella modello è stata trovata.
 */
function riempiTabella_(corpo, righe) {
  const tabelle = corpo.getTables();

  for (let t = 0; t < tabelle.length; t++) {
    const tabella = tabelle[t];
    let indiceModello = -1;
    for (let r = 0; r < tabella.getNumRows(); r++) {
      if (tabella.getRow(r).getText().indexOf('{{ORA}}') !== -1) { indiceModello = r; break; }
    }
    if (indiceModello === -1) { continue; }

    const modello = tabella.getRow(indiceModello);
    righe.forEach(function (riga, i) {
      const nuova = modello.copy();
      Object.keys(riga).forEach(function (chiave) { sostituisci_(nuova, chiave, riga[chiave]); });
      tabella.insertTableRow(indiceModello + 1 + i, nuova);
    });
    modello.removeFromParent();
    return true;
  }
  return false;
}

/** Se il modello non contiene la tabella con i segnaposto, scrive comunque l'elenco in fondo. */
function elencoDiRiserva_(corpo, righe) {
  corpo.appendParagraph('Sostituzioni').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  righe.forEach(function (riga) {
    corpo.appendListItem(riga.ORA + 'ª ora · ' + riga.CLASSE + (riga.DOCENTE_ASSENTE ? ' · ' + riga.DOCENTE_ASSENTE : '') +
      ' → ' + riga.SOSTITUTO + (riga.MOTIVAZIONE ? ' (' + riga.MOTIVAZIONE + ')' : ''))
      .setGlyphType(DocumentApp.GlyphType.BULLET);
  });
}

/** Registra nello Storico le ore del giorno (quelle scoperte restano senza sostituto). */
function registraStorico_(ss, data, assenze, url, registro) {
  const foglio = ss.getSheetByName(FOGLI.STORICO);
  if (!foglio) { return; }
  intestazioni_(foglio, INTESTAZIONI.STORICO); // i fogli creati con una versione precedente non hanno "Registro"

  const chiaveOggi = chiaveData_(data);
  // Elimina eventuali registrazioni precedenti dello stesso giorno: il documento
  // può essere rigenerato più volte e lo storico non deve contare doppio.
  if (foglio.getLastRow() > 1) {
    const date = foglio.getRange(2, 1, foglio.getLastRow() - 1, 1).getValues();
    for (let i = date.length - 1; i >= 0; i--) {
      if (chiaveData_(date[i][0]) === chiaveOggi) { foglio.deleteRow(i + 2); }
    }
  }

  const generatoIl = new Date();
  const righe = assenze
    .map(function (a) {
      return [data, a.ora, a.classe, a.docente, a.sostituto,
        String(a.criterio).replace(MARCA_AUTO, ''), generatoIl, url, registro];
    });

  if (righe.length) {
    foglio.getRange(foglio.getLastRow() + 1, 1, righe.length, INTESTAZIONI.STORICO.length).setValues(righe);
  }
}

/**
 * Crea un documento modello già impaginato e ne salva l'ID nelle impostazioni.
 * Voce di menu "Crea documento modello".
 */
function creaDocumentoModello() {
  const ss = SpreadsheetApp.getActive();
  const imp = leggiImpostazioni_(ss);

  const istituto = imp.testo('Nome istituto').split('|').map(function (r) { return r.trim(); });
  const doc = DocumentApp.create('Modello sostituzioni - ' + istituto.join(' '));
  const corpo = doc.getBody();
  corpo.clear();
  corpo.setMarginTop(28).setMarginBottom(28).setMarginLeft(42).setMarginRight(42);

  const centro = DocumentApp.HorizontalAlignment.CENTER;
  const scrivi = function (testo, dimensione, grassetto, dopo) {
    const p = corpo.appendParagraph(testo);
    p.setAlignment(centro).setSpacingBefore(0).setSpacingAfter(dopo || 0).setLineSpacing(1);
    p.editAsText().setFontFamily('Calibri').setFontSize(dimensione).setBold(!!grassetto);
    return p;
  };

  // Testata
  const stemma = corpo.appendParagraph('');
  stemma.setAlignment(centro);
  stemma.appendInlineImage(Utilities.newBlob(Utilities.base64Decode(EMBLEMA_PNG), 'image/png', 'emblema.png'))
    .setWidth(29).setHeight(34);
  scrivi('Ministero dell’Istruzione e del Merito', 8);
  istituto.forEach(function (riga, i) { scrivi(riga, 8, i === istituto.length - 1); });
  imp.testo('Intestazione').split('|').forEach(function (riga) {
    if (riga.trim()) { scrivi(riga.trim(), 8); }
  });

  // Titolo e avvertenze
  scrivi('Registro Disposizioni Sostituzioni N. {{REGISTRO}}/{{ANNO_SCOLASTICO}}', 13, true).setSpacingBefore(10);
  scrivi('SUPPLENZE DISPOSTE PER IL GIORNO {{GIORNO}} {{DATA_ESTESA}}', 12, true, 6);
  scrivi('Queste possono subire variazioni anche durante il corso della giornata, pertanto è necessario ' +
    'mantenersi aggiornati ricontrollando il quadro delle sostituzioni disponibile online.', 11, false, 4);
  scrivi('L’assegnazione di supplenza comporta lo svolgimento di un’ora di lezione, anche indipendentemente ' +
    'dalla materia del docente sostituito, da registrare su RE Axios.', 11, true, 4);
  scrivi('Si ricorda di firmare per presa visione il foglio delle sostituzioni che sarà esposto in portineria.', 11, true, 6);
  scrivi('{{AVVISI}}', 11, true, 6).editAsText().setBackgroundColor('#ffff00');

  // Tabella: la seconda riga viene ripetuta per ogni ora.
  const tabella = corpo.appendTable([
    ['INSEGNANTE ASSENTE', 'ORA', 'CLASSE', 'SUPPLENTE', 'MOTIVAZIONE', 'FIRMA (per presa visione)'],
    ['{{DOCENTE_ASSENTE}}', '{{ORA}}', '{{CLASSE}}', '{{SOSTITUTO}}', '{{MOTIVAZIONE}}', '{{FIRMA}}']
  ]);
  tabella.setBorderColor('#000000').setBorderWidth(0.5);
  [104, 30, 58, 134, 100, 85].forEach(function (larghezza, i) { tabella.setColumnWidth(i, larghezza); });
  for (let r = 0; r < 2; r++) {
    for (let c = 0; c < 6; c++) {
      const cella = tabella.getRow(r).getCell(c);
      cella.setPaddingTop(2).setPaddingBottom(2).setPaddingLeft(4).setPaddingRight(4)
        .setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
      const p = cella.getChild(0).asParagraph();
      p.setSpacingBefore(0).setSpacingAfter(0).setLineSpacing(1);
      if (c === 1 || c === 2 || r === 0) { p.setAlignment(centro); }
      p.editAsText().setFontFamily('Calibri').setFontSize(r === 0 || c === 4 ? 9 : 10).setBold(r === 0 || c === 0);
    }
  }

  // Calce
  scrivi('{{LUOGO}}, {{DATA_PUNTI}}', 10).setAlignment(DocumentApp.HorizontalAlignment.LEFT).setSpacingBefore(12);
  const calce = function (testo, dimensione, corsivo) {
    const p = scrivi(testo, dimensione);
    p.setIndentStart(300).setIndentFirstLine(300);
    p.editAsText().setItalic(corsivo);
  };
  calce('La Dirigente Scolastica', 11, false);
  calce('{{DIRIGENTE}}', 11, false);
  calce('Firma autografa sostituita a mezzo stampa', 7, true);
  calce('ai sensi dell’art. 3 comma 2 del D. Lgs. 39/1993', 7, true);

  // Il paragrafo vuoto iniziale lasciato da clear() si può togliere solo ora.
  const primo = corpo.getChild(0);
  if (primo.getType() === DocumentApp.ElementType.PARAGRAPH && !primo.asParagraph().getNumChildren()) {
    primo.removeFromParent();
  }

  doc.saveAndClose();
  scriviImpostazione_(ss, 'ID documento template', doc.getId());

  // DocumentApp.create salva sempre nella radice del Drive: se è impostata una
  // cartella di destinazione, il modello va messo lì insieme ai documenti generati.
  let posizione = 'nella cartella principale del tuo Drive';
  const idCartella = imp.testo('ID cartella di destinazione');
  if (idCartella) {
    const cartella = DriveApp.getFolderById(idCartella);
    DriveApp.getFileById(doc.getId()).moveTo(cartella);
    posizione = 'nella cartella "' + cartella.getName() + '"';
  }

  avvisa_('Modello creato',
    'Ho creato il documento "' + doc.getName() + '" ' + posizione +
    ' e ne ho salvato l\'ID nelle impostazioni.\n\n' +
    'Puoi aprirlo e personalizzarlo (logo, intestazione, firme): basta non cancellare ' +
    'i segnaposto fra doppie parentesi graffe.\n\n' + doc.getUrl());
}
