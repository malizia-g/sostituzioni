/**
 * Archivio: sposta dal foglio "Assenti" al foglio "Archivio" le righe dei giorni passati.
 * Lo Storico non cambia, quindi carichi di lavoro e numeri di registro restano validi.
 */

/**
 * Righe da archiviare: quelle con data precedente a oggi. Le righe senza una data
 * riconoscibile restano dove sono.
 * @return {{passate: !Array, restanti: !Array, giorni: !Array<string>, senzaDocumento: !Array<string>}}
 */
function selezionaPassate_(ss, oggi) {
  const foglio = ss.getSheetByName(FOGLI.ASSENTI);
  const esito = { passate: [], restanti: [], giorni: [], senzaDocumento: [] };
  if (!foglio || foglio.getLastRow() < 2) { return esito; }

  const generati = {};
  if (ss.getSheetByName(FOGLI.STORICO)) {
    leggiFoglio_(ss, FOGLI.STORICO).forEach(function (r) { generati[chiaveData_(r['Data'])] = true; });
  }
  const limite = chiaveData_(oggi);
  const visti = {};
  foglio.getRange(2, 1, foglio.getLastRow() - 1, INTESTAZIONI.ASSENTI.length).getValues().forEach(function (riga) {
    if (riga.every(function (v) { return String(v).trim() === ''; })) { return; }
    const chiave = chiaveData_(riga[COL_ASSENTI.DATA - 1]);
    if (!chiave || chiave >= limite) { esito.restanti.push(riga); return; }
    esito.passate.push(riga);
    if (!visti[chiave]) {
      visti[chiave] = true;
      esito.giorni.push(dataItaliana_(riga[COL_ASSENTI.DATA - 1]));
      if (!generati[chiave]) { esito.senzaDocumento.push(dataItaliana_(riga[COL_ASSENTI.DATA - 1])); }
    }
  });
  return esito;
}

/** Copia le righe passate nell'archivio e solo dopo le toglie da "Assenti". */
function spostaInArchivio_(ss, selezione) {
  if (!selezione.passate.length) { return; }
  accodaRighe_(ss.getSheetByName(FOGLI.ARCHIVIO) || preparaArchivio_(ss), selezione.passate);
  SpreadsheetApp.flush(); // se qualcosa va storto, meglio una riga doppia che una riga persa

  // Si riscrivono i valori invece di eliminare le righe: menu a tendina e colori restano al loro posto.
  const foglio = ss.getSheetByName(FOGLI.ASSENTI);
  const colonne = INTESTAZIONI.ASSENTI.length;
  foglio.getRange(2, 1, foglio.getLastRow() - 1, colonne).clearContent();
  if (selezione.restanti.length) {
    foglio.getRange(2, 1, selezione.restanti.length, colonne).setValues(selezione.restanti);
  }
}
