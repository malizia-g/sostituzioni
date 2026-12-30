// Verifica del documento: modello, raggruppamento per docente, registro, motivazione, storico.
const fs = require('fs');
const path = require('path');
const assert = require('assert');
process.env.TZ = 'Europe/Rome';
const fintoDoc = require('./documento_finto.js')();

function Foglio(v) { this.v = v; }
Foglio.prototype = {
  getLastRow: function () { return this.v.length; },
  getMaxRows: function () { return this.max || 1000; },
  insertRowsAfter: function (dopo, quante) { this.max = this.getMaxRows() + quante; },
  getLastColumn: function () { return this.v[0].length; },
  deleteRow: function (r) { this.v.splice(r - 1, 1); },
  appendRow: function (r) { this.v.push(r); },
  getRange: function (r, c, nr, nc) {
    const v = this.v;
    assert.ok(r + (nr || 1) - 1 <= this.getMaxRows(), 'scrittura oltre l\'ultima riga del foglio');
    return {
      getValues: function () {
        const out = [];
        for (let i = 0; i < (nr || 1); i++) {
          const riga = [];
          for (let j = 0; j < (nc || 1); j++) { const x = (v[r - 1 + i] || [])[c - 1 + j]; riga.push(x === undefined ? '' : x); }
          out.push(riga);
        }
        return out;
      },
      clearContent: function () {
        for (let i = 0; i < (nr || 1); i++) { for (let j = 0; j < (nc || 1); j++) { if (v[r - 1 + i]) { v[r - 1 + i][c - 1 + j] = ''; } } }
        while (v.length && v[v.length - 1].every(function (x) { return x === ''; })) { v.pop(); }
      },
      setValue: function (x) { v[r - 1][c - 1] = x; },
      setValues: function (b) {
        b.forEach(function (riga, i) {
          if (!v[r - 1 + i]) { v[r - 1 + i] = []; }
          riga.forEach(function (x, j) { v[r - 1 + i][c - 1 + j] = x; });
        });
      }
    };
  }
};
const fogli = {};
const ss = { getSheetByName: function (n) { return fogli[n] || null; }, getSpreadsheetTimeZone: function () { return 'Europe/Rome'; } };
const Utilities = {
  formatDate: function (d, tz, f) {
    const due = function (n) { return String(n).padStart(2, '0'); };
    if (f === 'u') { return String(d.getDay() || 7); }
    return f.replace('yyyy', d.getFullYear()).replace('MM', due(d.getMonth() + 1)).replace('dd', due(d.getDate()))
      .replace('HH', due(d.getHours())).replace('mm', due(d.getMinutes()));
  },
  base64Decode: function (s) { return Buffer.from(s, 'base64'); },
  newBlob: function (b) { return b; }
};
const src = path.join(__dirname, '..', 'src');
const codice = fs.readdirSync(src).filter(function (f) { return /\.gs$/.test(f) && !/^(20|50)/.test(f); }).sort()
  .map(function (f) { return fs.readFileSync(path.join(src, f), 'utf8'); }).join('\n');
const api = new Function('SpreadsheetApp', 'Utilities', 'Logger', 'DocumentApp', 'DriveApp', 'intestazioni_',
  codice + '\nreturn { creaDocumento_, creaDocumentoModello, calcolaSostituzioni_, motivazione_, INTESTAZIONI, selezionaPassate_, spostaInArchivio_ };')(
  { getActive: function () { return ss; }, flush: function () {} }, Utilities, { log: function () {} }, fintoDoc.DocumentApp, fintoDoc.DriveApp,
  function (foglio, testata) { foglio.v[0] = testata.slice(); });

const MAR = new Date(2026, 8, 15, 12);
const MER = new Date(2026, 8, 16, 12);
fogli['Impostazioni'] = new Foglio([['Impostazione', 'Valore', ''], ['ID documento template', '', ''],
  ['Nome istituto', 'ISTITUTO | PROVA', ''], ['Prossimo numero di registro', 7, ''], ['Dirigente scolastico', 'Prof.ssa Prova', '']]);
fogli['Storico'] = new Foglio([api.INTESTAZIONI.STORICO.slice(0, 8)]); // versione precedente, senza "Registro"
fogli['Consigli di classe'] = new Foglio([['Classe', 'Docente', 'Disciplina', 'Ruolo'],
  ['3A', 'Verdi Luca', 'Informatica', ''], ['3A', 'Rossi Mario', 'Matematica', ''], ['3A', 'Rossi Anna', 'Inglese', ''], ['4B', 'De Santis Ugo', 'Storia', ''], ['3A', 'Tecnico Ida', 'Informatica', 'ITP']]);
fogli['Classi in uscita'] = new Foglio([api.INTESTAZIONI.USCITE, [MAR, '5C', 2, '', '', '']]);
const riga = function (data, ora, classe, docente, tipo, sostituto, criterio) {
  return [data, ora, classe, docente, 'Matematica', tipo, '', sostituto, criterio];
};
fogli['Assenti'] = new Foglio([api.INTESTAZIONI.ASSENTI,
  riga(MAR, 1, '3A', 'Verdi Luca', 'Malattia', 'De Santis Ugo', 'Auto · docente a disposizione (Disposizione)'),
  riga(MAR, 3, '3A', 'Rossi Mario', 'Malattia', 'Verdi Luca (compresenza)', 'Auto · compresenza'),
  riga(MAR, 2, '3A', 'Rossi Mario', 'Malattia', '', 'Auto · nessun docente disponibile'),
  riga(MAR, 4, '3A', 'Rossi Mario', 'Malattia', 'Rossi Anna', 'Scambio concordato'),
  riga(MAR, '', '//', 'De Santis Ugo', 'Malattia', '//', 'Auto · nessuna lezione da coprire'),
  riga(MAR, 1, '3A', 'Tecnico Ida', 'Malattia', 'Rossi Anna (compresenza)', 'Auto · compresenza'),
  riga(MAR, 2, '3A', 'Tecnico Ida', 'Malattia', 'Rossi Anna (compresenza)', 'Auto · compresenza'),
  riga(MER, 1, '3A', 'Verdi Luca', 'Malattia', 'Rossi Anna', 'Auto · consiglio di classe (Recupero permesso)')]);

api.creaDocumentoModello();
assert.strictEqual(fogli['Impostazioni'].v[1][1], 'doc1', 'l\'ID del modello finisce nelle impostazioni');

fogli['Storico'].max = 2; // foglio quasi pieno: le righe vanno aggiunte
const primo = api.creaDocumento_(MAR);
const corpo = fintoDoc.documenti.doc2.corpo;
const testo = corpo.getText();
const tabella = corpo.getTables()[0].figli.map(function (r) { return r.figli.map(function (c) { return c.getText(); }); });
console.log(testo.split('\n').slice(0, 12).join('\n'));
console.table(tabella);

assert.ok(!/\{\{|Malattia/.test(testo), 'nessun segnaposto rimasto e nessun motivo di assenza');
assert.ok(/N\. 7\/2026-27/.test(testo));
assert.ok(/MARTEDÌ 15 SETTEMBRE 2026/.test(testo));
assert.ok(/La classe 5C è in uscita dalla 2ª ora/.test(testo));
assert.deepStrictEqual(tabella.slice(1), [
  ['DE SANTIS', '//', '//', '', '', ''],
  ['ROSSI M.', '2', '3A', 'DA ASSEGNARE', 'Nessun docente disponibile', ''],
  ['', '3', '3A', 'VERDI (compresenza)', 'Compresenza', ''],
  ['', '4', '3A', 'ROSSI A.', 'Scambio concordato', ''],
  ['TECNICO', '//', '//', 'COMPRESENZA', '', ''],
  ['VERDI', '1', '3A', 'DE SANTIS', 'A disposizione', '']
]);
assert.strictEqual(primo.registro, '7');
assert.strictEqual(api.creaDocumento_(MAR).registro, '7', 'rigenerando il giorno il numero resta uguale');
assert.strictEqual(fogli['Storico'].v.length, 8, 'lo storico non conta doppio');
assert.strictEqual(api.creaDocumento_(MER).registro, '8');
assert.ok(!/in uscita|AVVISI/.test(fintoDoc.documenti.doc4.corpo.getText()), 'senza uscite il paragrafo degli avvisi sparisce');
assert.strictEqual(api.motivazione_('Auto · consiglio di classe (Recupero permesso)'), 'Consiglio di classe; recupero permesso');
assert.strictEqual(api.motivazione_('Auto · docente a disposizione (Classe in uscita)'), 'Libero per uscita');
// Archivio: passano solo i giorni precedenti a oggi, le righe senza data restano.
fogli['Archivio'] = new Foglio([api.INTESTAZIONI.ASSENTI.slice()]);
const GIO = new Date(2026, 8, 17, 12);
fogli['Assenti'].v.splice(3, 0, riga('', 1, '3A', 'Rossi Anna', '', '', ''), riga(new Date(2026, 8, 14, 12), 1, '3A', 'Rossi Anna', '', '', ''));
fogli['Assenti'].v.push(riga(GIO, 1, '3A', 'Rossi Anna', '', '', ''));
const prima = fogli['Assenti'].v.length - 1;
const storicoPrima = fogli['Storico'].v.length;
const sel = api.selezionaPassate_(ss, GIO);
assert.deepStrictEqual(sel.senzaDocumento, ['14/09/2026']);
assert.strictEqual(sel.restanti.length, 2, 'restano oggi e la riga senza data');
api.spostaInArchivio_(ss, sel);
assert.strictEqual(fogli['Assenti'].v.length - 1, 2);
assert.strictEqual(fogli['Archivio'].v.length - 1, prima - 2, 'nessuna riga persa');
assert.strictEqual(fogli['Storico'].v.length, storicoPrima);
assert.strictEqual(api.selezionaPassate_(ss, GIO).passate.length, 0, 'ripetere non sposta altro');
console.log('\nTutte le verifiche superate.');
