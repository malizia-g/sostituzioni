// Imitazione minima di DocumentApp: conserva struttura e formattazione in oggetti semplici.
function finto() {
  const documenti = {};
  let progressivo = 0;

  function Elemento(tipo) { this.tipo = tipo; this.figli = []; this.f = {}; this.testo = ''; }
  const P = Elemento.prototype;
  ['Alignment', 'SpacingBefore', 'SpacingAfter', 'LineSpacing', 'IndentStart', 'IndentFirstLine', 'Heading',
    'BackgroundColor', 'FontFamily', 'FontSize', 'Bold', 'Italic', 'BorderColor', 'BorderWidth', 'VerticalAlignment', 'Width', 'Height',
    'PaddingTop', 'PaddingBottom', 'PaddingLeft', 'PaddingRight', 'MarginTop', 'MarginBottom', 'MarginLeft', 'MarginRight'
  ].forEach(function (n) { P['set' + n] = function (v) { this.f[n] = v; return this; }; });
  P.aggiungi = function (e) { e.padre = this; this.figli.push(e); return e; };
  P.clear = function () { this.figli = []; this.aggiungi(new Elemento('P')); };
  P.appendParagraph = function (t) { const p = this.aggiungi(new Elemento('P')); p.testo = t; return p; };
  P.appendInlineImage = function (blob) { const i = this.aggiungi(new Elemento('IMG')); i.blob = blob; return i; };
  P.appendTable = function (righe) {
    const t = this.aggiungi(new Elemento('T'));
    righe.forEach(function (r) {
      const riga = t.aggiungi(new Elemento('R'));
      r.forEach(function (c) { riga.aggiungi(new Elemento('C')).appendParagraph(c); });
    });
    return t;
  };
  P.editAsText = P.asParagraph = function () { return this; };
  P.getType = function () { return this.tipo; };
  P.getChild = function (i) { return this.figli[i]; };
  P.getNumChildren = function () { return this.figli.length + (this.testo ? 1 : 0); };
  P.getTables = function () { return this.figli.filter(function (e) { return e.tipo === 'T'; }); };
  P.getParagraphs = function () { return this.figli.filter(function (e) { return e.tipo === 'P'; }); };
  P.getNumRows = P.getNumCells = function () { return this.figli.length; };
  P.getRow = P.getCell = P.getChild;
  P.getText = function () { return this.testo + this.figli.map(function (e) { return e.getText(); }).join('\n'); };
  P.setColumnWidth = function (i, v) { (this.f.colonne = this.f.colonne || [])[i] = v; return this; };
  P.copy = function () {
    const c = new Elemento(this.tipo);
    c.testo = this.testo; c.f = Object.assign({}, this.f); c.blob = this.blob;
    this.figli.forEach(function (e) { c.aggiungi(e.copy()); });
    return c;
  };
  P.insertTableRow = function (i, r) { r.padre = this; this.figli.splice(i, 0, r); return r; };
  P.removeFromParent = function () { this.padre.figli.splice(this.padre.figli.indexOf(this), 1); };
  P.replaceText = function (regola, valore) {
    this.testo = this.testo.replace(new RegExp(regola, 'g'), function () { return valore; });
    this.figli.forEach(function (e) { e.replaceText(regola, valore); });
    return this;
  };

  function registra(nome, corpo) {
    const id = 'doc' + (++progressivo);
    documenti[id] = {
      corpo: corpo, nome: nome, getId: function () { return id; }, getName: function () { return nome; },
      getUrl: function () { return 'https://example.org/' + id; }, getBody: function () { return corpo; },
      getHeader: function () { return null; }, getFooter: function () { return null; }, saveAndClose: function () {}
    };
    return documenti[id];
  }
  return {
    documenti: documenti,
    DocumentApp: {
      HorizontalAlignment: { CENTER: 'CENTER', LEFT: 'LEFT' }, VerticalAlignment: { CENTER: 'CENTER' },
      ElementType: { PARAGRAPH: 'P' }, ParagraphHeading: { HEADING2: 'H2' },
      create: function (nome) { return registra(nome, new Elemento('B')); },
      openById: function (id) { return documenti[id]; }
    },
    DriveApp: {
      getFileById: function (id) {
        return { makeCopy: function (nome) { return registra(nome, documenti[id].corpo.copy()); } };
      }
    }
  };
}
module.exports = finto;
