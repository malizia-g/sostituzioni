/**
 * Orario delle lezioni e classi in uscita.
 *
 * Il foglio "Orario" (una riga per docente / giorno / ora / classe) è facoltativo ma
 * permette di: registrare un'assenza scrivendo solo data e docente, riconoscere le
 * compresenze, sapere quali docenti si liberano se una classe è in uscita e quali ore
 * sono la prima o l'ultima della giornata di una classe.
 */

/** Classi indicate in una cella: "3A MEC/3C EL" vale per entrambe. */
function classiDi_(valore) {
  return String(valore === null || valore === undefined ? '' : valore).split(/[\/,;+]/)
    .map(normalizzaClasse_).filter(function (c) { return c !== ''; });
}

/** "3A MEC" e "3AMEC" sono la stessa classe. */
function normalizzaClasse_(valore) {
  return normalizza_(valore).replace(/\s+/g, '');
}

/** True per le righe registrate senza una classe da coprire ("//"). */
function senzaClasse_(valore) {
  return /^\/+$/.test(String(valore === null || valore === undefined ? '' : valore).trim());
}

/** Elenco di ore da "3", "2-4", "1, 3" oppure vuoto. */
function aOre_(valore) {
  const ore = [];
  String(valore === null || valore === undefined ? '' : valore).split(/[,;]/).forEach(function (pezzo) {
    const m = pezzo.match(/(\d+)\D+(\d+)/);
    if (m) {
      for (let o = Number(m[1]); o <= Number(m[2]); o++) { ore.push(o); }
    } else if (/\d/.test(pezzo)) {
      ore.push(aOra_(pezzo));
    }
  });
  return ore;
}

/**
 * Indicizza le lezioni di un giorno della settimana.
 * @return {{presente: boolean, perDocente: !Object, perClasse: !Object, ultimaOra: !Object, primaOra: !Object}}
 */
function leggiOrarioDelGiorno_(ss, data) {
  const orario = { presente: false, perDocente: {}, perClasse: {}, primaOra: {}, ultimaOra: {} };
  if (!ss.getSheetByName(FOGLI.ORARIO)) { return orario; }

  const giorno = normalizza_(giornoSettimana_(data));
  leggiFoglio_(ss, FOGLI.ORARIO).forEach(function (riga) {
    orario.presente = true;
    const ora = aOra_(riga['Ora']);
    const chiave = normalizza_(riga['Docente']);
    if (!ora || !chiave || normalizza_(riga['Giorno']) !== giorno) { return; }

    const lezione = {
      nome: String(riga['Docente']).trim(),
      chiave: chiave,
      ora: ora,
      classe: String(riga['Classe'] || '').trim(),
      classi: classiDi_(riga['Classe']),
      disciplina: String(riga['Disciplina'] || '').trim()
    };
    if (!orario.perDocente[chiave]) { orario.perDocente[chiave] = []; }
    orario.perDocente[chiave].push(lezione);

    lezione.classi.forEach(function (classe) {
      const posto = ora + '|' + classe;
      if (!orario.perClasse[posto]) { orario.perClasse[posto] = []; }
      orario.perClasse[posto].push(lezione);
      orario.primaOra[classe] = Math.min(orario.primaOra[classe] || ora, ora);
      orario.ultimaOra[classe] = Math.max(orario.ultimaOra[classe] || ora, ora);
    });
  });
  return orario;
}

/** Classi in uscita nella data: {uscite: [{classe, dal, al}], accompagnatori: {chiave: [{nome, dal, al}]}}. */
function leggiUscite_(ss, data) {
  const esito = { classi: {}, accompagnatori: {}, avvisi: [] };
  if (!ss.getSheetByName(FOGLI.USCITE)) { return esito; }

  const chiave = chiaveData_(data);
  leggiFoglio_(ss, FOGLI.USCITE).forEach(function (riga) {
    if (chiaveData_(riga['Data']) !== chiave) { return; }
    const dal = aOra_(riga['Dalla ora']) || 1;
    const al = aOra_(riga['Alla ora']) || 99;
    const nomi = String(riga['Classe'] || '').split(/[\/,;]/)
      .map(function (c) { return c.trim(); }).filter(function (c) { return c; });
    nomi.forEach(function (nome) {
      const classe = normalizzaClasse_(nome);
      if (!esito.classi[classe]) { esito.classi[classe] = []; }
      esito.classi[classe].push({ dal: dal, al: al });
    });
    String(riga['Accompagnatori'] || '').split(/[,;]/).forEach(function (nome) {
      const docente = normalizza_(nome);
      if (!docente) { return; }
      if (!esito.accompagnatori[docente]) { esito.accompagnatori[docente] = []; }
      esito.accompagnatori[docente].push({ nome: nome.trim(), dal: dal, al: al });
    });
    if (nomi.length) {
      esito.avvisi.push((nomi.length > 1 ? 'Le classi ' + nomi.join(', ') + ' sono' : 'La classe ' + nomi[0] + ' è') +
        ' in uscita' + (dal === 1 && al === 99 ? ' per tutta la giornata' : '') + (dal > 1 ? ' dalla ' + dal + 'ª ora' : '') + (al < 99 ? ' fino alla ' + al + 'ª ora' : '') +
        (riga['Note'] ? ' (' + String(riga['Note']).trim() + ')' : '') + '.');
    }
  });
  return esito;
}

/** True se tutte le classi indicate sono in uscita in quell'ora. */
function inUscita_(uscite, classi, ora) {
  return classi.length > 0 && classi.every(function (classe) {
    return inIntervallo_(uscite.classi[classe], ora);
  });
}

function inIntervallo_(intervalli, ora) {
  return (intervalli || []).some(function (i) { return ora >= i.dal && ora <= i.al; });
}

/**
 * Completa le righe del giorno in cui è scritto solo il docente (ed eventualmente le ore):
 * cerca le sue lezioni nell'orario e mette una riga per ogni ora. Le righe che hanno già
 * una classe non vengono toccate, quindi si può rieseguire senza creare doppioni.
 */
function espandiAssenze_(ss, data, orario) {
  if (!orario.presente) { return; }
  const foglio = ss.getSheetByName(FOGLI.ASSENTI);
  const chiave = chiaveData_(data);
  const righe = leggiFoglio_(ss, FOGLI.ASSENTI).filter(function (riga) {
    return chiaveData_(riga['Data']) === chiave && String(riga['Docente assente']).trim() !== '';
  });

  // Ore già scritte per intero: non vanno aggiunte una seconda volta.
  const gia = {};
  righe.forEach(function (riga) {
    if (String(riga['Classe']).trim() === '') { return; }
    aOre_(riga['Ora']).forEach(function (o) { gia[normalizza_(riga['Docente assente']) + '|' + o] = true; });
  });

  righe.forEach(function (riga) {
    if (String(riga['Classe']).trim() !== '') { return; }
    const docente = normalizza_(riga['Docente assente']);
    if (!orario.perDocente[docente] && !docenteNoto_(ss, docente)) { return; } // nome sconosciuto: lo segnala il motore

    const ore = aOre_(riga['Ora']);
    const lezioni = (orario.perDocente[docente] || []).filter(function (l) {
      return l.classi.length && !gia[docente + '|' + l.ora] && (!ore.length || ore.indexOf(l.ora) !== -1);
    }).sort(function (a, b) { return a.ora - b.ora; });

    const modello = INTESTAZIONI.ASSENTI.map(function (nome) { return riga[nome] === undefined ? '' : riga[nome]; });
    const nuove = lezioni.map(function (l) {
      const nuova = modello.slice();
      nuova[COL_ASSENTI.ORA - 1] = l.ora;
      nuova[COL_ASSENTI.CLASSE - 1] = l.classe;
      nuova[COL_ASSENTI.DISCIPLINA - 1] = l.disciplina;
      gia[docente + '|' + l.ora] = true;
      return nuova;
    });
    if (!nuove.length) { // nessuna lezione da coprire (per esempio solo ore a disposizione)
      modello[COL_ASSENTI.CLASSE - 1] = '//';
      nuove.push(modello);
    }

    foglio.getRange(riga._riga, 1, 1, nuove[0].length).setValues([nuove[0]]);
    accodaRighe_(foglio, nuove.slice(1));
  });
}

/** Il docente è noto, anche se quel giorno non ha lezioni o ha solo ore a disposizione. */
function docenteNoto_(ss, chiave) {
  return [FOGLI.ORARIO, FOGLI.CONSIGLI, FOGLI.DISPONIBILITA].some(function (nome) {
    return !!ss.getSheetByName(nome) && leggiFoglio_(ss, nome).some(function (r) { return normalizza_(r['Docente']) === chiave; });
  });
}

/** Docenti che in quell'ora avrebbero avuto lezione in una classe che è fuori. */
function aggiungiLiberatiDaUscite_(disponibilita, orario, uscite) {
  Object.keys(orario.perDocente).forEach(function (chiave) {
    orario.perDocente[chiave].forEach(function (lezione) {
      if (!inUscita_(uscite, lezione.classi, lezione.ora)) { return; }
      const elenco = disponibilita[lezione.ora] || (disponibilita[lezione.ora] = []);
      if (elenco.some(function (c) { return c.chiave === chiave; })) { return; }
      elenco.push({ nome: lezione.nome, chiave: chiave, tipo: TIPO_CLASSE_IN_USCITA, note: '' });
    });
  });
}

/** Cognome come lo scrive la vicepresidenza; l'iniziale del nome serve solo per gli omonimi. */
function nomiBrevi_(ss) {
  const nomi = {};
  [FOGLI.ORARIO, FOGLI.CONSIGLI, FOGLI.DISPONIBILITA].forEach(function (nome) {
    if (!ss.getSheetByName(nome)) { return; }
    leggiFoglio_(ss, nome).forEach(function (r) {
      const n = String(r['Docente'] || '').trim();
      if (n) { nomi[normalizza_(n)] = n; }
    });
  });
  const conta = {};
  Object.keys(nomi).forEach(function (k) {
    const c = normalizza_(cognome_(nomi[k]));
    conta[c] = (conta[c] || 0) + 1;
  });
  return function (nome) {
    const completo = String(nome === null || nome === undefined ? '' : nome).trim();
    if (!nomi[normalizza_(completo)]) { return completo; } // testo libero: resta com'è
    const cognome = cognome_(completo);
    const resto = completo.slice(cognome.length).trim();
    return (cognome + (conta[normalizza_(cognome)] > 1 && resto ? ' ' + resto.charAt(0) + '.' : '')).toUpperCase();
  };
}

function cognome_(nome) {
  const parti = String(nome).trim().split(/\s+/);
  const composto = parti.length > 2 && /^(de|di|del|della|dello|la|lo|li|dal|dalla)$/i.test(parti[0]);
  return composto ? parti.slice(0, 2).join(' ') : parti[0];
}
