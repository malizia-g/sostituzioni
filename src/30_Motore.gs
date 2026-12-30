/**
 * Motore di assegnazione delle sostituzioni.
 *
 * Criterio: fra i docenti che risultano disponibili in quell'ora si preferisce,
 * nell'ordine, chi fa parte del consiglio di quella classe e insegna la stessa
 * disciplina, chi fa parte del consiglio di classe, chi insegna la stessa
 * disciplina altrove, infine chiunque sia a disposizione. A parità di profilo
 * conta il tipo di disponibilità e il carico di sostituzioni già sostenuto.
 */

/**
 * Calcola le sostituzioni per una data e le scrive nel foglio Assenti.
 * Le assegnazioni inserite a mano (criterio diverso da "Auto · ...") non vengono toccate.
 *
 * @param {!Date} data giorno da coprire.
 * @return {{assegnate: number, manuali: number, aPagamento: number,
 *           scoperte: !Array<string>, totale: number}}
 */
function calcolaSostituzioni_(data) {
  const ss = SpreadsheetApp.getActive();
  const imp = leggiImpostazioni_(ss);
  const orario = leggiOrarioDelGiorno_(ss, data);
  const uscite = leggiUscite_(ss, data);
  espandiAssenze_(ss, data, orario);
  const assenze = leggiAssenzeDelGiorno_(ss, data);

  if (!assenze.length) {
    throw new Error('Nessuna assenza registrata per il ' + dataItaliana_(data) +
      '.\nControlla la colonna Data del foglio "' + FOGLI.ASSENTI + '".');
  }

  const contesto = costruisciContesto_(ss, imp, data, assenze);
  contesto.uscite = uscite;
  const disponibilita = leggiDisponibilita_(ss, data);
  aggiungiLiberatiDaUscite_(disponibilita, orario, uscite);

  // Le assegnazioni manuali valgono come già fatte: occupano il docente e ne aumentano il carico.
  assenze.forEach(function (assenza) {
    if (assenza.bloccata) {
      if (esitoSenzaDocente_(assenza.sostituto) || inCompresenza_(assenza.sostituto)) { return; }
      registraImpegno_(contesto, normalizza_(assenza.sostituto), assenza.ora);
    }
  });

  const daCoprire = assenze.filter(function (a) { return !a.bloccata; });
  const scoperte = [];
  let aPagamento = 0;
  const conteggi = { compresenza: 0, uscita: 0, orarioRidotto: 0 };
  const usaCompresenze = imp.booleano('Usa le compresenze');
  daCoprire.forEach(function (a) { a.risolta = risolviSenzaSostituto_(a, orario, contesto, usaCompresenze, conteggi); });

  // La vicepresidenza, per le classi più grandi, preferisce far entrare dopo o uscire prima
  // anche se qualcuno sarebbe disponibile: la soglia è nelle impostazioni (0 = mai).
  const orarioRidotto = imp.booleano('Proponi entrata posticipata e uscita anticipata');
  const annoPreferito = imp.numero('Entrata e uscita preferite dall\'anno');
  if (orarioRidotto && annoPreferito) {
    const aperte = daCoprire.filter(function (a) { return !a.risolta && a.ora && a.classe; });
    conteggi.orarioRidotto += proponiOrarioRidotto_(aperte, orario, imp, annoPreferito);
    aperte.forEach(function (a) { a.risolta = a.ridotta === true; });
  }

  const restanti = [];
  const perOra = {};
  daCoprire.forEach(function (assenza) {
    if (assenza.risolta) { return; }
    if (!assenza.ora || !assenza.classe) {
      assenza.sostituto = '';
      assenza.criterio = MARCA_AUTO + 'riga incompleta: manca l\'ora o la classe';
      scoperte.push('riga ' + assenza._riga + ' (' + assenza.docente + '): ora o classe mancante');
      return;
    }
    if (!perOra[assenza.ora]) { perOra[assenza.ora] = []; }
    perOra[assenza.ora].push(assenza);
  });

  // Si parte dalle ore con meno candidati per classe scoperta: il tetto giornaliero
  // lega le ore fra loro e i docenti scarsi vanno spesi dove servono di più.
  const ore = Object.keys(perOra).map(Number).sort(function (a, b) {
    const ra = (disponibilita[a] || []).length / perOra[a].length;
    const rb = (disponibilita[b] || []).length / perOra[b].length;
    return ra !== rb ? ra - rb : a - b;
  });

  ore.forEach(function (ora) {
    const aperte = perOra[ora].slice();

    // Nella stessa ora si assegna prima la coppia classe-docente con l'affinità più alta:
    // così un docente del consiglio di classe non finisce in una classe che non conosce
    // solo perché quella riga compariva prima nel foglio.
    while (aperte.length) {
      let migliore = null;
      let indice = -1;
      aperte.forEach(function (assenza, i) {
        const scelta = scegliSostituto_(assenza, disponibilita[ora] || [], contesto);
        if (scelta && (!migliore || scelta.punti > migliore.punti)) {
          migliore = scelta;
          indice = i;
        }
      });
      if (!migliore) { break; }

      const assenza = aperte.splice(indice, 1)[0];
      assenza.sostituto = migliore.nome;
      assenza.criterio = MARCA_AUTO + migliore.criterio + ' (' + migliore.tipo + ')';
      if (normalizza_(migliore.tipo) === normalizza_(TIPO_A_PAGAMENTO)) { aPagamento++; }
      registraImpegno_(contesto, migliore.chiave, ora);
    }

    aperte.forEach(function (assenza) {
      assenza.sostituto = '';
      assenza.criterio = MARCA_AUTO + 'nessun docente disponibile';
      restanti.push(assenza);
    });
  });

  if (orarioRidotto) {
    conteggi.orarioRidotto += proponiOrarioRidotto_(restanti, orario, imp,
      imp.numero('Anno minimo per entrata e uscita'));
  }
  restanti.forEach(function (a) {
    if (!a.sostituto) { scoperte.push(a.ora + 'ª ora, ' + a.classe + ' (' + a.docente + ')'); }
  });

  scriviAssegnazioni_(ss, assenze);

  return {
    totale: assenze.length,
    manuali: assenze.filter(function (a) { return a.bloccata; }).length,
    assegnate: daCoprire.filter(function (a) { return a.sostituto && !a.risolta && !esitoSenzaDocente_(a.sostituto); }).length,
    compresenza: conteggi.compresenza,
    inUscita: conteggi.uscita,
    orarioRidotto: conteggi.orarioRidotto,
    avvisi: avvisiAccompagnatori_(uscite, orario, contesto),
    aPagamento: aPagamento,
    scoperte: scoperte
  };
}

/**
 * Casi che non richiedono un sostituto: nessuna classe, classe in uscita, compresenza.
 * @return {boolean} true se la riga è già risolta.
 */
function risolviSenzaSostituto_(assenza, orario, contesto, usaCompresenze, conteggi) {
  if (senzaClasse_(assenza.classe)) {
    assenza.sostituto = '//';
    assenza.criterio = MARCA_AUTO + 'nessuna lezione da coprire';
    return true;
  }
  if (!assenza.ora || !assenza.classe) { return false; }

  const classi = classiDi_(assenza.classe);
  if (inUscita_(contesto.uscite, classi, assenza.ora)) {
    assenza.sostituto = ESITO_IN_USCITA;
    assenza.criterio = MARCA_AUTO + 'classe in uscita';
    conteggi.uscita++;
    return true;
  }

  if (!usaCompresenze) { return false; }
  // Ogni classe (possono essere due insieme) deve avere qualcuno che resta.
  let collega = null;
  const coperte = classi.every(function (classe) {
    const presenti = (orario.perClasse[assenza.ora + '|' + classe] || []).filter(function (l) {
      return l.chiave !== normalizza_(assenza.docente) && !assente_(contesto, l.chiave, assenza.ora) &&
        !(contesto.occupati[assenza.ora] && contesto.occupati[assenza.ora][l.chiave]);
    });
    if (!presenti.length) { return false; }
    // Se possibile resta il docente curricolare e non quello di sostegno.
    presenti.sort(function (a, b) { return pesoRuolo_(contesto, a.chiave) - pesoRuolo_(contesto, b.chiave); });
    collega = collega || presenti[0];
    return true;
  });
  if (!coperte) { return false; }

  assenza.sostituto = collega.nome + SUFFISSO_COMPRESENZA;
  assenza.criterio = MARCA_AUTO + 'compresenza';
  conteggi.compresenza++;
  return true;
}

function pesoRuolo_(contesto, chiave) {
  const ruolo = normalizza_(contesto.ruoloPerDocente[chiave]);
  return ruolo === 'sostegno' ? 2 : (ruolo === 'compresenza' ? 1 : 0);
}

/** Il docente è assente (o fuori con una classe) in quell'ora. */
function assente_(contesto, chiave, ora) {
  return !!contesto.nonDisponibili[chiave] ||
    !!(contesto.assentiPerOra[ora] && contesto.assentiPerOra[ora][chiave]) ||
    inIntervallo_(contesto.uscite && contesto.uscite.accompagnatori[chiave], ora);
}

/** Vero per "IN USCITA", "ENTRA ORE 9:00", "ESCE ORE 13:00", "//": non sono docenti. */
function esitoSenzaDocente_(testo) {
  return /^\s*(in uscita|entra|esce|\/+|-+\s*$)/i.test(String(testo));
}

/** Vero se l'ora è coperta da un compresente: non è una sostituzione da contare nel carico. */
function inCompresenza_(testo) {
  return /\(compresenza\)|^\s*compresenza\s*$/i.test(String(testo));
}

/**
 * Ore rimaste scoperte in testa o in coda alla giornata: la classe entra dopo o esce prima.
 * Vale solo se le ore scoperte arrivano senza interruzioni fino al bordo della giornata.
 */
function proponiOrarioRidotto_(restanti, orario, imp, annoMinimo) {
  const massimo = imp.numero('Massimo di ore per entrata o uscita') || 1;
  const inizio = imp.numero('Ora di inizio delle lezioni') || 8;
  const perClasse = {};
  restanti.forEach(function (a) {
    const classi = classiDi_(a.classe);
    if (classi.length !== 1 || (parseInt(classi[0], 10) || 0) < annoMinimo) { return; }
    if (!orario.ultimaOra[classi[0]]) { return; }
    if (!perClasse[classi[0]]) { perClasse[classi[0]] = {}; }
    perClasse[classi[0]][a.ora] = a;
  });

  let quante = 0;
  Object.keys(perClasse).forEach(function (classe) {
    const ore = perClasse[classe];
    const prima = orario.primaOra[classe];
    const ultima = orario.ultimaOra[classe];
    let entra = prima;
    while (ore[entra]) { entra++; }
    let esce = ultima;
    while (ore[esce]) { esce--; }
    if (entra > ultima) { return; } // l'intera giornata è scoperta: decide una persona

    Object.keys(ore).map(Number).forEach(function (ora) {
      if (ora < entra && entra - prima <= massimo) {
        ore[ora].sostituto = 'ENTRA ORE ' + (inizio + entra - 1) + ':00';
        ore[ora].criterio = MARCA_AUTO + 'entrata posticipata';
      } else if (ora > esce && ultima - esce <= massimo) {
        ore[ora].sostituto = 'ESCE ORE ' + (inizio + esce) + ':00';
        ore[ora].criterio = MARCA_AUTO + 'uscita anticipata';
      } else { return; }
      ore[ora].ridotta = true;
      quante++;
    });
  });
  return quante;
}

/** Accompagnatori che hanno lezione altrove e non sono stati registrati come assenti. */
function avvisiAccompagnatori_(uscite, orario, contesto) {
  const avvisi = [];
  Object.keys(uscite.accompagnatori).forEach(function (chiave) {
    const ore = (orario.perDocente[chiave] || []).filter(function (l) {
      return l.classi.length && inIntervallo_(uscite.accompagnatori[chiave], l.ora) &&
        !inUscita_(uscite, l.classi, l.ora) &&
        !(contesto.assentiPerOra[l.ora] && contesto.assentiPerOra[l.ora][chiave]);
    }).map(function (l) { return l.ora + 'ª ' + l.classe; });
    if (ore.length) {
      avvisi.push(uscite.accompagnatori[chiave][0].nome + ' accompagna un\'uscita ma ha lezione: ' +
        ore.join(', ') + '. Aggiungi l\'assenza se va coperta.');
    }
  });
  return avvisi;
}

/** Sceglie il miglior candidato per un'ora scoperta, o null se non ce ne sono. */
function scegliSostituto_(assenza, candidati, contesto) {
  const ammessi = [];

  candidati.forEach(function (candidato) {
    if (candidato.chiave === normalizza_(assenza.docente)) { return; }        // è lui l'assente
    if (assente_(contesto, candidato.chiave, assenza.ora)) { return; }        // assente o fuori con una classe
    if (contesto.occupati[assenza.ora] &&
        contesto.occupati[assenza.ora][candidato.chiave]) { return; }         // già impegnato in quest'ora
    if ((contesto.assegnateOggi[candidato.chiave] || 0) >= contesto.maxAlGiorno) { return; }

    const valutazione = valutaCandidato_(candidato, assenza, contesto);
    ammessi.push({
      nome: candidato.nome,
      chiave: candidato.chiave,
      tipo: candidato.tipo,
      punti: valutazione.punti,
      criterio: valutazione.criterio
    });
  });

  if (!ammessi.length) { return null; }

  // Punteggio decrescente; a parità, ordine alfabetico per avere un esito riproducibile.
  ammessi.sort(function (a, b) {
    return b.punti !== a.punti ? b.punti - a.punti : a.chiave.localeCompare(b.chiave);
  });
  return ammessi[0];
}

/** Assegna un punteggio al candidato per una specifica ora scoperta. */
function valutaCandidato_(candidato, assenza, contesto) {
  const classi = contesto.classiPerDocente[candidato.chiave] || {};
  const discipline = contesto.disciplinePerDocente[candidato.chiave] || {};

  const stessaClasse = classiDi_(assenza.classe).some(function (c) { return !!classi[c]; });
  const stessaDisciplina = !!(assenza.disciplinaChiave && discipline[assenza.disciplinaChiave]);

  let punti = 0;
  if (stessaClasse) { punti += contesto.pesoClasse; }
  if (stessaDisciplina) { punti += contesto.pesoDisciplina; }
  punti += contesto.bonusTipo[normalizza_(candidato.tipo)] || 0;

  if (normalizza_(candidato.tipo) === normalizza_(TIPO_A_PAGAMENTO)) {
    punti -= contesto.penalitaPagamento;
  }
  if (normalizza_(contesto.ruoloPerDocente[candidato.chiave]) === 'sostegno') {
    punti -= contesto.penalitaSostegno;
  }
  punti -= contesto.penalitaGiorno * (contesto.assegnateOggi[candidato.chiave] || 0);
  punti -= contesto.penalitaStorico * (contesto.caricoStorico[candidato.chiave] || 0);

  let criterio;
  if (stessaClasse && stessaDisciplina) { criterio = 'consiglio di classe, stessa disciplina'; }
  else if (stessaClasse) { criterio = 'consiglio di classe'; }
  else if (stessaDisciplina) { criterio = 'stessa disciplina'; }
  else { criterio = 'docente a disposizione'; }

  return { punti: punti, criterio: criterio };
}

/** Segna il docente come impegnato in quell'ora e ne aggiorna il carico giornaliero. */
function registraImpegno_(contesto, chiaveDocente, ora) {
  if (!chiaveDocente) { return; }
  if (!contesto.occupati[ora]) { contesto.occupati[ora] = {}; }
  contesto.occupati[ora][chiaveDocente] = true;
  contesto.assegnateOggi[chiaveDocente] = (contesto.assegnateOggi[chiaveDocente] || 0) + 1;
}

/** Raccoglie in un solo oggetto indici, pesi e stato di avanzamento. */
function costruisciContesto_(ss, imp, data, assenze) {
  const consigli = indicizzaConsigli_(ss);

  const bonusTipo = {};
  const priorita = imp.elenco('Priorità tipi disponibilità');
  priorita.forEach(function (tipo, indice) {
    bonusTipo[normalizza_(tipo)] = (priorita.length - indice) * 5;
  });

  const nonDisponibili = {};
  const assentiPerOra = {};
  const escludiTuttoIlGiorno = imp.booleano('Escludi i docenti assenti per tutta la giornata');
  assenze.forEach(function (assenza) {
    const chiave = normalizza_(assenza.docente);
    if (!chiave) { return; }
    // Una riga senza ore vale per tutta la giornata; il permesso orario solo per le sue ore.
    const soloOre = normalizza_(assenza.tipoAssenza) === normalizza_(TIPO_PERMESSO_ORARIO) && assenza.ore.length > 0;
    if (!assenza.ore.length || (escludiTuttoIlGiorno && !soloOre)) { nonDisponibili[chiave] = true; }
    assenza.ore.forEach(function (ora) {
      if (!assentiPerOra[ora]) { assentiPerOra[ora] = {}; }
      assentiPerOra[ora][chiave] = true;
    });
  });

  return {
    classiPerDocente: consigli.classiPerDocente,
    disciplinePerDocente: consigli.disciplinePerDocente,
    ruoloPerDocente: consigli.ruoloPerDocente,
    caricoStorico: caricoStorico_(ss, data, imp.numero('Giorni di storico considerati')),
    assegnateOggi: {},
    occupati: {},
    nonDisponibili: nonDisponibili,
    assentiPerOra: assentiPerOra,
    bonusTipo: bonusTipo,
    pesoClasse: imp.numero('Peso stessa classe'),
    pesoDisciplina: imp.numero('Peso stessa disciplina'),
    penalitaSostegno: imp.numero('Penalità docente di sostegno'),
    penalitaPagamento: imp.numero('Penalità disponibilità a pagamento'),
    penalitaGiorno: imp.numero('Penalità per ogni sostituzione già assegnata oggi'),
    penalitaStorico: imp.numero('Penalità per ogni sostituzione recente'),
    maxAlGiorno: Math.max(1, imp.numero('Max sostituzioni per docente al giorno') || 2)
  };
}

/** Indicizza i consigli di classe per docente. */
function indicizzaConsigli_(ss) {
  const righe = leggiFoglio_(ss, FOGLI.CONSIGLI);
  const classiPerDocente = {};
  const disciplinePerDocente = {};
  const ruoloPerDocente = {};

  righe.forEach(function (riga) {
    const chiave = normalizza_(riga['Docente']);
    if (!chiave) { return; }
    if (!classiPerDocente[chiave]) { classiPerDocente[chiave] = {}; }
    if (!disciplinePerDocente[chiave]) { disciplinePerDocente[chiave] = {}; }

    classiDi_(riga['Classe']).forEach(function (classe) { classiPerDocente[chiave][classe] = true; });
    const disciplina = normalizza_(riga['Disciplina']);
    if (disciplina) { disciplinePerDocente[chiave][disciplina] = true; }
    const ruolo = String(riga['Ruolo'] || '').trim();
    if (ruolo) { ruoloPerDocente[chiave] = ruolo; }
  });

  if (!righe.length) {
    throw new Error('Il foglio "' + FOGLI.CONSIGLI + '" è vuoto: senza consigli di classe ' +
      'non è possibile scegliere i sostituti per affinità.');
  }
  return {
    classiPerDocente: classiPerDocente,
    disciplinePerDocente: disciplinePerDocente,
    ruoloPerDocente: ruoloPerDocente
  };
}

/** Assenze registrate per la data indicata, in ordine di ora. */
function leggiAssenzeDelGiorno_(ss, data) {
  const chiave = chiaveData_(data);
  return leggiFoglio_(ss, FOGLI.ASSENTI).filter(function (riga) {
    return chiaveData_(riga['Data']) === chiave && String(riga['Docente assente']).trim() !== '';
  }).map(function (riga) {
    const sostituto = String(riga['Sostituto'] || '').trim();
    const criterio = String(riga['Criterio'] || '').trim();
    return {
      _riga: riga._riga,
      ora: aOre_(riga['Ora'])[0] || 0,
      ore: aOre_(riga['Ora']),
      classe: String(riga['Classe'] || '').trim(),
      docente: String(riga['Docente assente']).trim(),
      disciplina: String(riga['Disciplina'] || '').trim(),
      disciplinaChiave: normalizza_(riga['Disciplina']),
      tipoAssenza: String(riga['Tipo assenza'] || '').trim(),
      note: String(riga['Note'] || '').trim(),
      sostituto: sostituto,
      criterio: criterio,
      // Una riga compilata a mano non viene sovrascritta dal calcolo automatico.
      bloccata: sostituto !== '' && criterio.indexOf(MARCA_AUTO) !== 0
    };
  }).sort(function (a, b) { return a.ora - b.ora; });
}

/** Disponibilità valide per la data, raggruppate per ora. */
function leggiDisponibilita_(ss, data) {
  const righe = leggiFoglio_(ss, FOGLI.DISPONIBILITA);
  const giorno = normalizza_(giornoSettimana_(data));
  const chiave = chiaveData_(data);
  const perOra = {};
  const gia = {};

  righe.forEach(function (riga) {
    const nome = String(riga['Docente'] || '').trim();
    const ora = aOra_(riga['Ora']);
    if (!nome || !ora) { return; }

    // "Giorno" accetta un giorno della settimana (ricorrente) o una data singola.
    const dataSpecifica = aData_(riga['Giorno']);
    const valeOggi = dataSpecifica
      ? chiaveData_(dataSpecifica) === chiave
      : normalizza_(riga['Giorno']) === giorno;
    if (!valeOggi) { return; }

    // Confronto sui giorni di calendario (aaaa-mm-gg), non sugli istanti: gli estremi sono inclusi.
    const dal = chiaveData_(riga['Valida dal']);
    if (dal && chiave < dal) { return; }
    const al = chiaveData_(riga['Valida al']);
    if (al && chiave > al) { return; }

    const chiaveDocente = normalizza_(nome);
    const chiaveRiga = ora + '|' + chiaveDocente;
    if (gia[chiaveRiga]) { return; }  // stesso docente già presente per quell'ora
    gia[chiaveRiga] = true;

    if (!perOra[ora]) { perOra[ora] = []; }
    perOra[ora].push({
      nome: nome,
      chiave: chiaveDocente,
      tipo: String(riga['Tipo'] || '').trim() || 'Disposizione',
      note: String(riga['Note'] || '').trim()
    });
  });

  return perOra;
}

/** Quante sostituzioni ha già fatto ogni docente nei giorni precedenti. */
function caricoStorico_(ss, data, giorni) {
  const carico = {};
  const foglio = ss.getSheetByName(FOGLI.STORICO);
  if (!foglio || foglio.getLastRow() < 2 || !giorni) { return carico; }

  const limite = new Date(data.getTime() - giorni * 24 * 60 * 60 * 1000);
  const chiaveOggi = chiaveData_(data);

  foglio.getRange(2, 1, foglio.getLastRow() - 1, 5).getValues()
    .forEach(function (riga) {
      const quando = aData_(riga[0]);
      const sostituto = normalizza_(riga[4]);
      if (!quando || !sostituto || esitoSenzaDocente_(sostituto) || inCompresenza_(sostituto)) { return; }
      if (quando < limite || chiaveData_(quando) >= chiaveOggi) { return; }
      carico[sostituto] = (carico[sostituto] || 0) + 1;
    });

  return carico;
}

/** Riscrive in blocco le colonne Sostituto e Criterio del foglio Assenti. */
function scriviAssegnazioni_(ss, assenze) {
  const foglio = ss.getSheetByName(FOGLI.ASSENTI);
  const righe = assenze.map(function (a) { return a._riga; });
  const prima = Math.min.apply(null, righe);
  const ultima = Math.max.apply(null, righe);

  const blocco = foglio.getRange(prima, COL_ASSENTI.SOSTITUTO, ultima - prima + 1, 2).getValues();
  assenze.forEach(function (assenza) {
    if (assenza.bloccata) { return; }
    blocco[assenza._riga - prima] = [assenza.sostituto, assenza.criterio];
  });
  foglio.getRange(prima, COL_ASSENTI.SOSTITUTO, blocco.length, 2).setValues(blocco);
}
