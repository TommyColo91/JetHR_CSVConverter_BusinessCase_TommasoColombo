// mappa causali
var causali = {
  "Ferie": "FP",
  "Malattia (Pubblici esercizi)": "M6",
  "Permessi studio": "ST",
  "Permessi riduzione orario": "P1",
  "Lutto": "LU",
  "Permessi lutto/gravi infermità": "LU",
  "Assenza non retribuita (gg.)": "A1",
  "Assenza non retribuita (ore)": "A2",
  "Aspettativa": "A4",
  "Aspettativa sindacale": "A5",
  "Aspettativa funzioni pubbliche": "A6",
  "Allattamento": "AL",
  "Assenza part-time V/M": "B1",
  "C.I.G. Straordinaria": "C2",
  "CIG con pagamento diretto INPS": "C6",
  "CIG in deroga anticipo ditta": "C7",
  "Solidarieta' pag. diretto INPS": "C9",
  "Corso di formazione": "CF",
  "Congedo matrimoniale c/ditta": "CM",
  "Donazione sangue": "DS",
  "Festivita' (infrasettimanale)": "F1",
  "Festivita' (domenica)": "F2",
  "Malattia (Ag.viaggio)": "M4",
  "Infortunio Lav": "I1",
  "Trasferta Italia": "T1",
  "Trasferta estero": "T2",
  "Sciopero (ore)": "SC",
  "Sciopero (giorni)": "SO",
  "Straord. settimanale (30%)": "S1",
  "Congedo paternità obbligatorio": "PD",
  "Malattia figlio fino a 3 anni": "MC",
};

function converti() {
  var codice = document.getElementById('codice').value;
  var fileInput = document.getElementById('file');
  var errore = document.getElementById('errore');
  var risultato = document.getElementById('risultato');

  // nascondo messaggi precedenti
  errore.style.display = 'none';
  risultato.style.display = 'none';

  // controllo campi
  if (codice == '') {
    errore.textContent = 'Inserisci il codice azienda.';
    errore.style.display = 'block';
    return;
  }

  /*
  Ipotesi di ulteriori controlli sul campo Codice
  isNaN-->Is Not a Number-->true-->error
  } else if (isNaN(codice)) { 
  errore.textContent = 'Il codice azienda deve essere numerico.';
  errore.style.display = 'block';
  return;
} else if (codice.length !== 3) {
  errore.textContent = 'Il codice azienda deve essere di esattamente 3 cifre.';
  errore.style.display = 'block';
  return;
}*/
  //Verificao che sia presente un file
  if (fileInput.files.length == 0) {
    errore.textContent = 'Seleziona un file.';
    errore.style.display = 'block';
    return;
  }

  var file = fileInput.files[0];
  var reader = new FileReader();

  reader.onload = function (e) {
    var data = e.target.result;

    //Passo file con dati grezzi in byte alla libreria SheetJS
    var workbook = XLSX.read(data, { type: 'array' });

    // Prendo il primo foglio che non si chiama Causali
    var nomeFoglio = '';
    for (var i = 0; i < workbook.SheetNames.length; i++) {
      if (workbook.SheetNames[i].toLowerCase().indexOf('causali') == -1) {
        nomeFoglio = workbook.SheetNames[i];
        break;
      }
    }

    /* Alterinativa For Each
    wb.SheetNames.forEach(function(nome) {
  if (nomeFoglio == '' && nome.toLowerCase().indexOf('causali') == -1) {
    nomeFoglio = nome;
  }
});

------Alternativa Find
nomeFoglio = wb.SheetNames.find(function(nome) {
  return nome.toLowerCase().indexOf('causali') == -1;
}) || '';
*/
    //Verifica che esiste un foglio con i turni
    if (nomeFoglio == '') {
      errore.textContent = 'Nessun foglio turni trovato.';
      errore.style.display = 'block';
      return;
    }

    // leggo anche il foglio causali se esiste. Se non esiste tengo l'oggeto causali hardcodato
    for (var i = 0; i < workbook.SheetNames.length; i++) {
      if (workbook.SheetNames[i].toLowerCase().indexOf('causali') != -1) {
        var foglioCausali = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[i]], { header: 1, defval: '' });
        for (var r = 1; r < foglioCausali.length; r++) {
          if (foglioCausali[r][0] && foglioCausali[r][1]) {
            causali[foglioCausali[r][1]] = foglioCausali[r][0];
          }
        }
        break;
      }
    }
    //mi creo la tabella (array di array) righe che contiene l'intera tabella presente sul file xlsx
    var righe = XLSX.utils.sheet_to_json(workbook.Sheets[nomeFoglio], { header: 1, defval: '', raw: true });
    /*
    Nel caso volessi bloccare i file con più di 300 record
    if (righe.length > 300) {
      errore.textContent = 'Il file supera le 300 righe consentite (' + righe.length + ' righe trovate).';
      errore.style.display = 'block';
      return;
    }
      */
    // divido in blocchi per dipendente
    var blocks = []; //array che contiene i dipendenti
    var bloccoCorrente = null;
    //creo l'array etichette per cercare i valori delle righe del file di input e vedere se c'è corrispondenza o in alternativa è il nome lavoratore
    var etichette = ['giorno', 'data', 'ore lavorate', 'evento', 'ore evento', 'evento 2', 'evento 3', '------'];

    var avvisi = [];
    var nomeMancanteSegnalato = false;
    //Start Ciclo 1: costruisco i blocchi dei dipendenti
    for (var i = 0; i < righe.length; i++) {
      var primaColonna = String(righe[i][0] || '').trim();
      if (primaColonna == '') continue;

      var isEtichetta = false;
      for (var j = 0; j < etichette.length; j++) {
        if (primaColonna.toLowerCase().indexOf(etichette[j]) == 0) {
          isEtichetta = true;
          break;
        }
      }

      if (!isEtichetta && bloccoCorrente == null) {
        //1 riga non è etichetta E nessun blocco aperto
        bloccoCorrente = { nome: primaColonna, righe: [] };
        blocks.push(bloccoCorrente);
        nomeMancanteSegnalato = false;
      } else if (!isEtichetta && bloccoCorrente != null) {
        //2 riga non è etichetta MA c'è già un blocco aperto
        avvisi.push('Etichetta non riconosciuta: "' + primaColonna + '" (dipendente: ' + bloccoCorrente.nome + '). Riga ignorata.');
      } else if (bloccoCorrente != null) {
        //3 riga è etichetta E c'è un blocco aperto
        bloccoCorrente.righe.push(righe[i]);
        //se riga è ---- allora azzerro bloccoCorrente e nomeMancanteSegnalato per prossimo blocco
        if (primaColonna.toLowerCase().indexOf('------') == 0) {
          bloccoCorrente = null;
          nomeMancanteSegnalato = false;
        }
      } else {
        if (!nomeMancanteSegnalato) {
          avvisi.push('Nome dipendente mancante: blocco ignorato.');
          nomeMancanteSegnalato = true;
        }
      }
    } //End Ciclo 1
    //verifica che ci sia almeno un dipendete
    if (blocks.length == 0) {
      errore.textContent = 'Struttura file non riconosciuta.';
      errore.style.display = 'block';
      return;
    }

    // Costruisco le righe di output
    var righeOutput = [];
    var intestazione = ['Codice ditta', 'Codice dipendente', 'Data di rilevazione', 'Codice causale', "Ore dell'evento", 'Ore lavorate', 'Giorno lavorativo', 'Tipo elaborazione'];
    righeOutput.push(intestazione.join(','));


    // Start Ciclo 2: scorro i dipendenti e popolo gli array con le info dalla seconda colonna in poi
    for (var b = 0; b < blocks.length; b++) {
      var block = blocks[b];//Entro nell'array di oggetti Blocks e lavoro sul blocco b-esimo
      var codiceDipendente = b + 1;//Sfrutto b per il Codice dipendente 

      var rigaDate = null;
      var rigaOre = null;
      var rigaEv1 = null;
      var rigaEv2 = null;
      var rigaEv3 = null;
      var rigaOreEv1 = null;
      var rigaOreEv2 = null;
      var rigaOreEv3 = null;
      var contatoreOreEvento = 0; //per ciascun dipendente setto a 0 questa variabile

      for (var r = 0; r < block.righe.length; r++) {
        var etichetta = String(block.righe[r][0] || '').trim().toLowerCase();
        //Creo e popolo array valori con tutti i valori dalla colonna B in avanti
        var valori = block.righe[r].slice(1); //per ciascun blocco (block=blocks[b]) ciclo sulle righe e recupero i valori dalla seconda colonna in poi (indice 1 con il .slice(1))

        //in base al valore dell'etichetta popolo l'array/riga corrispondete con l'array corretto
        switch (etichetta) {
          case 'data': rigaDate = valori; break;
          case 'ore lavorate': rigaOre = valori; break;
          case 'evento': rigaEv1 = valori; break;
          case 'evento 2': rigaEv2 = valori; break;
          case 'evento 3': rigaEv3 = valori; break;
          //ogni volta che ciclo tra le etichette del dipendente e inocontro l'etichetta ore evento ++ contatore
          //in base al valore del contatore popolo le ore dell'evento 1,2 o 3
          case 'ore evento':
            contatoreOreEvento++;
            if (contatoreOreEvento == 1) rigaOreEv1 = valori;
            else if (contatoreOreEvento == 2) rigaOreEv2 = valori;
            else if (contatoreOreEvento == 3) rigaOreEv3 = valori;
            break;
          case 'giorno':
          case '------':
            break;
          default:
            avvisi.push('Etichetta non riconosciuta: "' + etichetta + '" (dipendente: ' + block.nome + ')');
        }
      }

      var etichetteMancanti = [];
      if (rigaDate === null) etichetteMancanti.push('Data');
      if (rigaOre === null) etichetteMancanti.push('Ore lavorate');
      if (rigaEv1 === null) etichetteMancanti.push('Evento');
      if (rigaOreEv1 === null) etichetteMancanti.push('Ore evento (1)');
      if (rigaEv2 === null) etichetteMancanti.push('Evento 2');
      if (rigaOreEv2 === null) etichetteMancanti.push('Ore evento (2)');
      if (rigaEv3 === null) etichetteMancanti.push('Evento 3');
      if (rigaOreEv3 === null) etichetteMancanti.push('Ore evento (3)');
      if (etichetteMancanti.length > 0) {
        avvisi.push(block.nome + ': etichette mancanti: ' + etichetteMancanti.join(', ') + '. Dipendente saltato.');
        continue;
      }
      // Start Ciclo 3: scorre i giorni del mese
      for (var d = 0; d < rigaDate.length; d++) {
        if (rigaDate[d] == '' || rigaDate[d] == null) continue;

        var data = String(rigaDate[d]);
        //if (data.length == 5) data = '0' + data; -->aggiungo uno 0 davanti alla data in input se voglio il formato DDMMYY
        var oreLavorate = 0;
        if (rigaOre && rigaOre[d] !== '' && rigaOre[d] !== null && rigaOre[d] !== undefined) {
          oreLavorate = parseFloat(String(rigaOre[d]).replace(',', '.'));//se ore lavorate è popolato per la colonna d-esima lo converto da ,a .
          if (isNaN(oreLavorate)) oreLavorate = 0;
        }
        //Popolo le variabili ev1, ev2 e ev3 con la stringa che trova in corrispondenza della colonna
        var ev1 = rigaEv1 ? String(rigaEv1[d] || '') : '';
        var ev2 = rigaEv2 ? String(rigaEv2[d] || '') : '';
        var ev3 = rigaEv3 ? String(rigaEv3[d] || '') : '';

        var oreEv1 = 0;
        if (rigaOreEv1 && rigaOreEv1[d] !== '' && rigaOreEv1[d] !== null) {
          oreEv1 = parseFloat(String(rigaOreEv1[d]).replace(',', '.'));
          if (isNaN(oreEv1)) oreEv1 = 0;
        }

        var oreEv2 = 0;
        if (rigaOreEv2 && rigaOreEv2[d] !== '' && rigaOreEv2[d] !== null) {
          oreEv2 = parseFloat(String(rigaOreEv2[d]).replace(',', '.'));
          if (isNaN(oreEv2)) oreEv2 = 0;
        }

        var oreEv3 = 0;
        if (rigaOreEv3 && rigaOreEv3[d] !== '' && rigaOreEv3[d] !== null) {
          oreEv3 = parseFloat(String(rigaOreEv3[d]).replace(',', '.'));
          if (isNaN(oreEv3)) oreEv3 = 0;
        }

        var oreLavorateInt = Math.round(oreLavorate * 100);
        //Popolo la variabile giornoLavorativo considerando l'incongruenza tra BusinessCase e Csv 
        // il giorno è lavorativo (0) se il dipendente ha lavorato almeno un'ora OPPURE se ha un evento registrato.
        var giornoLavorativo = (oreLavorate >= 1 || ev1 != '' || ev2 != '' || ev3 != '') ? 0 : 1;


        //verifico per ogni colonna se l'evento esiste altrimenti popolo array avvisi
        // causale ev1
        var codCausale1 = '';
        if (ev1 != '') {
          if (causali[ev1]) {
            codCausale1 = causali[ev1];
          } else {
            avvisi.push('Causale non mappata: ' + ev1);
          }
        }

        // causale ev2
        var codCausale2 = '';
        if (ev2 != '') {
          if (causali[ev2]) {
            codCausale2 = causali[ev2];
          } else {
            avvisi.push('Causale non mappata: ' + ev2);
          }
        }

        // causale ev3
        var codCausale3 = '';
        if (ev3 != '') {
          if (causali[ev3]) {
            codCausale3 = causali[ev3];
          } else {
            avvisi.push('Causale non mappata: ' + ev3);
          }
        }

        // scrivo le righe
        //"Se un determinato giorno non ha eventi, allora solo 1 riga con le ore lavorate e i campi codice causale e ore dell'evento vuoti."
        if (ev1 == '' && ev2 == '' && ev3 == '') {
          righeOutput.push([codice, codiceDipendente, data, '', 0, oreLavorateInt, giornoLavorativo, ''].join(','));
        } else {
          //"Se un determinato giorno ha 1 evento, 1 riga con le ore lavorate e i dettagli dell'evento."
          if (ev1 != '') {
            righeOutput.push([codice, codiceDipendente, data, codCausale1, Math.round(oreEv1 * 100), oreLavorateInt, giornoLavorativo, ''].join(','));
          }
          //"Se un determinato giorno ha 2 eventi, 2 righe, la prima con i dettagli del primo evento, la seconda con il secondo. Il numero di ore lavorate rimane uguale in entrambe le righe."
          if (ev2 != '') {
            righeOutput.push([codice, codiceDipendente, data, codCausale2, Math.round(oreEv2 * 100), oreLavorateInt, giornoLavorativo, ''].join(','));
          }
          //"Se un determinato giorno ha 3 eventi, 3 righe. Il numero di ore lavorate rimane uguale in tutte e tre le righe."
          if (ev3 != '') {
            righeOutput.push([codice, codiceDipendente, data, codCausale3, Math.round(oreEv3 * 100), oreLavorateInt, giornoLavorativo, ''].join(','));
          }
        }
      }//End Ciclo 3
    }// End Ciclo 2

    if (righeOutput.length <= 1) {
      errore.textContent = 'Nessun dato valido trovato nel file. Verifica la struttura del documento.';
      errore.style.display = 'block';
      return;
    }

    // creo il file CSV e il link per scaricarlo
    var csvFinale = righeOutput.join('\r\n');
    var blob = new Blob([csvFinale], { type: 'text/csv' });
    var url = URL.createObjectURL(blob);

    var linkDownload = document.getElementById('link-download');
    linkDownload.href = url;
    if (avvisi.length == 0) {
      linkDownload.download = 'Turni_Jet_' + codice + '.csv';
    }
    else {
      linkDownload.download = 'Turni_Jet_' + codice + '_WErrors.csv';
    }

    linkDownload.onclick = function () {
      setTimeout(function () { location.reload(); }, 1500);
    };

    var messaggio = document.getElementById('messaggio');
    if (avvisi.length > 0) {
      messaggio.textContent = '⚠️Conversione completata con ' + avvisi.length + ' avvisi: ' + avvisi.join(' | ') + '⚠️';
      messaggio.style.color = 'orange';
      /*
      Da utilizzare nel caso in cui voglia impedire download
      document.getElementById('link-download').style.display = 'none';*/

    } else {
      messaggio.textContent = 'Conversione completata. ' + (righeOutput.length - 1) + ' righe generate.';
      messaggio.style.color = 'green';
      /*
    Da utilizzare nel caso in cui voglia impedire download nell'if sopra
     document.getElementById('link-download').style.display = 'inline-flex';*/

    }

    risultato.style.display = 'block';
  };

  reader.readAsArrayBuffer(file);
}
