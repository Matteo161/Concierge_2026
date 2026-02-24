/**
 * CONCIERGE 2026 - HOTEL MINERVA AREZZO
 * VERSIONE STABILE ORGANIZZATA PER MODULI
 * * STRUTTURA:
 * 1. Configurazione & Utility (Base)
 * 2. Modulo EDICOLA (Logica + Email)
 * 3. Modulo LAVANDERIA (Logica + Email)
 * 4. Modulo OGGETTI DIMENTICATI (aggiornato al 24.02.26)
 * 5. Modulo RISTORANTE (aggiornato al 19.02.26 moduli sicurezza)
 * 6. Modulo PALESTRA (aggiornato al 24.02.26 layout e moduli sicurezza)
 */

function doGet() {
  return HtmlService.createTemplateFromFile('index')
      .evaluate()
      .setTitle('Minerva Concierge 2026')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// =================================================================================================
// --- 1. CONFIGURAZIONE, LETTURA DATI & UTILITY ---
// =================================================================================================

function getDatiInizialiTotali() {
  // CONFIGURAZIONE DI BASE (FALLBACK DI SICUREZZA)
  var config = {
    testate: ["Corriere della Sera", "La Repubblica", "La Nazione", "Gazzetta dello Sport", "Il Sole 24 Ore"],
    operatori: ["Receptionist", "Notturno"],
    lavanderia_prezzi: [
      {capo: "Giacca", prezzo: 12.00}, {capo: "Pantalone", prezzo: 8.00},
      {capo: "Gonna", prezzo: 10.00}, {capo: "Camicia", prezzo: 9.00},
      {capo: "Camicia di seta", prezzo: 10.00}, {capo: "Cappotto", prezzo: 18.00},
      {capo: "Golf", prezzo: 9.00}, {capo: "Pigiama", prezzo: 12.00},
      {capo: "Impermeabile", prezzo: 18.00}, {capo: "Piumino d'oca", prezzo: 18.00},
      {capo: "Biancheria intima uomo", prezzo: 3.00}, {capo: "Biancheria intima donna", prezzo: 4.00},
      {capo: "Maglietta", prezzo: 8.00}, {capo: "Cravatta", prezzo: 6.00},
      {capo: "Gilet", prezzo: 6.00}, {capo: "Calzini", prezzo: 3.00},
      {capo: "Giacca (stiro)", prezzo: 10.00}, {capo: "Pantalone (stiro)", prezzo: 7.00},
      {capo: "Camicia (stiro)", prezzo: 7.00}
    ],
    servizi_lavanderia: ["Lavaggio e Stiratura", "Solo Stiratura"],
    azienda: { nome_hotel: "Hotel Minerva" }
  };

  // LETTURA DAL DATABASE (FOGLIO 'CONFIG')
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("config");
    
    if(sheet) {
      var data = sheet.getDataRange().getValues();
      var ops = []; 
      var capiDB = [];
      var testateDB = []; 

      for (var i = 1; i < data.length; i++) {
        var tipo = String(data[i][0]).trim();
        var voce = String(data[i][1]).trim();
        var valore = data[i][2];

        // 1. Operatori
        if (tipo === "operatore" && voce) ops.push(voce);

        // 2. Edicola
        if (tipo === "edicola" && voce) testateDB.push(voce);

        // 3. Lavanderia (Pulizia Prezzi da '€ 12,00' a 12.00)
        if (tipo === "lavanderia_prezzi" && voce) {
          var p = typeof valore === 'number' ? valore : parseFloat(String(valore).replace("€","").replace(",","."));
          if (!isNaN(p)) capiDB.push({ capo: voce, prezzo: p });
        }
      }

      // Sovrascrittura Configurazione
      if(ops.length > 0) config.operatori = ops;
      if(testateDB.length > 0) config.testate = testateDB;
      if(capiDB.length > 0) config.lavanderia_prezzi = capiDB;
    }
  } catch (e) { console.log("Errore config: " + e); }
  
  return config;
}

// UTILITY: Parsing Data Italiana
function parseDateItalian(str) {
  if(!str) return null;
  if (str instanceof Date) return str;
  try {
    var parts = str.toString().split(" ")[0].split("/");
    if(parts.length === 3) return new Date(parts[2], parts[1] - 1, parts[0]);
    return new Date(str); 
  } catch(e) { return null; }
}

// UTILITY: Legge Email Destinatario da Config (Cella C2)
function getEmailDestinatario() {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("config");
    var email = sheet.getRange(2, 3).getValue(); // Riga 2, Colonna 3
    if (email && email.toString().indexOf("@") > -1) return email;
    return null; 
  } catch (e) { return null; }
}

// UTILITY: Legge Nome Hotel da Config (Cella C3)
function getNomeHotel() {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("config");
    var nome = sheet.getRange(3, 3).getValue(); // Riga 3, Colonna 3
    return nome || "Hotel Minerva Arezzo";
  } catch (e) { return "Hotel Minerva Arezzo"; }
}


// =================================================================================================
// --- 2. MODULO EDICOLA ---
// =================================================================================================

function registraEdicola(dati) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("edicola");
  
  var dataOra = new Date(); 
  var dataOggiStringa = Utilities.formatDate(dataOra, "GMT+1", "dd/MM/yyyy");
  
  // 1. CONTROLLO DUPLICATI (Una registrazione al giorno)
  var storico = sheet.getDataRange().getValues();
  for (var i = 1; i < storico.length; i++) {
    var dataRiga = "";
    try {
      if (storico[i][0] instanceof Date) {
        dataRiga = Utilities.formatDate(storico[i][0], "GMT+1", "dd/MM/yyyy");
      } else {
        dataRiga = String(storico[i][0]).substring(0, 10);
      }
    } catch(e) { continue; }
    
    if (dataRiga === dataOggiStringa) {
      return { status: "DUPLICATE", msg: "Attenzione: Esiste già una registrazione per la data di oggi (" + dataOggiStringa + ")." };
    }
  }
  
  // 2. REGISTRAZIONE
  var prezzoNum = 0;
  try {
    prezzoNum = parseFloat(dati.prezzo.toString().replace(",", ".")) || 0;
  } catch(e) { prezzoNum = 0; }

  sheet.insertRowBefore(2); 
  sheet.getRange(2, 1, 1, 5).setValues([[dataOra, dati.stato, prezzoNum, dati.operatore, dati.note]]);
  
  return { status: "OK" };
}

function getUltimeRegistrazioniEdicola() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("edicola");
  var lastRow = sheet.getLastRow();
  
  if (lastRow < 2) return { lista: [], totale: "0,00" };
  
  var dati = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  var oggi = new Date();
  var meseCorr = oggi.getMonth();
  var annoCorr = oggi.getFullYear();
  var totaleMese = 0;
  var lista = [];
  
  // MODIFICA QUI: Scansione dall'alto (riga 2 = più recente) verso il basso
  // Invece di partire dalla fine, parte da 0 (il record appena inserito in cima al foglio)
  for (var i = 0; i < dati.length; i++) {
    var r = dati[i];
    var d = r[0] instanceof Date ? r[0] : new Date(r[0]);
    
    // FILTRO MESE CORRENTE
    if (d.getMonth() === meseCorr && d.getFullYear() === annoCorr) {
      var dataStr = Utilities.formatDate(d, "GMT+1", "dd/MM/yyyy HH:mm");
      var p = parseFloat(r[2]) || 0;
      
      if (r[1] !== "Chiusa") totaleMese += p;
      
      lista.push({
        data: dataStr, stato: r[1], prezzo: p, operatore: r[3], note: r[4], rigaIndex: i + 2
      });
    }
  }
  
  return { lista: lista, totale: totaleMese.toFixed(2).replace(".", ",") };
}



function eliminaRigaEdicola(idx) {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("edicola").deleteRow(idx);
}

// EMAIL EDICOLA
  function inviaEmailIstanteEdicola() {
    var emailDest = getEmailDestinatario();
    if (!emailDest) return "ERRORE: Nessuna email configurata in Config (Cella C2)";

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("edicola");
    var data = sheet.getDataRange().getValues();
    
    var oggi = new Date();
    var meseCorr = oggi.getMonth();
    var annoCorr = oggi.getFullYear();
    var nomiMesi = ["Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno", "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre"];
    
    var righeHTML = "";
    var totale = 0;

    // MODIFICA: Scansione dal fondo (dati vecchi) verso l'alto (dati nuovi)
    for (var i = data.length - 1; i >= 1; i--) {
      var r = data[i];
      var d = r[0] instanceof Date ? r[0] : new Date(r[0]);
      
      // Filtriamo per mese corrente
      if (d.getMonth() === meseCorr && d.getFullYear() === annoCorr) {
        var dataStr = Utilities.formatDate(d, "GMT+1", "dd/MM/yyyy");
        var prezzo = parseFloat(r[2]) || 0;
        totale += prezzo;
        
        var importoVisivo = (r[1] === "Chiusa") ? "CHIUSO" : "€ " + prezzo.toFixed(2);
        var colore = (r[1] === "Chiusa") ? "#999" : "#000";

        righeHTML += `
          <tr>
            <td style="padding:5px; border-bottom:1px solid #ccc;">${dataStr}</td>
            <td style="padding:5px; border-bottom:1px solid #ccc;">${r[3]}</td>
            <td style="padding:5px; border-bottom:1px solid #ccc; color:${colore}">${r[4] || '-'}</td>
            <td style="padding:5px; border-bottom:1px solid #ccc; text-align:right;"><b>${importoVisivo}</b></td>
          </tr>`;
      }
    }

    var corpoEmail = `
      <h2 style="color:#003366;">Report Edicola: ${nomiMesi[meseCorr]} ${annoCorr}</h2>
      <table style="width:100%; border-collapse:collapse; font-family:Arial, sans-serif;">
        <tr style="background:#eee; text-align:left;">
          <th style="padding:5px;">Data</th><th>Operatore</th><th>Note</th><th style="text-align:right;">Importo</th>
        </tr>
        ${righeHTML}
      </table>
      <h3 style="text-align:right; color:#003366;">TOTALE MESE: € ${totale.toFixed(2)}</h3>
      <hr>
      <p style="font-size:0.8em; color:#666;">Generato da Concierge Hotel Minerva</p>
    `;

    MailApp.sendEmail({
      to: emailDest,
      subject: "Report Edicola - " + nomiMesi[meseCorr],
      htmlBody: corpoEmail
    });

    return "Email Edicola inviata.";
  }





// =================================================================================================
// --- 3. MODULO LAVANDERIA ---
// =================================================================================================

function registraLavanderia(d) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("lavanderia");
  var dataOggi = new Date(); 
  
  // Pulizia Prezzi
  var pPassivo = 0; var pAttivo = 0;
  try {
    pPassivo = parseFloat(d.prezzoPassivo.toString().replace(",", ".")) || 0;
    pAttivo = parseFloat(d.prezzoHotel.toString().replace(",", ".")) || 0;
  } catch(e) { }

  sheet.insertRowBefore(2);
  sheet.getRange(2, 1, 1, 11).setValues([[
    dataOggi, d.camera, d.ospite, d.capo, 1, d.servizio, 
    pPassivo, pAttivo, "Consegnato", d.note || "", "LAV-" + new Date().getTime()
  ]]);
  return "OK";
}

function getUltimeRegistrazioniLavanderia() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("lavanderia");
  var lastRow = sheet.getLastRow();
  
  if (lastRow < 2) return [];
  
  var dati = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
  var oggi = new Date();
  var meseCorr = oggi.getMonth();
  var annoCorr = oggi.getFullYear();
  var lista = [];
  
  // MODIFICA QUI: Scansione dall'alto (più recente) verso il basso (più vecchio) come Edicola
  for (var i = 0; i < dati.length; i++) {
    var r = dati[i];
    var d = r[0] instanceof Date ? r[0] : new Date(r[0]);
    
    if (d.getMonth() === meseCorr && d.getFullYear() === annoCorr) {
      var dataStr = Utilities.formatDate(d, "GMT+1", "dd/MM/yyyy");
      lista.push({
        data: dataStr, camera: r[1], ospite: r[2], dettaglio: r[3], servizio: r[5],
        prezzoPassivo: r[6], prezzoHotel: r[7], rigaIndex: i + 2
      });
    }
  }
  return lista; 
}

function eliminaRigaLavanderia(idx) {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("lavanderia").deleteRow(idx);
}

// EMAIL LAVANDERIA
function inviaEmailGeneraleLavanderia() {
  var emailDest = getEmailDestinatario();
  var nomeHotel = getNomeHotel();
  if (!emailDest) return "ERRORE: Configura email in C2";

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("lavanderia");
  var data = sheet.getDataRange().getValues();
  
  var oggi = new Date();
  var meseCorr = oggi.getMonth();
  var annoCorr = oggi.getFullYear();
  var nomiMesi = ["Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno", "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre"];
  
  var righeHTML = "";
  var totAttivo = 0;
  var totPassivo = 0;

  // MODIFICA: Scansione dal fondo (dati vecchi) verso l'alto (dati nuovi)
  for (var i = data.length - 1; i >= 1; i--) {
    var r = data[i];
    var d = r[0] instanceof Date ? r[0] : new Date(r[0]);
    
    if (d.getMonth() === meseCorr && d.getFullYear() === annoCorr) {
      var dataStr = Utilities.formatDate(d, "GMT+1", "dd/MM/yyyy");
      var pPass = parseFloat(r[6]) || 0;
      var pAtt = parseFloat(r[7]) || 0;
      
      totAttivo += pAtt;
      totPassivo += pPass;

      righeHTML += `
        <tr>
          <td style="padding:5px; border-bottom:1px solid #ccc;">${dataStr}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc;">${r[1]}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc;">${r[2]}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc; font-size:0.9em;">${r[3]}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc; text-align:right; color:#666;">€ ${pPass.toFixed(2)}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc; text-align:right;"><b>€ ${pAtt.toFixed(2)}</b></td>
        </tr>`;
    }
  }

  var corpoEmail = `
    <h2 style="color:#003366;">${nomeHotel}</h2>
    <h3 style="color:#444;">Report Lavanderia: ${nomiMesi[meseCorr]} ${annoCorr}</h3>
    <table style="width:100%; border-collapse:collapse; font-family:Arial, sans-serif;">
      <tr style="background:#eee; text-align:left;">
        <th style="padding:5px;">Data</th><th>Cam</th><th>Ospite</th><th>Dettagli</th>
        <th style="text-align:right;">Passivo</th><th style="text-align:right;">Attivo</th>
      </tr>
      ${righeHTML}
    </table>
    <div style="text-align:right; margin-top:20px;">
      <p style="color:#c62828;">TOTALE COSTO PASSIVO: € ${totPassivo.toFixed(2)}</p>
      <h3 style="color:#003366; margin-top:5px;">TOTALE ADDEBITI HOTEL: € ${totAttivo.toFixed(2)}</h3>
    </div>
    <hr>
    <p style="font-size:0.8em; color:#666;">Generato da Concierge ${nomeHotel}</p>
  `;

  MailApp.sendEmail({ to: emailDest, subject: "Report Lavanderia - " + nomiMesi[meseCorr], htmlBody: corpoEmail });
  return "Email Lavanderia inviata.";
}





// =================================================================================================
// --- 4. MODULO OGGETTI DIMENTICATI (CORRETTO & POTENZIATO 24.02.26) ---
// =================================================================================================

function registraOggettoSuFoglio(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("oggetti_dimenticati");
  if (!sheet) sheet = ss.getSheetByName("oggetti"); // Fallback
  
  var oggi = new Date();
  
  // 1. Calcolo Date
  // Scadenza Magazzino: Ultimo giorno del mese corrente
  var fineMese = new Date(oggi.getFullYear(), oggi.getMonth() + 1, 0);
  
  // Scadenza Smaltimento: Oggi + 1 Anno + 1 Giorno
  var smaltimento = new Date(oggi);
  smaltimento.setFullYear(smaltimento.getFullYear() + 1);
  smaltimento.setDate(smaltimento.getDate() + 1);
  
  // 2. Generazione ID AUTO (AAAAMMDD-COGNOMENOME-CAMERA)
  var yyyy = oggi.getFullYear();
  var mm = (oggi.getMonth()+1).toString().padStart(2, '0');
  var dd = today = oggi.getDate().toString().padStart(2, '0');
  var dataID = yyyy + mm + dd;
  
  // Pulizia Ospite (Rimuove spazi, tutto maiuscolo, prende max 10 caratteri)
  var ospiteClean = p.ospite.replace(/[^a-zA-Z0-9]/g, "").toUpperCase();
  if(ospiteClean.length > 12) ospiteClean = ospiteClean.substring(0, 12);
  
  var id = dataID + "-" + ospiteClean + "-" + (p.camera || "XXX");
  
  sheet.insertRowBefore(2);
  sheet.getRange(2, 1, 1, 9).setValues([[
    oggi, // A: Data Inserimento (Oggetto Data)
    id,   // B: ID Auto
    p.camera, 
    p.ospite, 
    p.desc, 
    p.stato, 
    fineMese, // G: Scadenza Magazzino
    smaltimento, // H: Scadenza Smaltimento
    p.note
  ]]);
  
  return "Oggetto registrato: " + id;
}

function getListaOggettiDimenticati() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("oggetti_dimenticati") || ss.getSheetByName("oggetti");
  
  if (!sheet) return { lista: [], alerts: [] };

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { lista: [], alerts: [] };
  
  // MODIFICA 1: Leggiamo fino a 2000 righe per coprire tutto l'anno storico
  var righeDaLeggere = Math.min(lastRow - 1, 2000); 
  // Partiamo dalla riga 2
  var dati = sheet.getRange(2, 1, righeDaLeggere, 9).getValues();
  
  var oggi = new Date();
  var lista = [];
  var alerts = [];
  var countSmaltire = 0;
  
  // Scansione dal basso (più recenti) verso l'alto, così i nuovi sono primi
    for (var i = 0; i < dati.length; i++) {
    var r = dati[i];
    var idBox = r[1] ? String(r[1]) : "";
    if (idBox === "") continue; 
    
    var dataInsStr = "N/D";
    try {
      if (r[0] instanceof Date) dataInsStr = Utilities.formatDate(r[0], "GMT+1", "dd/MM/yyyy");
      else if (r[0]) dataInsStr = String(r[0]).substring(0, 10);
    } catch(e) {}

    var dataSmaltObj = null;
    var dataSmaltStr = "";
    try {
      if (r[7] instanceof Date) {
        dataSmaltObj = r[7];
        dataSmaltStr = Utilities.formatDate(r[7], "GMT+1", "dd/MM/yyyy");
      }
    } catch(e) {}
    
    // Alert Smaltimento
    if (dataSmaltObj && dataSmaltObj < oggi && r[5] !== "Smaltito" && r[5] !== "Restituito") {
      countSmaltire++;
    }

    lista.push({
      data_ins: dataInsStr,
      id_box: idBox,
      camera: String(r[2] || ""), 
      ospite: String(r[3] || ""),
      descrizione: String(r[4] || ""),
      stato: String(r[5] || "Depositato"),
      scad_mag: r[6] instanceof Date ? Utilities.formatDate(r[6], "GMT+1", "dd/MM/yyyy") : "",
      scad_smalt: dataSmaltStr,
      note: String(r[8] || ""), // Qui c'è tutto lo storico separato da |
      rigaIndex: i + 2
    });
  }
  
  
   // Alerts
  var fineMese = new Date(oggi.getFullYear(), oggi.getMonth() + 1, 0);
  var giorniAllaFine = (fineMese - oggi) / (1000 * 60 * 60 * 24);
  
  // Array per garantire che il mese sia sempre in Italiano (evita "FEBRUARY")
  var mesiItaliani = ["Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno", "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre"];
  var nomeMese = mesiItaliani[oggi.getMonth()];
  
  // MODIFICA: Avviso ridotto a 3 giorni con testo rassicurante
  if (giorniAllaFine <= 3 && giorniAllaFine >= 0) {
     alerts.push("📦 <b>Promemoria Temporaneo:</b> " + nomeMese + " si avvicina al termine, iniziare a preparare e chiudere il pacco per il magazzino.");
  }
  
  if (countSmaltire > 0) {
     alerts.push("⚠️ <b>DA SMALTIRE:</b> " + countSmaltire + " oggetti scaduti (1 Anno + 1 Giorno).");
  }

  return { lista: lista, alerts: alerts };
} 



function aggiornaStatoOggetto(id, stato, nota) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("oggetti_dimenticati") || ss.getSheetByName("oggetti");
  var data = sheet.getDataRange().getValues();
  
  for(var i=1; i<data.length; i++) {
    if(String(data[i][1]) === String(id)) { // Cerca per ID (Colonna B)
      sheet.getRange(i+1, 6).setValue(stato); // Aggiorna Stato (Colonna F)
      if(nota) {
        var notaVecchia = data[i][8] || "";
        var dataNota = Utilities.formatDate(new Date(), "GMT+1", "dd/MM");
        sheet.getRange(i+1, 9).setValue(notaVecchia + " [" + dataNota + ": " + nota + "]");
      }
      return "OK";
    }
  }
  return "Oggetto non trovato";
}





// =================================================================================================
// --- 5. MODULO RISTORANTE --- (aggiornato al 19.02.26)
// =================================================================================================

function registraRistorante(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("ristorante");
  if(p.id_modifica) gestisciRigaRistorante(p.id_modifica, "elimina");
  
  var id = p.id_modifica || ("R-" + new Date().getTime());
  if(p.isStopSales) {
    p.nome = "⛔ STOP VENDITE"; p.camera="-"; p.pax=0; p.stato="CHIUSO"; id="STOP-"+p.data+"-"+p.turno;
  }
  
  sheet.insertRowBefore(2);
  // Salvataggio con stato di default "Attiva"
  sheet.getRange(2, 1, 1, 12).setValues([[
    p.data, p.turno, p.ora, p.nome, p.camera, p.tel, p.mail, p.pax, p.tavolo, p.note, p.stato || "Attiva", id
  ]]);
  return {status: "OK"};
}

function getPrenotazioniRistorante(dataStr) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("ristorante");
  var lastRow = sheet.getLastRow();
  if(lastRow < 2) return {lista:[], closedPranzo:false, closedCena:false};
  
  var dati = sheet.getRange(2, 1, Math.min(lastRow-1, 500), 12).getValues();
  var out = [], cp = false, cc = false;
  
  for(var i=0; i<dati.length; i++) {
    if(!dati[i][0]) continue;
    var dRaw = dati[i][0] instanceof Date ? Utilities.formatDate(dati[i][0], "GMT+1", "yyyy-MM-dd") : new Date(dati[i][0]).toISOString().substr(0,10);
    
    if(dRaw === dataStr) {
      if(dati[i][10] === "CHIUSO") {
        if(dati[i][1] === "Pranzo") cp = true;
        if(dati[i][1] === "Cena") cc = true;
      }
      out.push({
        data: dRaw, turno: dati[i][1], ora: String(dati[i][2]).substring(0,5), nome: dati[i][3], camera: dati[i][4],
        tel: dati[i][5], mail: dati[i][6], pax: dati[i][7], tavolo: dati[i][8],
        note: dati[i][9], stato: dati[i][10], id: dati[i][11]
      });
    }
  }
  return {lista: out, closedPranzo: cp, closedCena: cc};
}

function gestisciRigaRistorante(id, az) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("ristorante");
  var data = sheet.getDataRange().getValues();
  for(var i=1; i<data.length; i++) {
    if(String(data[i][11]) === String(id)) {
      if(az === "elimina") sheet.deleteRow(i+1);
      else if(az === "cancella_logica") sheet.getRange(i+1, 11).setValue("Cancellata");
      else if(az === "ripristina") sheet.getRange(i+1, 11).setValue("Attiva");
      return;
    }
  }
}





// =================================================================================================
// --- 6. MODULO PALESTRA ---
// =================================================================================================

function registraPalestra(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("palestra");
  if(p.id_modifica) gestisciRigaPalestra(p.id_modifica, "elimina_fisica");
  
  var id1 = p.id_modifica || ("PAL-" + new Date().getTime());
  var arm1 = p.isCombo ? "" : p.armadietto;
  
  sheet.insertRowBefore(2);
  sheet.getRange(2, 1, 1, 12).setValues([[
    p.data, p.ora_inizio, p.ora_fine, p.ambiente, p.camera, p.nome, p.pax, arm1, p.note, p.stato, "", id1
  ]]);
  
  if(p.isCombo) {
    var id2 = "PAL-" + (new Date().getTime() + 100);
    var hStart = parseInt(p.ora_inizio.split(":")[0]) + 1;
    var start2 = (hStart<10?"0":"")+hStart + ":" + p.ora_inizio.split(":")[1];
    var hEnd = hStart + 1;
    var end2 = (hEnd<10?"0":"")+hEnd + ":" + p.ora_inizio.split(":")[1];
    
    sheet.insertRowBefore(2);
    sheet.getRange(2, 1, 1, 12).setValues([[
      p.data, start2, end2, "Bagno Turco", p.camera, p.nome, p.pax, p.armadietto, "Percorso Completo", p.stato, "", id2
    ]]);
  }
  return {status: "OK"};
}

function getPrenotazioniPalestra(dataStr) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("palestra");
  var lastRow = sheet.getLastRow();
  if(lastRow < 2) return [];
  var dati = sheet.getRange(2, 1, lastRow-1, 12).getValues();
  var out = [];
  for(var i=0; i<dati.length; i++) {
    if(!dati[i][0]) continue;
    var dRaw = dati[i][0] instanceof Date ? Utilities.formatDate(dati[i][0], "GMT+1", "yyyy-MM-dd") : new Date(dati[i][0]).toISOString().substr(0,10);
    if(dRaw === dataStr) {
      out.push({
        data_iso: dRaw, ora_inizio: dati[i][1], ora_fine: dati[i][2],
        ambiente: dati[i][3], camera: dati[i][4], nome: dati[i][5],
        pax: dati[i][6], armadietto: dati[i][7], note: dati[i][8],
        stato: dati[i][9], id: dati[i][11]
      });
    }
  }
  return out;
}

function gestisciRigaPalestra(id, az) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("palestra");
  var data = sheet.getDataRange().getValues();
  for(var i=1; i<data.length; i++) {
    if(String(data[i][11]) === String(id)) {
      if(az === "elimina_fisica") sheet.deleteRow(i+1);
      else if(az === "cancella") sheet.getRange(i+1, 10).setValue("Cancellata");
      else if(az === "ripristina") sheet.getRange(i+1, 10).setValue("Attiva");
      return;
    }
  }
}


// --- AUTOMAZIONE BAGNO TURCO (Check Intelligente 3 Ore) ---
function controllaAutomazionePalestra() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("palestra");
  var lastRow = sheet.getLastRow();
  
  if (lastRow < 2) return;
  
  var dati = sheet.getRange(2, 1, lastRow - 1, 12).getValues();
  var adesso = new Date();
  var emailDest = getEmailDestinatario(); 
  if (!emailDest) return;

  for (var i = 0; i < dati.length; i++) {
    var r = dati[i];
    
    // Controlliamo se è Bagno Turco, non cancellato e non ancora processato
    if (String(r[3]) === "Bagno Turco" && String(r[9]) !== "Cancellata" && String(r[10]) === "") {
      
      var dataPren = r[0];
      var oraInizio = r[1];
      
      if (dataPren instanceof Date && oraInizio) {
        var partiOra = oraInizio.split(":");
        var dataTarget = new Date(dataPren);
        dataTarget.setHours(parseInt(partiOra[0]), parseInt(partiOra[1]), 0);
        
        var diffMs = dataTarget - adesso;
        var diffMinuti = Math.floor(diffMs / 60000);
        
        // Se mancano tra 100 e 140 minuti (circa 2 ore)
        if (diffMinuti >= 100 && diffMinuti <= 140) {
          
          // --- CONTROLLO 3 ORE PRECEDENTI ---
          var giaCaldo = false;
          
          for (var j = 0; j < dati.length; j++) {
            if (i === j) continue; // Salta se stesso
            var r2 = dati[j];
            
            // Cerchiamo altre prenotazioni Bagno Turco non cancellate
            if (String(r2[3]) === "Bagno Turco" && String(r2[9]) !== "Cancellata") {
               var dp2 = r2[0];
               var ora2 = r2[1];
               
               if (dp2 instanceof Date && ora2) {
                  // Controlliamo che sia lo STESSO giorno
                  if (dp2.toDateString() === dataPren.toDateString()) {
                     var parti2 = ora2.split(":");
                     var dt2 = new Date(dp2);
                     dt2.setHours(parseInt(parti2[0]), parseInt(parti2[1]), 0);
                     
                     // Calcoliamo quanti minuti ci sono tra le due prenotazioni
                     var diffTraPrenotazioni = (dataTarget - dt2) / 60000;
                     
                     // Se l'altra prenotazione è prima (diff > 0) ed entro le 3 ore (180 min)
                     if (diffTraPrenotazioni > 0 && diffTraPrenotazioni <= 180) {
                        giaCaldo = true;
                        break; // Trovata una vicina, smettiamo di cercare
                     }
                  }
               }
            }
          }
          
          // --- DECISIONE INVIO ---
          if (giaCaldo) {
             // Segna nel foglio ma non manda mail
             sheet.getRange(i + 2, 11).setValue("GIA' CALDO (NO EMAIL)");
          } else {
             // Manda mail e segna avvisato
             var soggetto = "🔥 ACCENSIONE BAGNO TURCO - Ore " + oraInizio;
             var corpo = `
               <h2 style="color:#c62828;">Avviso Bagno Turco</h2>
               <p>È prevista una prenotazione tra circa 2 ore. Il macchinario risulta attualmente spento o inutilizzato da oltre 3 ore.</p>
               <hr>
               <ul>
                 <li><strong>Orario Cliente:</strong> ${oraInizio}</li>
                 <li><strong>Camera:</strong> ${r[4]}</li>
                 <li><strong>Ospite:</strong> ${r[5]}</li>
               </ul>
               <p style="font-weight:bold;">Ricordarsi di accenderlo ora per averlo pronto in tempo.</p>
             `;
             MailApp.sendEmail({ to: emailDest, subject: soggetto, htmlBody: corpo });
             sheet.getRange(i + 2, 11).setValue("AVVISATO");
          }
        }
      }
    }
  }
}




// =================================================================================================
// --- TRIGGER AUTOMATICI DI FINE MESE (Da usare solo per gli Attivatori Programmati) ---
// =================================================================================================

function inviaReportMensileEdicola_AUTOMATICO() {
  var emailDest = getEmailDestinatario();
  if (!emailDest) return;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("edicola");
  var data = sheet.getDataRange().getValues();
  
  var oggi = new Date();
  
  // Calcolo Mese Precedente
  var meseScorso = oggi.getMonth() - 1;
  var annoTarget = oggi.getFullYear();
  if (meseScorso < 0) { 
    meseScorso = 11;
    annoTarget--;
  }
  
  var nomiMesi = ["Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno", "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre"];
  
  var righeHTML = "";
  var totale = 0;

  // Scansione dal fondo (dati vecchi) verso l'alto (dati nuovi) per ordine cronologico
  for (var i = data.length - 1; i >= 1; i--) {
    var r = data[i];
    var d = r[0] instanceof Date ? r[0] : new Date(r[0]);
    
    // Controlliamo se la riga appartiene al mese PRECEDENTE
    if (d.getMonth() === meseScorso && d.getFullYear() === annoTarget) {
      var dataStr = Utilities.formatDate(d, "GMT+1", "dd/MM/yyyy");
      var prezzo = parseFloat(r[2]) || 0;
      totale += prezzo;
      
      var importoVisivo = (r[1] === "Chiusa") ? "CHIUSO" : "€ " + prezzo.toFixed(2);
      var colore = (r[1] === "Chiusa") ? "#999" : "#000";

      righeHTML += `
        <tr>
          <td style="padding:5px; border-bottom:1px solid #ccc;">${dataStr}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc;">${r[3]}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc; color:${colore}">${r[4] || '-'}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc; text-align:right;"><b>${importoVisivo}</b></td>
        </tr>`;
    }
  }

  if (totale === 0 && righeHTML === "") return;

  var corpoEmail = `
    <h2 style="color:#003366;">Report CHIUSURA Mensile Edicola: ${nomiMesi[meseScorso]} ${annoTarget}</h2>
    <table style="width:100%; border-collapse:collapse; font-family:Arial, sans-serif;">
      <tr style="background:#eee; text-align:left;">
        <th style="padding:5px;">Data</th><th>Operatore</th><th>Note</th><th style="text-align:right;">Importo</th>
      </tr>
      ${righeHTML}
    </table>
    <h3 style="text-align:right; color:#003366;">TOTALE MESE: € ${totale.toFixed(2)}</h3>
    <hr>
    <p style="font-size:0.8em; color:#666;">Generato automaticamente dal Concierge Hotel Minerva</p>
  `;

  MailApp.sendEmail({
    to: emailDest,
    subject: "Report Edicola (Automazione) - " + nomiMesi[meseScorso] + " " + annoTarget,
    htmlBody: corpoEmail
  });
}

function inviaReportMensileLavanderia_AUTOMATICO() {
  var emailDest = getEmailDestinatario();
  var nomeHotel = getNomeHotel();
  if (!emailDest) return;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("lavanderia");
  var data = sheet.getDataRange().getValues();
  
  var oggi = new Date();
  
  // Calcolo Mese Precedente
  var meseScorso = oggi.getMonth() - 1;
  var annoTarget = oggi.getFullYear();
  if (meseScorso < 0) { 
    meseScorso = 11;
    annoTarget--;
  }
  
  var nomiMesi = ["Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno", "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre"];
  
  var righeHTML = "";
  var totAttivo = 0;
  var totPassivo = 0;

  // Scansione dal fondo (dati vecchi) verso l'alto (dati nuovi) per ordine cronologico
  for (var i = data.length - 1; i >= 1; i--) {
    var r = data[i];
    var d = r[0] instanceof Date ? r[0] : new Date(r[0]);
    
    // Filtro mese precedente
    if (d.getMonth() === meseScorso && d.getFullYear() === annoTarget) {
      var dataStr = Utilities.formatDate(d, "GMT+1", "dd/MM/yyyy");
      var pPass = parseFloat(r[6]) || 0;
      var pAtt = parseFloat(r[7]) || 0;
      
      totAttivo += pAtt;
      totPassivo += pPass;

      righeHTML += `
        <tr>
          <td style="padding:5px; border-bottom:1px solid #ccc;">${dataStr}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc;">${r[1]}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc;">${r[2]}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc; font-size:0.9em;">${r[3]}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc; text-align:right; color:#666;">€ ${pPass.toFixed(2)}</td>
          <td style="padding:5px; border-bottom:1px solid #ccc; text-align:right;"><b>€ ${pAtt.toFixed(2)}</b></td>
        </tr>`;
    }
  }

  if (totAttivo === 0 && totPassivo === 0 && righeHTML === "") return; 

  var corpoEmail = `
    <h2 style="color:#003366;">${nomeHotel}</h2>
    <h3 style="color:#444;">Report CHIUSURA Mensile Lavanderia: ${nomiMesi[meseScorso]} ${annoTarget}</h3>
    <table style="width:100%; border-collapse:collapse; font-family:Arial, sans-serif;">
      <tr style="background:#eee; text-align:left;">
        <th style="padding:5px;">Data</th><th>Cam</th><th>Ospite</th><th>Dettagli</th>
        <th style="text-align:right;">Passivo</th><th style="text-align:right;">Attivo</th>
      </tr>
      ${righeHTML}
    </table>
    <div style="text-align:right; margin-top:20px;">
      <p style="color:#c62828;">TOTALE COSTO PASSIVO: € ${totPassivo.toFixed(2)}</p>
      <h3 style="color:#003366; margin-top:5px;">TOTALE ADDEBITI HOTEL: € ${totAttivo.toFixed(2)}</h3>
    </div>
    <hr>
    <p style="font-size:0.8em; color:#666;">Generato automaticamente dal Concierge ${nomeHotel}</p>
  `;

  MailApp.sendEmail({
    to: emailDest,
    subject: "Report Lavanderia (Automazione) - " + nomiMesi[meseScorso] + " " + annoTarget,
    htmlBody: corpoEmail
  });
}