/**
 * Stempelzeit – Import für Google Sheets
 * ======================================
 * Übernimmt die CSV-Exporte der Stempelzeit-App (Hauptjob_….csv oder Minijob_….csv)
 * in die Monatsblätter dieser Tabelle. Gleiche Logik wie die Excel-Makros
 * modHauptjobImport.bas und modMinijobImport.bas:
 *   - jeder Eintrag landet im Blatt seines Monats („Januar 2027“ …),
 *   - fehlt ein Monatsblatt, wird es als Kopie des letzten Monats angelegt und
 *     in der Übersicht ergänzt,
 *   - über die App-ID (versteckte Spalte) kommt nichts doppelt; geänderte Zeiten
 *     werden aktualisiert.
 *
 * Einrichten: Erweiterungen → Apps Script → diesen ganzen Text einfügen → Speichern.
 * Danach die Tabelle neu laden: oben erscheint das Menü „Zeiten importieren“.
 *
 * @OnlyCurrentDoc
 */

var MONATE = ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli',
              'August', 'September', 'Oktober', 'November', 'Dezember'];
var ERSTE_ZEILE = 8;
var LETZTE_ZEILE = 47;
var UEBERSICHT = 'Übersicht';

// Aufbau der beiden Tabellen (Spalten wie in den Excel-Vorlagen)
var ART = {
  Hauptjob: {
    idSpalte: 12,            // L
    leeren: ['B8:E47', 'K8:L47'],
    uebernehmen: ['C4', 'D4', 'E4', 'F4'],
    uebErste: 17,
    uebSpalten: [['D', 'C6'], ['E', 'D6'], ['F', 'E6'], ['G', 'H6'], ['H', 'G6'], ['I', 'J4']]
  },
  Minijob: {
    idSpalte: 10,            // J
    leeren: ['B8:E47', 'I8:J47'],
    uebernehmen: ['C4', 'D4', 'E4'],
    uebErste: 26,
    uebSpalten: [['D', 'C6'], ['E', 'F6'], ['F', 'H4'], ['G', 'G6'], ['H', 'H6']]
  }
};

// ------------------------------------------------------------------ Menü

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Zeiten importieren')
    .addItem('CSV-Datei importieren …', 'importDialogZeigen')
    .addToUi();
}

function importDialogZeigen() {
  var html = HtmlService.createHtmlOutput(DIALOG_HTML).setWidth(480).setHeight(430);
  SpreadsheetApp.getUi().showModalDialog(html, 'Zeiten aus der Stempelzeit-App importieren');
}

var DIALOG_HTML = [
  '<!DOCTYPE html><html><head><base target="_top"><style>',
  'body{font-family:Arial,sans-serif;font-size:14px;color:#222;margin:0 4px}',
  'h3{font-size:14px;margin:14px 0 6px;color:#273645}',
  'textarea{width:100%;height:110px;box-sizing:border-box;font-family:monospace;font-size:12px}',
  'button{background:#273645;color:#fff;border:0;border-radius:4px;padding:9px 18px;font-size:14px;cursor:pointer;margin-top:12px}',
  'button:disabled{background:#999}',
  '#msg{margin-top:12px;white-space:pre-wrap}',
  '.err{color:#c00000}.ok{color:#00703c}',
  '</style></head><body>',
  '<h3>1. Datei wählen</h3>',
  '<input type="file" id="datei" accept=".csv,text/csv,text/plain" multiple>',
  '<h3>oder 2. Inhalt der CSV-Datei hier einfügen</h3>',
  '<textarea id="text" placeholder="ID;Datum;Kommen;Gehen;…"></textarea>',
  '<button id="los" onclick="los()">Importieren</button>',
  '<div id="msg"></div>',
  '<script>',
  'function zeige(t,k){var m=document.getElementById("msg");m.textContent=t;m.className=k||""}',
  'function fertig(r){document.getElementById("los").disabled=false;zeige(r,"ok")}',
  'function fehler(e){document.getElementById("los").disabled=false;zeige(e.message||String(e),"err")}',
  'function senden(texte){document.getElementById("los").disabled=true;zeige("Bitte warten …");',
  '  google.script.run.withSuccessHandler(fertig).withFailureHandler(fehler).csvImportieren(texte)}',
  'function los(){',
  '  var f=document.getElementById("datei").files,t=document.getElementById("text").value;',
  '  if(f.length){var texte=[],n=0;for(var i=0;i<f.length;i++){(function(i){var r=new FileReader();',
  '    r.onload=function(){texte[i]=r.result;if(++n==f.length)senden(texte)};',
  '    r.onerror=function(){zeige("Datei konnte nicht gelesen werden.","err")};r.readAsText(f[i],"utf-8")})(i)}}',
  '  else if(t.trim())senden([t]);',
  '  else zeige("Bitte eine Datei wählen oder den Inhalt einfügen.","err")}',
  '</script></body></html>'
].join('\n');

// ------------------------------------------------------------------ Import

/** Wird vom Dialog aufgerufen. texte = Inhalte einer oder mehrerer CSV-Dateien. */
function csvImportieren(texte) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tabelle = tabellenArt(ss);
  if (!tabelle) throw new Error('In dieser Tabelle wurde kein Monatsblatt („Januar 2026“ …) gefunden.');
  var cfg = ART[tabelle];
  var st = { neu: 0, geaendert: 0, blaetter: 0, fehler: [] };
  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    texte.forEach(function (text) {
      var eintraege = csvLesen(text, tabelle);
      eintraege.forEach(function (e) { eintragSchreiben(ss, cfg, tabelle, e, st); });
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  var t = st.neu + ' neue und ' + st.geaendert + ' geänderte ' + tabelle + '-Einträge übernommen.';
  if (st.blaetter) t += '\n' + st.blaetter + ' neue(s) Monatsblatt/-blätter angelegt.';
  if (st.fehler.length) t += '\n\nNicht übernommen:\n' + st.fehler.join('\n');
  return t;
}

/** „Hauptjob“ oder „Minijob“, erkannt an der Überschrift E7 eines Monatsblatts. */
function tabellenArt(ss) {
  var blaetter = ss.getSheets();
  for (var i = 0; i < blaetter.length; i++) {
    if (monatAusName(blaetter[i].getName()) && blaetter[i].getRange('B7').getValue() === 'Datum') {
      var e7 = String(blaetter[i].getRange('E7').getValue());
      if (e7 === 'Art') return 'Hauptjob';
      if (e7.indexOf('Pause') === 0) return 'Minijob';
    }
  }
  return null;
}

function csvLesen(text, tabelle) {
  text = String(text || '').replace(/^﻿/, '');
  var zeilen = text.split(/\r?\n/).filter(function (z) { return z.trim() !== ''; });
  if (!zeilen.length) return [];
  var kopf = zeilen[0].split(';').map(function (s) { return s.trim(); });
  if (kopf[0] !== 'ID' || kopf[1] !== 'Datum') {
    throw new Error('Das ist keine Stempelzeit-Exportdatei (erste Zeile muss mit „ID;Datum;Kommen;Gehen“ beginnen).');
  }
  var csvArt = kopf[4] === 'Art' ? 'Hauptjob' : kopf[4] === 'Pausenabzug' ? 'Minijob' : null;
  if (csvArt && csvArt !== tabelle) {
    throw new Error('Diese Datei ist ein ' + csvArt + '-Export, die Tabelle ist aber die ' + tabelle +
                    '-Tabelle. Bitte die ' + csvArt + '-Datei in der ' + csvArt + '-Tabelle importieren.');
  }
  var liste = [];
  for (var i = 1; i < zeilen.length; i++) {
    var t = zeilen[i].split(';').map(function (s) { return s.trim(); });
    var dm = /^(\d{2})\.(\d{2})\.(\d{4})$/.exec(t[1] || '');
    if (!t[0] || !dm) continue;
    var e = { id: t[0], j: +dm[3], m: +dm[2], t: +dm[1], kommen: uhrzeit(t[2]), gehen: uhrzeit(t[3]) };
    if (tabelle === 'Hauptjob') {
      var a = String(t[4] || '').toLowerCase();
      e.frei = a === 'urlaub' ? 'Urlaub' : a === 'krank' ? 'Krank' : '';
      if (e.frei || e.kommen === null || e.gehen === null) { e.kommen = null; e.gehen = null; }
    } else {
      if (e.kommen === null || e.gehen === null) continue;
      var p = parseInt(t[4], 10);
      e.pause = p > 0 ? p : null;
    }
    liste.push(e);
  }
  return liste;
}

function uhrzeit(s) {
  var m = /^(\d{1,2}):(\d{2})/.exec(s || '');
  return m ? (+m[1] * 60 + +m[2]) / 1440 : null;
}

// Tageszahl wie in Excel/Sheets (1 = 31.12.1899), unabhängig von Zeitzonen
function seriell(j, m, t) {
  return Math.round((Date.UTC(j, m - 1, t) - Date.UTC(1899, 11, 30)) / 86400000);
}

function datumSeriell(wert, tz) {
  if (wert instanceof Date) {
    var s = Utilities.formatDate(wert, tz, 'yyyy-MM-dd').split('-');
    return seriell(+s[0], +s[1], +s[2]);
  }
  if (typeof wert === 'number') return Math.floor(wert);
  return null;
}

// Uhrzeit aus der Anzeige „hh:mm“ (vermeidet Zeitzonen-Fallen bei Uhrzeiten)
function zeitAusAnzeige(s) {
  return uhrzeit(String(s || '').trim());
}

function gleich(a, b) {
  if (a === null || b === null) return a === b;
  return Math.abs(a - b) < 0.0001;
}

function eintragSchreiben(ss, cfg, tabelle, e, st) {
  var ws = monatsblattHolen(ss, cfg, tabelle, e, st);
  if (!ws) return;
  var tz = ss.getSpreadsheetTimeZone();
  var n = LETZTE_ZEILE - ERSTE_ZEILE + 1;
  var werte = ws.getRange(ERSTE_ZEILE, 2, n, cfg.idSpalte - 1).getValues();          // B … ID-Spalte
  var anzeige = ws.getRange(ERSTE_ZEILE, 3, n, 2).getDisplayValues();               // C, D
  var tag = seriell(e.j, e.m, e.t);
  var art = e.frei || '';
  if (art === 'Krank') krankVorbereiten(ws);
  var idIdx = cfg.idSpalte - 2;
  var ziel = -1, i;

  // 1. Schon über die App-ID vorhanden?
  for (i = 0; i < n; i++) if (String(werte[i][idIdx]).trim() === e.id) { ziel = i; break; }

  // 2. Von Hand eingetragen (ohne ID): gleicher Tag und gleiche Kommen-Zeit bzw. gleicher Urlaubs-/Krankheitstag
  if (ziel < 0) {
    for (i = 0; i < n; i++) {
      if (String(werte[i][idIdx]).trim() !== '' || datumSeriell(werte[i][0], tz) !== tag) continue;
      var k = zeitAusAnzeige(anzeige[i][0]);
      if (tabelle === 'Hauptjob' && e.frei) {
        if (werte[i][3] === e.frei) { ziel = i; break; }
      } else if ((tabelle === 'Minijob' || (werte[i][3] !== 'Urlaub' && werte[i][3] !== 'Krank')) && k !== null && gleich(k, e.kommen)) {
        ziel = i; break;
      }
    }
  }

  if (ziel >= 0) {
    var w = werte[ziel];
    var unveraendert = datumSeriell(w[0], tz) === tag && String(w[idIdx]).trim() === e.id &&
      gleich(zeitAusAnzeige(anzeige[ziel][0]), e.kommen) && gleich(zeitAusAnzeige(anzeige[ziel][1]), e.gehen) &&
      (tabelle === 'Hauptjob' ? String(w[3]) === art : gleich(Number(w[3]) || null, e.pause));
    if (unveraendert) return;
    st.geaendert++;
  } else {
    // 3. erste freie Zeile
    for (i = 0; i < n; i++) if (String(werte[i][0]) === '') { ziel = i; break; }
    if (ziel < 0) {
      st.fehler.push('- ' + pad(e.t) + '.' + pad(e.m) + '.' + e.j + ': Blatt „' + ws.getName() + '“ ist voll');
      return;
    }
    st.neu++;
  }

  var r = ERSTE_ZEILE + ziel;
  var spalteE = tabelle === 'Hauptjob' ? art : (e.pause === null ? '' : e.pause);
  ws.getRange(r, 2, 1, 4).setValues([[tag, e.kommen === null ? '' : e.kommen, e.gehen === null ? '' : e.gehen, spalteE]]);
  ws.getRange(r, 2).setNumberFormat('ddd, dd.mm.yyyy');
  ws.getRange(r, 3, 1, 2).setNumberFormat('hh:mm');
  ws.getRange(r, cfg.idSpalte).setNumberFormat('@').setValue(e.id);
}

/**
 * Rüstet ein Hauptjob-Monatsblatt aus einer älteren Vorlage für Krankheitstage nach:
 * Vertragsstunden × Stundenlohn ohne Zuschlag, Sollstunden ohne Krankheitstage.
 */
function krankVorbereiten(ws) {
  if (ws.getRange('I5').getValue() === 'Krankheitstage') return;
  ws.getRange('G5:G6').copyTo(ws.getRange('I5:I6'), { formatOnly: true });
  ws.getRange('I5').setValue('Krankheitstage');
  ws.getRange('I6').setFormula('=COUNTIF(E8:E47,"Krank")');
  ws.getRange('D6').setFormula('=(F6-G6-I6)*E4');
  var j = ws.getRange('J8:J47');
  j.setFormulas(j.getFormulas().map(function (z, i) {
    var r = ERSTE_ZEILE + i;
    return ['=IF(AND(B' + r + '<>"",E' + r + '="Krank"),$E$4*$C$4,' + z[0].slice(1) + ')'];
  }));
  ws.getRange('E8:E47').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Arbeit', 'Urlaub', 'Krank'], true).setAllowInvalid(false).build());
  var regeln = ws.getConditionalFormatRules();
  regeln.unshift(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$E8="Krank"')
    .setBackground('#FFE4CC').setFontColor('#9A3412').setRanges([ws.getRange('B8:K47')]).build());
  ws.setConditionalFormatRules(regeln);
}

function pad(x) { return (x < 10 ? '0' : '') + x; }

// ------------------------------------------------------------------ Monatsblätter

function blattName(j, m) { return MONATE[m - 1] + ' ' + j; }

/** {j, m} aus „März 2027“, sonst null */
function monatAusName(name) {
  var t = /^(\S+) (\d{4})$/.exec(name);
  if (!t) return null;
  var m = MONATE.indexOf(t[1]);
  return m < 0 ? null : { j: +t[2], m: m + 1 };
}

function monatsblattHolen(ss, cfg, tabelle, e, st) {
  var ws = ss.getSheetByName(blattName(e.j, e.m));
  if (ws) return ws;

  var letztes = null, lm = null;
  ss.getSheets().forEach(function (s) {
    var m = monatAusName(s.getName());
    if (m && s.getRange('B7').getValue() === 'Datum' && (!lm || m.j * 12 + m.m > lm.j * 12 + lm.m)) {
      letztes = s; lm = m;
    }
  });
  var datum = pad(e.t) + '.' + pad(e.m) + '.' + e.j;
  if (!letztes) { st.fehler.push('- ' + datum + ': kein Monatsblatt als Vorlage gefunden'); return null; }
  if (e.j * 12 + e.m < lm.j * 12 + lm.m) {
    st.fehler.push('- ' + datum + ': Blatt „' + blattName(e.j, e.m) + '“ fehlt'); return null;
  }
  while (lm.j * 12 + lm.m < e.j * 12 + e.m) {
    var nm = lm.m === 12 ? { j: lm.j + 1, m: 1 } : { j: lm.j, m: lm.m + 1 };
    letztes = neuesMonatsblatt(ss, cfg, tabelle, letztes, nm);
    lm = nm;
    st.blaetter++;
  }
  return letztes;
}

function neuesMonatsblatt(ss, cfg, tabelle, vorlage, nm) {
  var name = blattName(nm.j, nm.m);
  var vn = vorlage.getName();
  var ws = ss.insertSheet(name, vorlage.getIndex(), { template: vorlage });
  ws.getRange('B4').setValue(seriell(nm.j, nm.m, 1)).setNumberFormat('mmmm yyyy');

  // Eingaben leeren
  cfg.leeren.forEach(function (a) { ws.getRange(a).clearContent(); });

  // Einstellungen vom Vormonat übernehmen (grün)
  cfg.uebernehmen.forEach(function (a) {
    ws.getRange(a).setFormula("='" + vn + "'!" + a).setFontColor('#008000').setBackground(null);
  });
  if (tabelle === 'Minijob') {
    ws.getRange('F4').setFormula("=MAX(0,'" + vn + "'!H6)");
    ws.getRange('D6').setFormula('=E4');
    ws.getRange('H4').setFormula('=IF(F4<=0,D6*C4,IF(G4>=D4,D4,C6*C4+F4))');
  }

  // Zeile in der Übersicht anhängen
  var u = ss.getSheetByName(UEBERSICHT);
  if (u) {
    var r = Math.max(u.getLastRow() + 1, cfg.uebErste);
    var breite = cfg.uebSpalten.length + 2;
    if (r > cfg.uebErste) u.getRange(r - 1, 2, 1, breite).copyTo(u.getRange(r, 2, 1, breite));
    u.getRange(r, 2).setValue(name);
    u.getRange(r, 3).setFormula("=YEAR('" + name + "'!B4)");
    cfg.uebSpalten.forEach(function (p) {
      u.getRange(p[0] + r).setFormula("='" + name + "'!" + p[1]);
    });
  }
  return ws;
}
