/**
 * Wochenrapport – Backend (Google Apps Script)
 * ------------------------------------------------------------------
 * Serviert das Web-Formular, sammelt alle Rapporte zentral in diesem
 * Google Sheet und erzeugt den CSV-Export im Messerli-Importformat
 * (Muster_Arbeitszeitimport-Vorlage.csv, Ticket BUS-SUP-27446):
 *
 *   Datum;Projektnummer;Mitarbeiter Nummer;Mitarbeiter;Bemerkung;Kostenart-Nummer;Dauer
 *   16.01.2026;26-26581.001;303;Markus Müller;;102;08:00
 *
 * Reiter:
 *   - "Rapporte"    : alle Eingaben (zentrale Ablage)
 *   - "Projekte"    : Spalte A Projektnummer (exakt wie in MesserliPROJEKT!), Spalte B Bezeichnung
 *   - "Mitarbeiter" : Spalte A Mitarbeiter-Nummer (exakt!), Spalte B Name
 *   - "Kostenarten" : Spalte A Typ (Arbeit / Absenzgründe), Spalte B Kostenart-Nummer (exakt!)
 *   - "Anträge"     : Ferienanträge und Absenzmeldungen mit Status (offen/bewilligt/abgelehnt/zurückgezogen)
 */

var SHEET_RAPPORTE    = 'Rapporte';
var SHEET_PROJEKTE    = 'Projekte';
var SHEET_MITARBEITER = 'Mitarbeiter';
var SHEET_KOSTEN     = 'Kostenarten';
var SHEET_ENTWURF    = 'Entwürfe';      // Zwischenstände der App (pro Mitarbeiter und Woche), ausgeblendet
var SHEET_ANTRAG     = 'Anträge';
var SHEET_SALDEN     = 'Salden';       // wöchentlich aus der Jahresstundenkontrolle (Messerli) eingefügt
var SOLL_STUNDEN      = 40;
// Spalten im Reiter "Rapporte" (0-basiert). J = Exportiert am, K = Status ("ersetzt …" = alte Version einer Woche).
var R = { TS: 0, NR: 1, MA: 2, WOCHE: 3, RAPNR: 4, DATUM: 5, AUFTRAG: 6, STD: 7, PDF: 8, EXPORT: 9, STATUS: 10 };

/**
 * Empfänger, der JEDEN abgesendeten Wochenrapport als PDF-Anhang erhält
 * (z. B. Büro/Administration). Leer lassen = kein automatischer Versand.
 */
var RAPPORT_EMPFAENGER = 'elektroscherzingerag@gmail.com';

/**
 * Absenzarten mit Kostenart-Nummern aus MesserliPROJEKT (Stand 08/2026).
 * Wird beim Einrichten in den Reiter "Kostenarten" geschrieben und kann
 * dort jederzeit angepasst werden – das Sheet ist die führende Quelle.
 */
var ABSENZEN = [
  { nr: '001', label: 'Unfall' },
  { nr: '002', label: 'Unfall 20% Abzug' },
  { nr: '003', label: 'Krank 20% Abzug' },
  { nr: '004', label: 'Krank' },
  { nr: '005', label: 'Militär / Zivilschutz' },
  { nr: '006', label: 'Militär / Zivilschutz 50% Abzug' },
  { nr: '007', label: 'Ferien Bezug' },
  { nr: '008', label: 'Ferien Gutschrift' },
  { nr: '009', label: 'Schule' },
  { nr: '010', label: 'Weiterbildung' },
  { nr: '011', label: 'Heirat' },
  { nr: '012', label: 'Geburt' },
  { nr: '013', label: 'Todesfall' },
  { nr: '014', label: 'Öffentliches Amt' },
  { nr: '015', label: 'Bezahlte Absenzen' },
  { nr: '016', label: 'Unbezahlte Absenzen' },
  { nr: '017', label: 'Diverse Absenzen' },
  // Später ergänzt: wird auch in einen bestehenden Kostenarten-Reiter nachgetragen.
  { nr: 'K-ÜS', label: 'Kompensation Überstunden (frei)', neu: true }
];

/**
 * Test: schickt eine Probemail an RAPPORT_EMPFAENGER.
 * Im Editor ausführen – beim ersten Mal fragt Google nach der
 * E-Mail-Berechtigung ("E-Mails in deinem Namen senden") → zulassen.
 */
function testMail() {
  if (!RAPPORT_EMPFAENGER) throw new Error('RAPPORT_EMPFAENGER ist leer.');
  MailApp.sendEmail(RAPPORT_EMPFAENGER, 'Test Wochenrapport',
    'Testmail vom Wochenrapport-Script. Wenn diese Mail ankommt, funktioniert der Versand.');
}

/**
 * Test: schreibt einen Probe-Entwurf ins Blatt "Entwürfe", liest ihn zurück und löscht ihn wieder.
 * Im Editor ausführen → im Protokoll muss "Entwurf-Test OK" stehen. Beim ersten Mal Berechtigung zulassen.
 */
function testEntwurf() {
  var name = '_Test Entwurf_', week = '2026-01-05';
  saveEntwurf('0', name, week, '{"cards":[{"auftrag":"TEST","h":[1,0,0,0,0,0,0]}]}');
  var map = loadEntwuerfe(name);
  saveEntwurf('0', name, week, null);
  if (!map[week] || map[week].json.indexOf('TEST') < 0) throw new Error('Entwurf-Test FEHLGESCHLAGEN: ' + JSON.stringify(map));
  Logger.log('Entwurf-Test OK – Blatt "' + SHEET_ENTWURF + '" funktioniert.');
  return 'OK';
}

/** Menü im Sheet. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Wochenrapport')
    .addItem('Reiter einrichten', 'ensureSheets_')
    .addItem('Kontrolle aktualisieren', 'updateKontrolle')
    .addItem('Messerli-Export erstellen …', 'exportMesserli')
    .addItem('Ferienübersicht erstellen', 'erstelleFerienuebersicht')
    .addItem('Ferienplan (Zeitstrahl) erstellen', 'erstelleFerienplan')
    .addItem('Ferienplan als Excel', 'exportFerienplanExcel')
    .addSeparator()
    .addItem('Erinnerung offene Anträge einrichten (täglich)', 'setupErinnerung')
    .addItem('App-Link für Mails festlegen …', 'setAppUrl')
    .addItem('Test: Antrag-Mail an GL senden', 'testAntragMail')
    .addItem('Fremde Einträge aus Entwürfen entfernen …', 'bereinigeEntwuerfe')
    .addToUi();
}

/** Liefert das Web-Formular aus. */
function doGet() {
  ensureSheets_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Wochenrapport')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function ss_() { return SpreadsheetApp.getActive(); }

/** Legt fehlende Reiter mit Kopfzeilen an (idempotent). */
function ensureSheets_() {
  var ss = ss_();
  var rapHeader = ['Zeitstempel', 'Mitarbeiter Nr.', 'Mitarbeiter', 'Woche vom', 'Rapport Nr.', 'Datum', 'Auftrag Nr.', 'Stunden', 'Rapport-PDF (signiert)',
                   'Exportiert am', 'Status'];
  var rap = ss.getSheetByName(SHEET_RAPPORTE);
  if (!rap) rap = ss.insertSheet(SHEET_RAPPORTE);
  rap.getRange(1, 1, 1, rapHeader.length).setValues([rapHeader]).setFontWeight('bold');
  if (!ss.getSheetByName(SHEET_PROJEKTE)) {
    ss.insertSheet(SHEET_PROJEKTE).appendRow(['Projektnummer (exakt wie Messerli)', 'Bezeichnung']);
  }
  var mitHeader = ['Mitarbeiter Nr. (exakt wie Messerli)', 'Name', 'E-Mail (optional, für PDF-Zustellung)',
                   'Kostenart Arbeit (je nach Funktion: Service/Installateur/Monteur/Lehrling …)',
                   'PIN (optional, z. B. 4-stellig – schützt vor Erfassung unter fremdem Namen)',
                   'Rolle (GL = darf Anträge bewilligen, braucht PIN; Salden = erhält Detail-Anfragen zu Salden; App = erhält Problem-Meldungen; mehrere mit Komma)',
                   'Soll pro Arbeitstag (h, leer = 8; z. B. 7.2 oder 6.4 bei Teilzeit)',
                   'Arbeitstage (leer = Mo–Fr; z. B. Mo–Do oder Di, Mi, Fr)',
                   'Keine Zeiterfassung (x = nicht im Reiter Kontrolle)',
                   'Ferientage pro Jahr (leer = 27 nach GAV; z. B. 30 ab 50 Jahren)'];
  var mit = ss.getSheetByName(SHEET_MITARBEITER);
  if (!mit) mit = ss.insertSheet(SHEET_MITARBEITER);
  mit.getRange(1, 1, 1, mitHeader.length).setValues([mitHeader]).setFontWeight('bold');
  saldenSheet_();
  if (!ss.getSheetByName(SHEET_KOSTEN)) {
    var ks = ss.insertSheet(SHEET_KOSTEN);
    ks.appendRow(['Typ', 'Kostenart-Nummer (exakt wie Messerli)']);
    ks.appendRow(['Arbeit', '']);          // produktive Projektstunden – Nummer noch eintragen!
    ABSENZEN.forEach(function (a) { ks.appendRow([a.label, a.nr]); });
  } else {
    nachtragKostenarten_(ss.getSheetByName(SHEET_KOSTEN));
  }
}

/** Trägt neu dazugekommene Absenzarten nach, falls Typ und Nummer noch fehlen. */
function nachtragKostenarten_(ks) {
  var v = ks.getDataRange().getValues();
  var typen = {}, nummern = {};
  for (var i = 1; i < v.length; i++) {
    typen[trim_(v[i][0]).toLowerCase()] = true;
    nummern[trim_(v[i][1]).toLowerCase()] = true;
  }
  ABSENZEN.forEach(function (a) {
    if (a.neu && !typen[a.label.toLowerCase()] && !nummern[a.nr.toLowerCase()]) ks.appendRow([a.label, a.nr]);
  });
}

/** Stammdaten fürs Formular: Namen (mit Nr.), Projekte, Sollzeit. */
function getStammdaten() {
  ensureSheets_();
  var ss = ss_();

  var projects = [];
  var proj = ss.getSheetByName(SHEET_PROJEKTE).getDataRange().getValues();
  for (var i = 1; i < proj.length; i++) {
    var nr = trim_(proj[i][0]);
    if (nr) projects.push({ nr: nr, label: trim_(proj[i][1]) });
  }

  // pin: nur JA/NEIN – der PIN selbst verlässt den Server nie.
  var names = [];
  var mit = ss.getSheetByName(SHEET_MITARBEITER).getDataRange().getValues();
  for (var j = 1; j < mit.length; j++) {
    var mnr = trim_(mit[j][0]), name = trim_(mit[j][1]);
    if (name) names.push({ nr: mnr, name: name, pin: !!trim_(mit[j][4]) });
    // Rolle wird bewusst nicht mitgeschickt – GL-Rechte prüft der Server erst nach dem PIN.
  }

  // Absenzarten aus dem Kostenarten-Reiter (ohne "Arbeit") – so zeigt das
  // Formular exakt die Liste, die auch der Export verwendet.
  var absenzen = [];
  var kost = ss.getSheetByName(SHEET_KOSTEN).getDataRange().getValues();
  for (var k = 1; k < kost.length; k++) {
    var typ = trim_(kost[k][0]);
    if (typ && typ.toLowerCase() !== 'arbeit') absenzen.push(typ);
  }

  return { projects: projects, names: names, absenzen: absenzen, soll: SOLL_STUNDEN };
}

/**
 * Speichert einen Wochenrapport zentral. payload = {
 *   ma, maNr, von, rapnr, entries: [ { datum, auftrag, stunden }, ... ]
 * }
 */
/**
 * Prüft den PIN eines Mitarbeiters (Spalte E). Ohne hinterlegten PIN immer ok.
 * Nach 5 Fehlversuchen ist der Name für 15 Minuten gesperrt.
 * gl = true nur, wenn Rolle "GL" und ein PIN hinterlegt und korrekt ist.
 */
function checkPin(name, pin) {
  var key = 'pinfail_' + String(name || '').trim().toLowerCase();
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get(key) || 0);
  if (fails >= 5) return { ok: false, locked: true };
  var rec = readMitarbeiter_()[String(name || '').trim().toLowerCase()] || {};
  var ok = !rec.pin || rec.pin === String(pin || '').trim();
  if (!ok) cache.put(key, String(fails + 1), 15 * 60);
  var gl = ok && !!rec.pin && hatRolle_(rec, 'gl');
  return { ok: ok, gl: gl, dispo: gl && darfDispo_(rec) };
}
function hatRolle_(rec, rolle) {
  return new RegExp('(^|[\\s,;])' + rolle + '($|[\\s,;])', 'i').test((rec && rec.rolle) || '');
}
/**
 * Dispo abhaken darf nur, wer im Reiter Mitarbeiter (Spalte Rolle) zusätzlich "Dispo" hat, z. B. "GL, Dispo".
 * Hat niemand diese Rolle, dürfen es wie bisher alle GL.
 */
function darfDispo_(rec) {
  if (hatRolle_(rec, 'dispo')) return true;
  var mit = readMitarbeiter_();
  return !Object.keys(mit).some(function (k) { return hatRolle_(mit[k], 'dispo'); });
}
function requirePin_(name, pin) {
  var r = checkPin(name, pin);
  if (r.locked) throw new Error('Zu viele falsche PIN-Eingaben – bitte 15 Minuten warten.');
  if (!r.ok) throw new Error('Falscher PIN.');
  return r;
}

function submitRapport(payload) {
  if (!payload || !payload.ma) throw new Error('Bitte zuerst den Namen wählen.');
  requirePin_(payload.ma, payload.pin);
  var entries = (payload.entries || []).filter(function (e) {
    return e && e.auftrag && Number(e.stunden) > 0;
  });
  if (!entries.length) throw new Error('Keine Stunden erfasst.');

  // GAV-konformes, unterschriebenes Wochenrapport-PDF erzeugen und in Drive archivieren.
  var pdfUrl = '', pdfFile = null;
  try {
    pdfFile = createRapportPdf_(payload, entries);
    // Mitarbeiter darf sein eigenes PDF über den Link ansehen (Link ist nicht erratbar).
    pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    pdfUrl = pdfFile.getUrl();
  } catch (err) {
    pdfUrl = 'PDF-Fehler: ' + err;
  }

  // E-Mail-Zustellung des PDFs:
  //  1. an die Administration (RAPPORT_EMPFAENGER), wenn konfiguriert
  //  2. an den Mitarbeiter, wenn im Reiter "Mitarbeiter" (Spalte C) eine Adresse steht
  var mailInfo = '';
  if (pdfFile) {
    var subject = pdfFile.getName().replace('.pdf', '').replace(/_/g, ' ');
    if (RAPPORT_EMPFAENGER) {
      try {
        MailApp.sendEmail({
          to: RAPPORT_EMPFAENGER,
          subject: subject,
          body: 'Neuer Wochenrapport eingegangen von ' + payload.ma +
                (payload.maNr ? ' (Nr. ' + payload.maNr + ')' : '') + '.\n\n' +
                'PDF im Anhang und im Drive-Ordner "Wochenrapport PDFs".\n' +
                'Diese Nachricht wurde automatisch erstellt.',
          attachments: [pdfFile.getBlob()]
        });
      } catch (err) {}
    }
    try {
      var email = emailForName_(payload.ma);
      if (email) {
        MailApp.sendEmail({
          to: email,
          subject: subject,
          body: 'Hallo ' + payload.ma + '\n\nIm Anhang dein unterschriebener Wochenrapport.\n\n' +
                'Diese Nachricht wurde automatisch erstellt.',
          attachments: [pdfFile.getBlob()]
        });
        mailInfo = email;
      }
    } catch (err) { mailInfo = ''; }
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    ensureSheets_();
    var sheet = ss_().getSheetByName(SHEET_RAPPORTE);
    var now = new Date();
    var alt = ersetzeAlteAbgabe_(sheet, payload, now, entries);   // gleiche Woche schon abgegeben? -> letzte Abgabe gilt (ausser reiner Nachtrag anderer Tage)
    var rows = entries.map(function (e) {
      return [now, String(payload.maNr || ''), String(payload.ma), String(payload.von || ''),
              String(payload.rapnr || ''), String(e.datum || ''), String(e.auftrag), Number(e.stunden),
              pdfUrl, '', ''];
    });
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    deleteEntwurf_(payload.ma, payload.von);   // Zwischenstand ist mit der Abgabe erledigt
    return { ok: true, count: rows.length, ersetzt: alt.geloescht + alt.markiert, nachtrag: alt.nachtrag,
             pdfUrl: (pdfFile ? pdfUrl : ''), mailedTo: mailInfo };
  } finally {
    lock.releaseLock();
  }
}

/** Montag (ISO) der Woche eines Datums/Werts, '' wenn unlesbar. */
function wochenKey_(v) { var d = parseAnyDate_(v); return d ? isoDate_(mondayOf_(d)) : ''; }

/**
 * "Letzte Abgabe gilt": Hat die Person dieselbe Woche schon abgeschickt, wird die alte Version ersetzt.
 * Noch nicht exportierte Zeilen werden gelöscht. Bereits exportierte Zeilen bleiben stehen und bekommen in
 * Spalte K "ersetzt …" – der nächste Export bucht dann nur die Differenz und meldet, was in Messerli zu löschen ist.
 * Ab 5.10: Ersetzt wird nur, wenn die neue Abgabe mindestens einen Tag der alten enthält. Enthält sie nur
 * andere Tage (z. B. Samstag nachgereicht), ist sie ein Nachtrag und die alte Abgabe bleibt stehen.
 */
function tagKey_(v) { var d = parseAnyDate_(v); return d ? isoDate_(d) : ''; }

function ersetzeAlteAbgabe_(sheet, payload, now, entries) {
  var res = { geloescht: 0, markiert: 0, nachtrag: false }, last = sheet.getLastRow();
  if (last < 2) return res;
  var week = wochenKey_(payload.von), nr = trim_(payload.maNr), name = trim_(payload.ma).toLowerCase();
  if (!week) return res;
  var neueTage = {};
  (entries || payload.entries || []).forEach(function (e) { var k = tagKey_(e && e.datum); if (k) neueTage[k] = 1; });
  var v = sheet.getRange(2, 1, last - 1, R.STATUS + 1).getValues(), del = [], mark = [], ueberlappt = false;
  for (var i = 0; i < v.length; i++) {
    var row = v[i];
    if (trim_(row[R.STATUS])) continue;
    var gleich = (nr && trim_(row[R.NR]) === nr) || trim_(row[R.MA]).toLowerCase() === name;
    if (!gleich) continue;
    if ((wochenKey_(row[R.WOCHE]) || wochenKey_(row[R.DATUM])) !== week) continue;
    var tk = tagKey_(row[R.DATUM]);
    if (!tk || neueTage[tk]) ueberlappt = true;
    if (trim_(row[R.EXPORT])) mark.push(i + 2); else del.push(i + 2);
  }
  // Keine gemeinsamen Tage -> Nachtrag (z. B. Samstag nachgereicht): alte Abgabe bleibt unverändert.
  if ((del.length || mark.length) && !ueberlappt) { res.nachtrag = true; return res; }
  var txt = 'ersetzt ' + fmtChDate_(now) + ' (war exportiert)';
  mark.forEach(function (r) { sheet.getRange(r, R.STATUS + 1).setValue(txt); });
  for (var k = del.length - 1; k >= 0; k--) sheet.deleteRow(del[k]);
  res.geloescht = del.length; res.markiert = mark.length;
  return res;
}

/* ------------------------------------------------------------------
 * Entwürfe: Zwischenstand einer angefangenen Woche wird zentral gesichert.
 * Grund: Der Browser-Speicher der App ist im eingebetteten Google-Fenster
 * nicht zuverlässig (wechselnde Ursprünge, blockierte Cookies) – nach dem
 * Schliessen der App war ein angefangener Rapport weg.
 * ------------------------------------------------------------------ */
function entwurfSheet_() {
  var ss = ss_(), sh = ss.getSheetByName(SHEET_ENTWURF);
  if (!sh) {
    sh = ss.insertSheet(SHEET_ENTWURF);
    sh.appendRow(['Mitarbeiter Nr.', 'Mitarbeiter', 'Woche vom (ISO)', 'Entwurf (JSON)', 'Zuletzt gespeichert']);
    sh.getRange(1, 1, 1, 5).setFontWeight('bold');
    try { sh.hideSheet(); } catch (e) {}
  }
  return sh;
}
/** Wochenwert aus dem Blatt immer als "YYYY-MM-DD" (Sheets wandelt solche Texte gern in ein Datum um). */
function entwurfWeek_(w) {
  if (w instanceof Date) return Utilities.formatDate(w, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(w || '').trim();
}
function entwurfKey_(name, week) {
  return String(name || '').trim().toLowerCase() + '|' + entwurfWeek_(week);
}
/** Entwurf speichern (json leer/null = Entwurf löschen). Wird von der App mit Verzögerung aufgerufen. */
function saveEntwurf(nr, name, week, json) {
  if (!name || !week) return { ok: false };
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = entwurfSheet_(), v = sh.getDataRange().getValues(), key = entwurfKey_(name, week), row = -1;
    for (var i = 1; i < v.length; i++) if (entwurfKey_(v[i][1], v[i][2]) === key) { row = i + 1; break; }
    if (!json) { if (row > 0) sh.deleteRow(row); return { ok: true, deleted: true }; }
    if (row < 0) row = sh.getLastRow() + 1;
    // Spalten 1-4 als Text erzwingen, sonst macht Sheets aus "2026-09-14" ein Datum und aus der Nr. eine Zahl
    sh.getRange(row, 1, 1, 4).setNumberFormat('@');
    sh.getRange(row, 1, 1, 5).setValues([[String(nr || ''), String(name), String(week), String(json), new Date()]]);
    return { ok: true, row: row };
  } finally { lock.releaseLock(); }
}
/** Alle Entwürfe eines Mitarbeiters: { "YYYY-MM-DD": { json, saved } }. */
function loadEntwuerfe(name) {
  var out = {}, key = String(name || '').trim().toLowerCase();
  if (!key) return out;
  var v = entwurfSheet_().getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][1] || '').trim().toLowerCase() !== key) continue;
    var week = entwurfWeek_(v[i][2]), saved = v[i][4];
    out[week] = { json: String(v[i][3] || ''), saved: (saved instanceof Date) ? saved.toISOString() : String(saved || '') };
  }
  return out;
}
function deleteEntwurf_(name, week) { try { saveEntwurf('', name, week, null); } catch (e) {} }

/** E-Mail-Adresse eines Mitarbeiters aus dem Stammdaten-Reiter (Spalte C). */
function emailForName_(name) {
  var v = ss_().getSheetByName(SHEET_MITARBEITER).getDataRange().getValues();
  var key = String(name || '').trim().toLowerCase();
  for (var i = 1; i < v.length; i++) {
    if (trim_(v[i][1]).toLowerCase() === key) {
      var mail = trim_(v[i][2]);
      return /@/.test(mail) ? mail : '';
    }
  }
  return '';
}

/**
 * Baut das Wochenrapport-PDF (analog Papierformular EIT.swiss):
 * Stundentabelle pro Auftrag, Protokoll Arbeitszeiten (Beginn/Pausen/Ende, GAV
 * Art. 20/28 bzw. ArG) und die Unterschrift des Mitarbeiters. Ablage im
 * Drive-Ordner "Wochenrapport PDFs", Rückgabe: das Drive-File.
 */
function createRapportPdf_(payload, entries) {
  var monday = parseAnyDate_(payload.von) || mondayOf_(new Date());
  monday = mondayOf_(monday);
  var days = [], DW = ['Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa', 'So'];
  for (var i = 0; i < 7; i++) {
    var d = new Date(monday); d.setDate(d.getDate() + i); days.push(d);
  }
  var kw = isoWeek_(monday);

  // Stunden je Auftrag x Tag gruppieren
  var byAuftrag = {}, order = [], colTot = [0, 0, 0, 0, 0, 0, 0], tot = 0;
  entries.forEach(function (e) {
    var idx = -1;
    for (var i = 0; i < 7; i++) { if (fmtChDate_(days[i]) === String(e.datum)) { idx = i; break; } }
    if (idx < 0) return;
    var key = String(e.auftrag);
    if (!byAuftrag[key]) { byAuftrag[key] = [0, 0, 0, 0, 0, 0, 0]; order.push(key); }
    byAuftrag[key][idx] += Number(e.stunden);
    colTot[idx] += Number(e.stunden); tot += Number(e.stunden);
  });

  function td(v, style) { return '<td style="border:1px solid #999;padding:4px 6px;' + (style || '') + '">' + v + '</td>'; }
  function num(v) { return v ? String(Math.round(v * 100) / 100).replace('.', ',') : ''; }

  var h = '<html><head><meta charset="utf-8"></head><body style="font-family:Helvetica,Arial,sans-serif;font-size:11px;color:#000">' +
    '<h1 style="font-size:20px;border-bottom:3px solid #2E5E8C;padding-bottom:6px;margin-bottom:4px">Wochenrapport</h1>' +
    '<table style="width:100%;border-collapse:collapse;margin-bottom:10px"><tr>' +
    '<td style="padding:2px 0"><b>Mitarbeiter:</b> ' + esc_(payload.ma) + (payload.maNr ? ' (Nr. ' + esc_(payload.maNr) + ')' : '') + '</td>' +
    '<td style="padding:2px 0"><b>Woche:</b> ' + fmtChDate_(days[0]) + ' – ' + fmtChDate_(days[6]) + '</td>' +
    '<td style="padding:2px 0"><b>KW:</b> ' + kw + '</td></tr></table>' +
    '<table style="width:100%;border-collapse:collapse"><tr style="background:#EDF3F8">' +
    td('<b>Auftrag Nr. / Absenz</b>');
  days.forEach(function (d, i) { h += td('<b>' + DW[i] + '</b><br>' + ('0' + d.getDate()).slice(-2) + '.' + ('0' + (d.getMonth() + 1)).slice(-2) + '.', 'text-align:center'); });
  h += td('<b>Total</b>', 'text-align:right') + '</tr>';
  order.forEach(function (key) {
    var row = byAuftrag[key], rt = 0;
    h += '<tr>' + td(esc_(key));
    row.forEach(function (v) { rt += v; h += td(num(v), 'text-align:center'); });
    h += td('<b>' + num(rt) + '</b>', 'text-align:right') + '</tr>';
  });
  h += '<tr style="background:#EDF3F8">' + td('<b>Total Stunden</b>');
  colTot.forEach(function (v) { h += td('<b>' + num(v) + '</b>', 'text-align:center'); });
  h += td('<b>' + num(tot) + '</b>', 'text-align:right') + '</tr></table>' +
    '<h2 style="font-size:14px;margin:16px 0 6px">Protokoll Arbeitszeiten</h2>' +
    '<table style="width:80%;border-collapse:collapse"><tr style="background:#EDF3F8">' +
    td('<b>Tag</b>') + td('<b>Beginn</b>', 'text-align:center') +
    td('<b>Pausen</b>', 'text-align:center') +
    td('<b>Ende</b>', 'text-align:center') + td('<b>Stunden</b>', 'text-align:right') + '</tr>';
  (payload.protokoll || []).forEach(function (p) {
    // Alle Pausen (1–3) in einer Spalte; abwärtskompatibel zu pauseVon/pauseBis.
    var pausen = [p.pause1 || ((p.pauseVon && p.pauseBis) ? (p.pauseVon + ' – ' + p.pauseBis) : ''),
                  p.pause2 || '', p.pause3 || ''].filter(function (x) { return x; }).join(', ');
    h += '<tr>' + td(esc_(p.tag) + ' ' + esc_(p.datum)) + td(esc_(p.start), 'text-align:center') +
         td(pausen ? esc_(pausen) : '–', 'text-align:center') +
         td(esc_(p.ende), 'text-align:center') + td(num(p.stunden), 'text-align:right') + '</tr>';
  });
  h += '</table>';

  var m = /^data:image\/(png|jpeg);base64,(.+)$/.exec(String(payload.unterschrift || ''));
  h += '<table style="width:100%;margin-top:26px"><tr>' +
    '<td style="width:50%;vertical-align:bottom;padding:2px 0">Erfasst am: ' + fmtChDate_(new Date()) + '</td>' +
    '<td style="width:50%;vertical-align:bottom">' +
    (m ? '<img src="' + payload.unterschrift + '" style="height:60px"><br>' : '<br><br>') +
    '<span style="border-top:1px solid #000;display:inline-block;padding-top:3px;min-width:220px">Unterschrift Mitarbeiter</span></td></tr></table>' +
    '</body></html>';

  var name = 'Wochenrapport_' + days[0].getFullYear() + '_KW' + ('0' + kw).slice(-2) + '_' +
             String(payload.ma).replace(/[^\wÀ-ÿ]+/g, '_') + '.pdf';
  var pdf = Utilities.newBlob(h, 'text/html', 'r.html').getAs('application/pdf').setName(name);
  var folderName = 'Wochenrapport PDFs';
  var it = DriveApp.getFoldersByName(folderName);
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder(folderName);
  return folder.createFile(pdf);   // File-Objekt; URL/Blob zieht der Aufrufer
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c];
  });
}

/* ================= Kontroll-Übersicht ================= */

var SHEET_KONTROLLE = 'Kontrolle';

/**
 * Baut den Reiter "Kontrolle": Zeilen = alle Mitarbeiter, Spalten = Kalender-
 * wochen (von der ersten eingereichten Woche bis zur aktuellen). Zellwert =
 * eingereichte Stunden. Grün >= Sollzeit (bewilligte Absenzen zählen mit), Blau = ganze Woche durch
 * bewilligten Antrag gedeckt (z. B. "Ferien"), Gelb = teilweise, Rot = fehlt.
 */
function updateKontrolle() {
  ensureSheets_();
  var ss = ss_();

  var employees = [], mitMap = readMitarbeiter_();
  Object.keys(mitMap).forEach(function (k) {
    var rec = mitMap[k], p = pensum_(rec);
    if (!rec.keineZeit) employees.push({ nr: rec.nr, name: rec.name, pens: p });
  });
  if (!employees.length) {
    SpreadsheetApp.getUi().alert('Der Reiter "Mitarbeiter" ist leer – bitte zuerst die Namen eintragen.');
    return;
  }

  // Stunden pro Mitarbeiter und Woche (Montag) aufsummieren
  var data = ss.getSheetByName(SHEET_RAPPORTE).getDataRange().getValues();
  var byWeek = {};                       // nameLower -> { mondayIso -> stunden }
  var minMonday = null;
  for (var r = 1; r < data.length; r++) {
    var name = trim_(data[r][2]);
    if (trim_(data[r][R.STATUS])) continue;            // ersetzte alte Version einer Woche nicht mitzählen
    // Massgebend ist das Datum der Zeile (Spalte F). So wirkt eine Korrektur des Datums
    // sofort, auch wenn "Woche vom" (Spalte D) noch die falsch gewählte Woche enthält.
    var monday = parseAnyDate_(data[r][5]) || parseAnyDate_(data[r][3]);
    var stunden = Number(data[r][7]);
    if (!name || !monday || !(stunden > 0)) continue;
    monday = mondayOf_(monday);
    var iso = isoDate_(monday);
    var key = name.toLowerCase();
    if (!byWeek[key]) byWeek[key] = {};
    byWeek[key][iso] = (byWeek[key][iso] || 0) + stunden;
    if (!minMonday || monday < minMonday) minMonday = monday;
  }

  // Bewilligte Abwesenheiten (Ferien, Militär, Kompensation …): Stunden laut Pensum pro Woche.
  // Eine Woche ohne Rapport, die ganz durch einen bewilligten Antrag gedeckt ist, gilt nicht als "fehlt".
  var absWeek = {};                      // nameLower -> { mondayIso -> { h, kz:{} } }
  antragRows_().map(antragObj_).forEach(function (a) {
    if (a.status !== 'bewilligt' || !a.von || !a.bis) return;
    var key = a.ma.trim().toLowerCase(), p = pensum_(mitMap[key] || {}), kz = planKuerzel_(a);
    for (var x = isoToDate_(a.von), e = isoToDate_(a.bis); x && e && x <= e; x.setDate(x.getDate() + 1)) {
      var wd = x.getDay();
      if (wd < 1 || wd > 5 || p.tage.indexOf(wd) < 0) continue;
      if (feiertage_(x.getFullYear()).indexOf(isoDate_(x)) >= 0) continue;
      var mi = isoDate_(mondayOf_(x));
      if (!absWeek[key]) absWeek[key] = {};
      var o = absWeek[key][mi] || (absWeek[key][mi] = { h: 0, kz: {} });
      o.h += p.stunden * vortagFaktor_(x) * (a.halb ? 0.5 : 1); o.kz[kz] = 1;
    }
  });
  var KZ_TEXT = { F: 'Ferien', M: 'Militär', W: 'Weiterb.', S: 'Schule', KO: 'Kompens.', KR: 'Krank', A: 'Absenz' };

  var thisMonday = mondayOf_(new Date());
  if (!minMonday) minMonday = thisMonday;
  var mondays = [];
  for (var d = new Date(minMonday); d <= thisMonday; d.setDate(d.getDate() + 7)) {
    mondays.push(new Date(d));
  }

  // Tabelle aufbauen
  var header = ['Nr.', 'Mitarbeiter'];
  mondays.forEach(function (m) {
    header.push('KW ' + isoWeek_(m) + '\n' + ('0' + m.getDate()).slice(-2) + '.' + ('0' + (m.getMonth() + 1)).slice(-2) + '.');
  });
  var rows = [header], colors = [header.map(function () { return '#EDF3F8'; })];
  employees.forEach(function (e) {
    var row = [e.nr, e.name], color = ['', ''];
    var wk = byWeek[e.name.toLowerCase()] || {}, aw = absWeek[e.name.toLowerCase()] || {};
    mondays.forEach(function (m) {
      var h = wk[isoDate_(m)] || 0, ab = aw[isoDate_(m)], abH = ab ? ab.h : 0;
      var soll = wochenSoll_(e.pens, m);                // Soll laut Pensum (Spalte G/H), ohne Feiertage, Vortag 7/8
      var gedeckt = h + abH >= soll - 0.01;
      var txt = ab ? Object.keys(ab.kz).map(function (k) { return KZ_TEXT[k] || k; }).join('/') : '';
      row.push(h ? h : txt);
      // Grün = Rapport erfüllt (ggf. mit bewilligter Absenz), Blau = ganz durch bewilligten Antrag gedeckt,
      // Gelb = teilweise, Rot = fehlt
      color.push(!h && ab && gedeckt ? '#CFE2F3' : gedeckt ? '#D9EAD3' : (h > 0 || abH > 0 ? '#FFF2CC' : '#F4CCCC'));
    });
    rows.push(row); colors.push(color);
  });

  var sheet = ss.getSheetByName(SHEET_KONTROLLE) || ss.insertSheet(SHEET_KONTROLLE);
  sheet.clear();
  sheet.getRange(1, 1, rows.length, header.length).setValues(rows).setBackgrounds(colors);
  sheet.getRange(1, 1, 1, header.length).setFontWeight('bold').setWrap(true);
  sheet.setFrozenRows(1); sheet.setFrozenColumns(2);
  sheet.autoResizeColumns(1, 2);
  for (var c = 3; c <= header.length; c++) sheet.setColumnWidth(c, 62);
  ss.setActiveSheet(sheet);
}

/** ISO-Kalenderwoche (KW) einer Date. */
function isoWeek_(date) {
  var d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  var dayNum = (d.getUTCDay() + 6) % 7;
  d.setUTCDate(d.getUTCDate() - dayNum + 3);
  var firstThursday = new Date(Date.UTC(d.getUTCFullYear(), 0, 4));
  var firstDayNum = (firstThursday.getUTCDay() + 6) % 7;
  firstThursday.setUTCDate(firstThursday.getUTCDate() - firstDayNum + 3);
  return 1 + Math.round((d - firstThursday) / (7 * 24 * 3600 * 1000));
}

function mondayOf_(d) {
  var x = new Date(d); var day = (x.getDay() + 6) % 7;
  x.setDate(x.getDate() - day); x.setHours(12, 0, 0, 0); return x;
}

function isoDate_(d) {
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
}

/** Akzeptiert "2026-08-03", "03.08.2026" oder ein Date-Objekt. */
function parseAnyDate_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return v;
  var s = String(v || '').trim();
  var iso = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (iso) return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]), 12, 0, 0);
  return parseChDate_(s);
}

/* ================= Messerli-Export ================= */

/**
 * Fragt einen Datumsbereich ab, baut die CSV im Messerli-Format und
 * legt sie in Google Drive ab (Link wird angezeigt).
 */
function exportMesserli() {
  var ui = SpreadsheetApp.getUi();
  ensureSheets_();
  var sh = ss_().getSheetByName(SHEET_RAPPORTE);

  var modus = ui.alert('Messerli-Export',
    'Ja = alle noch nicht exportierten Rapporte (empfohlen, auch verspätete Wochen)\n' +
    'Nein = Datumsbereich wählen (z. B. zum nochmaligen Erstellen)', ui.ButtonSet.YES_NO_CANCEL);
  if (modus !== ui.Button.YES && modus !== ui.Button.NO) return;
  var nurNeue = modus === ui.Button.YES;
  var data = sh.getDataRange().getValues();
  var props = PropertiesService.getScriptProperties();

  if (nurNeue && !data.slice(1).some(function (r) { return trim_(r[R.EXPORT]); })) {
    // Erste Verwendung: alles, was schon in Messerli ist, als exportiert markieren.
    var stichtag = askDate_(ui, 'Erste Verwendung: Bis zu welchem Datum sind die Rapporte schon in Messerli? (TT.MM.JJJJ)\n' +
                                'Diese Zeilen werden als exportiert markiert und nicht nochmals exportiert.');
    if (stichtag === null) return;
    var col = data.map(function (r, i) {
      if (i === 0) return [r[R.EXPORT] || 'Exportiert am'];
      var d = parseAnyDate_(r[R.DATUM]);
      return [(!trim_(r[R.EXPORT]) && d && d <= stichtag) ? 'vor Version 5.9' : r[R.EXPORT]];
    });
    sh.getRange(1, R.EXPORT + 1, col.length, 1).setValues(col);
    props.setProperty('antragExportBis', isoDate_(stichtag));
    data = sh.getDataRange().getValues();
  }
  var von = null, bis = null;
  if (!nurNeue) {
    von = askDate_(ui, 'Export von (TT.MM.JJJJ)'); if (von === null) return;
    bis = askDate_(ui, 'Export bis (TT.MM.JJJJ)'); if (bis === null) return;
  }

  var kosten = readKostenarten_();
  var mit = readMitarbeiter_();
  var lines = ['Datum;Projektnummer;Mitarbeiter Nummer;Mitarbeiter;Bemerkung;Kostenart-Nummer;Dauer'];
  var warn = {}, count = 0, belegt = {}, markieren = [], minD = null, maxD = null;

  // Alte, bereits exportierte Versionen von Wochen, die neu abgegeben wurden (Status "ersetzt …").
  var alt = {}, altZeilen = {};
  function pkey(row) { return (trim_(row[R.NR]) || trim_(row[R.MA]).toLowerCase()) + '|' + (wochenKey_(row[R.WOCHE]) || wochenKey_(row[R.DATUM])); }
  function rkey(row) { var d = parseAnyDate_(row[R.DATUM]); return (d ? fmtChDate_(d) : '') + '|' + trim_(row[R.AUFTRAG]) + '|' + Number(row[R.STD]); }
  for (var j = 1; j < data.length; j++) {
    var st = trim_(data[j][R.STATUS]);
    if (/^ersetzt/i.test(st) && trim_(data[j][R.EXPORT]) && !/abgeglichen/i.test(st)) {
      var k = pkey(data[j]); (alt[k] = alt[k] || []).push(rkey(data[j])); (altZeilen[k] = altZeilen[k] || []).push(j);
    }
  }
  var abgeglichen = {};
  // Tage, die schon über einen bewilligten Antrag exportiert wurden (Woche damals noch nicht abgeschickt):
  // kommt dieselbe Absenz später mit dem Wochenrapport, wird sie nicht nochmals gebucht (sonst doppelte Ferien).
  var ueberAntrag = {}, props = PropertiesService.getScriptProperties().getProperties();
  antragRows_().forEach(function (r) {
    var s = props['antragExp_' + String(r.v[A.ID])]; if (!s) return;
    var k = String(r.v[A.MA]).trim().toLowerCase();
    s.split(',').forEach(function (ch) { ueberAntrag[k + '|' + ch] = 1; });
  });

  for (var i = 1; i < data.length; i++) {
    var maNr = trim_(data[i][R.NR]), ma = trim_(data[i][R.MA]);
    if (trim_(data[i][R.STATUS])) continue;                       // ersetzte alte Version
    // Sheets wandelt "11.08.2026" beim Schreiben oft in ein Date-Objekt um –
    // parseAnyDate_ akzeptiert beides; danach auf 12:00 normalisieren, damit
    // der Von/Bis-Vergleich (ebenfalls 12:00) den Randtag nicht ausschliesst.
    var datum = parseAnyDate_(data[i][R.DATUM]);
    if (datum) datum = new Date(datum.getFullYear(), datum.getMonth(), datum.getDate(), 12, 0, 0);
    var auftrag = trim_(data[i][R.AUFTRAG]);
    var stunden = Number(data[i][R.STD]);
    var offen = !trim_(data[i][R.EXPORT]);
    if (!datum && auftrag && stunden > 0 && (offen || !nurNeue)) {
      warn['Datum nicht lesbar in Zeile ' + (i + 1) + ' (' + ma + ': "' + data[i][R.DATUM] + '") – Zeile nicht exportiert'] = 1;
    }
    if (!datum || !auftrag || !(stunden > 0)) continue;
    belegt[ma.toLowerCase() + '|' + fmtChDate_(datum)] = 1;
    if (maNr) belegt['#' + maNr + '|' + fmtChDate_(datum)] = 1;
    if (nurNeue ? !offen : (datum < von || datum > bis)) continue;

    if (nurNeue) {
      var pk = pkey(data[i]);
      if (alt[pk]) {                                               // Korrektur einer exportierten Woche: nur Differenz buchen
        abgeglichen[pk] = 1;
        var pos = alt[pk].indexOf(rkey(data[i]));
        if (pos >= 0) { alt[pk].splice(pos, 1); markieren.push(i); continue; }
      }
    } else if (alt[pkey(data[i])]) {
      warn[ma + ', Woche ' + chFromIso_(pkey(data[i]).split('|')[1]) + ': wurde nach dem Export korrigiert – Messerli prüfen (besser Export „Ja“ verwenden)'] = 1;
    }
    if (kosten.absenz.hasOwnProperty(auftrag) && ueberAntrag[ma.toLowerCase() + '|' + fmtChDate_(datum)]) {
      if (offen) markieren.push(i);
      warn[ma + ', ' + fmtChDate_(datum) + ': ' + auftrag + ' war schon über den bewilligten Antrag exportiert – nicht nochmals gebucht'] = 1;
      continue;
    }
    if (offen) markieren.push(i);
    if (!minD || datum < minD) minD = datum;
    if (!maxD || datum > maxD) maxD = datum;

    var rec = mit[ma.toLowerCase()] || {};
    if (!maNr) maNr = rec.nr || '';
    if (!maNr) warn['Mitarbeiter-Nr. fehlt: ' + ma] = 1;

    var istAbsenz = kosten.absenz.hasOwnProperty(auftrag);
    var projektnummer = istAbsenz ? '' : auftrag;
    var bemerkung = istAbsenz ? auftrag : '';
    // Produktive Stunden: Kostenart je Mitarbeiter (Spalte D im Mitarbeiter-Reiter),
    // Fallback auf die Zeile "Arbeit" im Kostenarten-Reiter.
    var kostenart = istAbsenz ? kosten.absenz[auftrag] : (rec.kostenart || kosten.arbeit);
    if (!kostenart) warn['Kostenart fehlt für: ' + (istAbsenz ? auftrag : ('Arbeit bei ' + ma))] = 1;
    // Ferien nie mit mehr als dem Tagessoll buchen (z. B. 8 h statt 7.2 h bei 90 %), sonst zu viel Ferienabzug.
    if (istAbsenz && /^ferien(?!\s*gutschrift)/i.test(auftrag)) {
      var ferH = pensum_(rec).stunden;
      if (stunden > ferH + 0.01) {
        warn[ma + ', ' + fmtChDate_(datum) + ': Ferien ' + stunden + ' h auf Tagessoll ' + (Math.round(ferH * 100) / 100) + ' h gekürzt'] = 1;
        stunden = ferH;
      }
    }

    lines.push([fmtChDate_(datum), projektnummer, maNr, ma, bemerkung, kostenart, toHHMM_(stunden)]
      .map(csvCell_).join(';'));
    count++;
  }

  // Was in der alten (exportierten) Version stand, in der neuen aber fehlt, muss in Messerli gelöscht werden.
  var loeschen = [];
  Object.keys(abgeglichen).forEach(function (pk) {
    var name = trim_(data[altZeilen[pk][0]][R.MA]);
    alt[pk].forEach(function (r) { var x = r.split('|'); loeschen.push(name + ': ' + x[0] + ' ' + x[1] + ' ' + x[2] + ' h'); });
  });

  if (nurNeue) { von = minD; bis = maxD; }
  var ergaenzt = (von && bis) ? ergaenzeBewilligte_(von, bis, kosten, mit, belegt, lines, warn) : { zeilen: 0, liste: [], tage: [] };
  count += ergaenzt.zeilen;

  if (!count && !loeschen.length) {
    ui.alert(nurNeue ? 'Keine neuen Rapporte – alles ist bereits exportiert.' : 'Keine Buchungen im gewählten Zeitraum gefunden.');
    return;
  }

  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd.MM.yyyy HH:mm');
  var name = nurNeue
    ? 'Messerli-Import_neu_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MM-yyyy_HHmm') + '.csv'
    : 'Messerli-Import_' + fmtChDate_(von).replace(/\./g, '-') + '_bis_' + fmtChDate_(bis).replace(/\./g, '-') + '.csv';
  var file = DriveApp.createFile(name, '\ufeff' + lines.join('\r\n'), 'text/csv');

  // Exportierte Zeilen markieren (Spalte J), abgeglichene alte Versionen in Spalte K kennzeichnen.
  if (markieren.length) {
    var colJ = sh.getRange(1, R.EXPORT + 1, data.length, 1).getValues();
    markieren.forEach(function (i) { if (!trim_(colJ[i][0])) colJ[i][0] = stamp; });
    sh.getRange(1, R.EXPORT + 1, data.length, 1).setValues(colJ);
  }
  Object.keys(abgeglichen).forEach(function (pk) {
    altZeilen[pk].forEach(function (j) { sh.getRange(j + 1, R.STATUS + 1).setValue(trim_(data[j][R.STATUS]) + ' – abgeglichen ' + stamp); });
  });
  merkeAntragTage_(ergaenzt.tage);

  var msg = count + ' Buchungszeilen exportiert' + (nurNeue && minD ? ' (Daten vom ' + fmtChDate_(minD) + ' bis ' + fmtChDate_(maxD) + ')' : '') +
            '.\n\nDatei in Google Drive:\n' + file.getUrl();
  if (ergaenzt.zeilen) msg += '\n\nAus bewilligten Anträgen ergänzt (Woche nicht abgeschickt):\n- ' + ergaenzt.liste.join('\n- ');
  if (loeschen.length) msg += '\n\n✂ Korrigierte Wochen – diese Buchungen in Messerli von Hand LÖSCHEN:\n- ' + loeschen.join('\n- ');
  var warnKeys = Object.keys(warn);
  if (warnKeys.length) msg += '\n\n⚠ Bitte prüfen:\n- ' + warnKeys.join('\n- ');
  ui.alert('Messerli-Export erstellt', msg, ui.ButtonSet.OK);
}

/** Bereits exportierte Antragstage merken (Script-Properties je Antrag), damit sie nie doppelt kommen. */
function antragExportiert_(id) {
  var s = PropertiesService.getScriptProperties().getProperty('antragExp_' + id);
  return s ? s.split(',') : [];
}
function merkeAntragTage_(tage) {
  if (!tage || !tage.length) return;
  var props = PropertiesService.getScriptProperties(), proId = {};
  tage.forEach(function (t) { (proId[t.id] = proId[t.id] || []).push(t.ch); });
  Object.keys(proId).forEach(function (id) {
    props.setProperty('antragExp_' + id, antragExportiert_(id).concat(proId[id]).join(','));
  });
}

/**
 * Bewilligte Ferien/Absenzen, die nicht über einen abgeschickten Wochenrapport kommen, direkt in den Export
 * aufnehmen: nur Arbeitstage laut Pensum, ohne Feiertage, nur wo die Person an dem Tag keinen eigenen
 * Eintrag hat, und nicht, wenn der Antrag im Sheet schon als "Ausgebucht (Sekretariat)" abgehakt ist.
 */
function ergaenzeBewilligte_(von, bis, kosten, mit, belegt, lines, warn) {
  var labels = Object.keys(kosten.absenz), proPerson = {}, zeilen = 0, feiern = {}, tage = [];
  var schonBis = PropertiesService.getScriptProperties().getProperty('antragExportBis') || '';
  antragRows_().forEach(function (r) {
    var ausgebucht = r.v[A.AUSGEBUCHT];
    if (r.v[A.STATUS] !== 'bewilligt' || ausgebucht === true || /^(ja|x|true)$/i.test(String(ausgebucht).trim())) return;
    var a = antragObj_(r), key = a.ma.trim().toLowerCase(), rec = mit[key] || {};
    var maNr = rec.nr || trim_(r.v[A.NR]), pens = pensum_(rec), lb = antragLabel_(a, labels), ka = kosten.absenz[lb];
    if (!ka) { warn['Kostenart fehlt für Antrag "' + lb + '" (' + a.ma + ') – nicht ergänzt'] = 1; return; }
    var d = isoToDate_(a.von), end = isoToDate_(a.bis), schon = antragExportiert_(a.id);
    if (!d || !end) return;
    if (d < von) d = new Date(von.getFullYear(), von.getMonth(), von.getDate(), 12, 0, 0);
    for (; d <= end && d <= bis; d.setDate(d.getDate() + 1)) {
      var y = d.getFullYear(); if (!feiern[y]) feiern[y] = feiertage_(y);
      var ch = fmtChDate_(d), wd = d.getDay();
      if (pens.tage.indexOf(wd) < 0 || feiern[y].indexOf(isoDate_(d)) >= 0) continue;
      if (belegt[key + '|' + ch] || (maNr && belegt['#' + maNr + '|' + ch])) continue;
      if (schon.indexOf(ch) >= 0 || (schonBis && isoDate_(d) <= schonBis)) continue;   // schon früher exportiert
      belegt[key + '|' + ch] = 1;
      var tagH = pens.stunden * vortagFaktor_(d);
      lines.push([ch, '', maNr, a.ma.trim(), lb, ka, toHHMM_(a.halb ? tagH / 2 : tagH)].map(csvCell_).join(';'));
      tage.push({ id: a.id, ch: ch });
      zeilen++;
      if (!/^\d+$/.test(String(ka))) warn['Kostenart "' + ka + '" (' + lb + ') nimmt der Messerli-Import evtl. nicht an – sonst von Hand buchen'] = 1;
      (proPerson[a.ma.trim()] = proPerson[a.ma.trim()] || []).push(ch.slice(0, 6));
    }
  });
  var liste = Object.keys(proPerson).sort().map(function (n) {
    return n + ': ' + proPerson[n].length + ' Tag' + (proPerson[n].length === 1 ? '' : 'e') + ' (' + proPerson[n].join(', ') + ')';
  });
  return { zeilen: zeilen, liste: liste, tage: tage };
}

/* ------------------------------------------------------------------
 * Ferienanträge und Absenzmeldungen (ersetzt die Papierformulare
 * "Ferienantrag" rosa und "Absenzmeldung" grün).
 * Ablauf: Mitarbeiter stellt Antrag -> Mail-Hinweis an GL -> GL meldet
 * sich in der App mit Name + PIN an und bewilligt/lehnt ab -> Mail an
 * den Mitarbeiter. Bewilligte Tage werden in der App-Woche vorbefüllt.
 * ------------------------------------------------------------------ */
var ANTRAG_HEADER = ['ID', 'Eingang', 'Typ', 'Mitarbeiter Nr.', 'Mitarbeiter', 'Art / Grund', 'Von', 'Bis',
                     'Tage', 'Halber Tag', 'Abzug (halber Tag)', 'Bemerkung', 'Aufgebot abgegeben',
                     'Soldmeldekarte abgegeben', 'Status', 'Entscheid am', 'Entscheid von', 'Kommentar GL',
                     'Ausbezahlt (LB)', 'Ausgebucht (Sekretariat)', 'Im Dispo eingetragen', 'Aus Dispo gelöscht'];
var A = { ID: 0, EINGANG: 1, TYP: 2, NR: 3, MA: 4, ART: 5, VON: 6, BIS: 7, TAGE: 8, HALB: 9, ABZUG: 10,
          BEM: 11, AUFGEBOT: 12, SOLD: 13, STATUS: 14, ENT_AM: 15, ENT_VON: 16, KOMMENTAR: 17, AUSGEBUCHT: 19,
          DISPO: 20, DISPO_WEG: 21 };

function antragSheet_() {
  var ss = ss_(), sh = ss.getSheetByName(SHEET_ANTRAG);
  if (!sh) {
    sh = ss.insertSheet(SHEET_ANTRAG);
    sh.getRange(1, 1, 1, ANTRAG_HEADER.length).setValues([ANTRAG_HEADER]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('G:H').setNumberFormat('@');   // Datum als Text JJJJ-MM-TT, keine Umwandlung durch Sheets
  }
  return sh;
}
function antragRows_() {
  var v = antragSheet_().getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) if (v[i][A.ID]) out.push({ row: i + 1, v: v[i] });
  return out;
}
function antragObj_(r) {
  var v = r.v;
  return { id: String(v[A.ID]), eingang: fmtTs_(v[A.EINGANG]), typ: String(v[A.TYP]), ma: String(v[A.MA]),
           art: String(v[A.ART]), von: isoText_(v[A.VON]), bis: isoText_(v[A.BIS]), tage: Number(v[A.TAGE]) || 0,
           halb: String(v[A.HALB]) === 'ja', abzug: String(v[A.ABZUG] || ''), bem: String(v[A.BEM] || ''),
           aufgebot: String(v[A.AUFGEBOT]) === 'ja', sold: String(v[A.SOLD]) === 'ja',
           status: String(v[A.STATUS]), entAm: fmtTs_(v[A.ENT_AM]), entVon: String(v[A.ENT_VON] || ''),
           kommentar: String(v[A.KOMMENTAR] || ''), dispo: dispoText_(v[A.DISPO]), dispoWeg: dispoText_(v[A.DISPO_WEG]) };
}
function isoText_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v || '').trim();
}
function fmtTs_(v) {
  return (v instanceof Date) ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd.MM.yyyy HH:mm') : String(v || '');
}
function isoToDate_(iso) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || ''));
  return m ? new Date(+m[1], +m[2] - 1, +m[3], 12, 0, 0) : null;
}
function chFromIso_(iso) { var d = isoToDate_(iso); return d ? fmtChDate_(d) : String(iso || ''); }

/** Gesetzliche/betriebliche Feiertage Kanton Zürich (inkl. 1. Mai laut Betriebsweisung arbeitsfrei). */
function feiertage_(year) {
  var a = year % 19, b = Math.floor(year / 100), c = year % 100, d = Math.floor(b / 4), e = b % 4,
      f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30,
      i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451),
      month = Math.floor((h + l - 7 * m + 114) / 31), day = ((h + l - 7 * m + 114) % 31) + 1;
  var ostern = new Date(year, month - 1, day, 12);
  function off(n) { var x = new Date(ostern); x.setDate(x.getDate() + n); return isoDate_(x); }
  return [year + '-01-01', year + '-01-02', off(-2), off(1), year + '-05-01', off(39), off(50),
          year + '-08-01', year + '-12-25', year + '-12-26'];
}
/**
 * Firmenregel: Am Arbeitstag vor einem Feiertag gilt 7 h statt 8 h Sollzeit (Faktor 7/8, Teilzeit anteilig).
 * Gilt, wenn der Folgetag ein Feiertag an einem Werktag (Mo–Fr) ist und der Tag selbst kein Feiertag ist.
 */
function vortagFaktor_(d) {
  var heute = isoDate_(d), n = new Date(d); n.setDate(n.getDate() + 1);
  var wd = n.getDay();
  if (wd < 1 || wd > 5) return 1;
  if (feiertage_(d.getFullYear()).indexOf(heute) >= 0) return 1;
  return feiertage_(n.getFullYear()).indexOf(isoDate_(n)) >= 0 ? 7 / 8 : 1;
}
/** Wochensoll einer Person: Arbeitstage laut Pensum ohne Feiertage, Vortag eines Feiertags mit 7/8. */
function wochenSoll_(pens, monday) {
  var s = 0;
  for (var i = 0; i < 5; i++) {
    var d = new Date(monday); d.setDate(d.getDate() + i); d.setHours(12, 0, 0, 0);
    if (pens.tage.indexOf(i + 1) < 0 || feiertage_(d.getFullYear()).indexOf(isoDate_(d)) >= 0) continue;
    s += pens.stunden * vortagFaktor_(d);
  }
  return Math.round(s * 100) / 100;
}
/** Arbeitstage Mo–Fr ohne Feiertage zwischen zwei ISO-Daten (inklusive). */
function arbeitstage_(vonIso, bisIso) {
  var d = isoToDate_(vonIso), end = isoToDate_(bisIso), n = 0, cache = {};
  if (!d || !end || end < d) return 0;
  while (d <= end) {
    var y = d.getFullYear(); if (!cache[y]) cache[y] = feiertage_(y);
    var wd = d.getDay();
    if (wd >= 1 && wd <= 5 && cache[y].indexOf(isoDate_(d)) < 0) n++;
    d.setDate(d.getDate() + 1);
  }
  return n;
}
/** Pensum aus dem Reiter Mitarbeiter: Stunden pro Arbeitstag und Wochentage (1 = Mo … 5 = Fr). */
function pensum_(rec) {
  var raw = (rec || {}).tagSollRaw;
  // Sheets macht aus "4.8" gern ein Datum (4. August) – dann Tag.Monat als Dezimalzahl lesen (4.8, 7.2, 5.6, 6.4).
  var h = (raw instanceof Date && !isNaN(raw.getTime())) ? raw.getDate() + (raw.getMonth() + 1) / 10
        : Number(String((rec || {}).tagSoll || '').replace(',', '.'));
  if (!(h > 0 && h <= 12)) h = SOLL_STUNDEN / 5;
  var txt = String((rec || {}).arbeitstage || '').toLowerCase().replace(/\s*[–-]\s*/g, '–'), tage = [];
  var namen = ['mo', 'di', 'mi', 'do', 'fr'];
  txt.split(/[,;\s]+/).forEach(function (teil) {
    var m = /^(mo|di|mi|do|fr)\w*(?:[–-](mo|di|mi|do|fr)\w*)?$/.exec(teil);
    if (!m) return;
    var a = namen.indexOf(m[1]) + 1, b = m[2] ? namen.indexOf(m[2]) + 1 : a;
    for (var t = a; t <= b; t++) if (tage.indexOf(t) < 0) tage.push(t);
  });
  return { stunden: h, tage: tage.length ? tage : [1, 2, 3, 4, 5] };
}
/** Buchungstext eines bewilligten Antrags (wie in der Vorbefüllung der App). */
function antragLabel_(a, labels) {
  if (a.typ === 'Ferien') {
    if (a.halb && a.abzug === 'ÜZ-Konto') return labels.filter(function (l) { return /kompensation/i.test(l); })[0] || 'Kompensation Überstunden (frei)';
    return labels.filter(function (l) { return /^ferien bezug$/i.test(l); })[0] || 'Ferien Bezug';
  }
  return a.art;
}
function glEmpfaenger_() {
  var map = readMitarbeiter_(), out = [];
  Object.keys(map).forEach(function (k) { var r = map[k];
    if (/(^|[\s,;])gl($|[\s,;])/i.test(r.rolle || '') && /@/.test(r.email || '')) out.push(r.email); });
  return out;
}
/** Link in den Mails: fest hinterlegter App-Link (Menü "App-Link für Mails festlegen …"),
 *  sonst wie früher ScriptApp.getService().getUrl() – das liefert bei mehreren Bereitstellungen
 *  u. U. eine alte, nicht mehr gültige URL. */
function appUrl_() {
  try {
    var u = PropertiesService.getScriptProperties().getProperty('APP_URL');
    return u || ScriptApp.getService().getUrl() || '';
  } catch (e) { return ''; }
}

/** Menü: App-Link für die automatischen Mails hinterlegen (URL der aktiven Web-App-Bereitstellung). */
function setAppUrl() {
  var ui = SpreadsheetApp.getUi(), props = PropertiesService.getScriptProperties();
  var alt = props.getProperty('APP_URL') || '(nicht gesetzt – Google-Standard: ' + (ScriptApp.getService().getUrl() || '–') + ')';
  var r = ui.prompt('App-Link für Mails',
    'Aktuell: ' + alt + '\n\nURL der Web-App einfügen (Bereitstellen → Bereitstellungen verwalten → Web-App → URL kopieren).\n' +
    'Leer lassen und OK = Eintrag löschen.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var u = trim_(r.getResponseText());
  if (!u) { props.deleteProperty('APP_URL'); ui.alert('App-Link gelöscht. Mails verwenden wieder den Google-Standard.'); return; }
  if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(u)) {
    ui.alert('Das sieht nicht nach einer Web-App-URL aus. Erwartet: https://script.google.com/macros/s/…/exec'); return;
  }
  props.setProperty('APP_URL', u);
  ui.alert('Gespeichert. Die Mails verlinken ab jetzt auf:\n' + u);
}

/**
 * Neuer Antrag. p = { ma, pin, typ: 'Ferien'|'Absenz', art, von, bis (ISO), halb, abzug: 'Ferien'|'ÜZ',
 *                     bem, aufgebot, sold }
 */
function submitAntrag(p) {
  if (!p || !p.ma) throw new Error('Bitte zuerst den Namen wählen.');
  requirePin_(p.ma, p.pin);
  var rec = readMitarbeiter_()[String(p.ma).trim().toLowerCase()] || {};
  var typ = p.typ === 'Absenz' ? 'Absenz' : 'Ferien';
  var von = String(p.von || ''), bis = String(p.bis || p.von || '');
  if (!isoToDate_(von) || !isoToDate_(bis)) throw new Error('Bitte Von- und Bis-Datum wählen.');
  if (bis < von) throw new Error('Das Bis-Datum liegt vor dem Von-Datum.');
  // Anzahl Tage trägt der Mitarbeiter selbst ein (Pensum, Teilzeit) – nur Plausibilität prüfen.
  var tage = Number(String(p.tage || '').replace(',', '.'));
  if (!(tage > 0) || Math.round(tage * 2) !== tage * 2) throw new Error('Bitte die Anzahl Arbeitstage eintragen (halbe Tage mit .5).');
  var kalTage = Math.round((isoToDate_(bis) - isoToDate_(von)) / 86400000) + 1;
  if (tage > kalTage) throw new Error('Mehr Tage eingetragen (' + tage + ') als der Zeitraum hat (' + kalTage + ').');
  var halb = tage === 0.5 && von === bis;
  var art = typ === 'Ferien' ? 'Ferien' : String(p.art || '').trim();
  if (!art) throw new Error('Bitte den Abwesenheitsgrund wählen.');

  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  var id;
  try {
    var sh = antragSheet_();
    id = 'A' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMddHHmmss') +
         Math.floor(Math.random() * 90 + 10);
    var row = [id, new Date(), typ, rec.nr || '', rec.name || p.ma, art, von, bis, tage, halb ? 'ja' : 'nein',
               halb ? (p.abzug === 'ÜZ' ? 'ÜZ-Konto' : 'Ferienkonto') : '', String(p.bem || '').slice(0, 300),
               typ === 'Absenz' ? (p.aufgebot ? 'ja' : 'nein') : '', typ === 'Absenz' ? (p.sold ? 'ja' : 'nein') : '',
               'offen', '', '', '', '', ''];
    var r = sh.getLastRow() + 1;
    sh.getRange(r, 7, 1, 2).setNumberFormat('@');
    sh.getRange(r, 1, 1, row.length).setValues([row]);
  } finally { lock.releaseLock(); }

  var an = glEmpfaenger_(), mailErr = '';
  if (an.length) {
    try {
      var zeit = halb ? chFromIso_(von) + ' (halber Tag)' : chFromIso_(von) + ' – ' + chFromIso_(bis);
      MailApp.sendEmail({
        to: an.join(','),
        subject: (typ === 'Ferien' ? 'Ferienantrag' : 'Absenzmeldung') + ': ' + (rec.name || p.ma) + ', ' + zeit,
        body: 'Neuer ' + (typ === 'Ferien' ? 'Ferienantrag' : 'Absenzmeldung (' + art + ')') + ' von ' +
              (rec.name || p.ma) + ':\n\n' + zeit + ', ' + String(tage).replace('.', ',') + ' Tag(e)' +
              (p.bem ? '\nBemerkung: ' + p.bem : '') +
              '\n\nBitte in der App mit Name und PIN anmelden und unter "Freigabe" bewilligen oder ablehnen:\n' +
              appUrl_() + '\n\nDiese Nachricht wurde automatisch erstellt.'
      });
    } catch (e) { mailErr = String(e && e.message || e); console.error('Antrag-Mail an GL: ' + mailErr); }
  }
  return { ok: true, id: id, tage: tage, glMail: an.length > 0 && !mailErr, mailErr: mailErr };
}

/** Eigene Anträge (neueste zuerst, max. 30). */
function getMeineAntraege(name, pin) {
  requirePin_(name, pin);
  var key = String(name || '').trim().toLowerCase();
  return antragRows_().filter(function (r) { return String(r.v[A.MA]).trim().toLowerCase() === key; })
    .map(antragObj_).reverse().slice(0, 30);
}

/** Eigener Saldo für den Reiter Ferien/Absenz – nur für Mitarbeiter mit PIN. */
function getMeinSaldo(name, pin) {
  requirePin_(name, pin);
  var rec = readMitarbeiter_()[String(name || '').trim().toLowerCase()] || {};
  if (!rec.pin) return null;
  return saldoFuer_(saldenMap_(), rec.name || name, antragRows_().map(antragObj_), '');
}

/**
 * "Problem mit der App melden" – geht auch ohne Anmeldung (wer nicht reinkommt, soll melden können).
 * Empfänger: Rolle "App" im Reiter Mitarbeiter, sonst RAPPORT_EMPFAENGER. Schutz gegen Spam: pro Person
 * 1 Meldung in 5 Minuten, insgesamt höchstens 20 pro Stunde.
 */
function meldeProblem(name, pin, text, info) {
  text = String(text || '').trim().slice(0, 1000);
  if (text.length < 5) throw new Error('Bitte kurz beschreiben, was nicht funktioniert.');
  var map = readMitarbeiter_(), rec = null;
  if (name) {
    var r = checkPin(name, pin);                  // Name nur übernehmen, wenn der PIN stimmt
    if (r.ok) rec = map[String(name).trim().toLowerCase()] || null;
  }
  var cache = CacheService.getScriptCache();
  var pkey = 'problem_' + (rec ? rec.nr || rec.name : 'anonym_' + text.slice(0, 20));
  if (cache.get(pkey)) throw new Error('Deine Meldung ist schon angekommen. Bitte 5 Minuten warten.');
  var total = Number(cache.get('problem_total') || 0);
  if (total >= 20) throw new Error('Zurzeit gehen sehr viele Meldungen ein. Bitte später nochmals versuchen oder direkt im Büro melden.');
  var an = [];
  Object.keys(map).forEach(function (k) { var m = map[k];
    if (/(^|[\s,;])app($|[\s,;])/i.test(m.rolle || '') && /@/.test(m.email || '')) an.push(m.email); });
  if (!an.length) an = [RAPPORT_EMPFAENGER];
  info = info || {};
  function z(v) { return String(v == null ? '' : v).slice(0, 300); }
  MailApp.sendEmail({
    to: an.join(','),
    replyTo: rec && /@/.test(rec.email || '') ? rec.email : undefined,
    subject: 'App-Problem: ' + (rec ? rec.name : 'nicht angemeldet'),
    body: 'Meldung aus der Wochenrapport-App\n\n' +
          'Von: ' + (rec ? rec.name + ' (Nr. ' + (rec.nr || '–') + ')' : 'nicht angemeldet') + '\n\n' +
          'Beschreibung:\n' + text + '\n\n' +
          '--- Technische Angaben ---\n' +
          'Schirm: ' + z(info.schirm) + '\nWoche: ' + z(info.woche) + '\nVersion: ' + z(info.version) +
          '\nZeit (Gerät): ' + z(info.zeit) + '\nBildschirm: ' + z(info.breite) + '\nGerät/Browser: ' + z(info.geraet) +
          (info.fehler ? '\nLetzte Fehlermeldung: ' + z(info.fehler) : '') +
          (rec && /@/.test(rec.email || '') ? '\n\nAntworten geht direkt an ' + rec.email + '.' : '') +
          '\n\nDiese Nachricht wurde automatisch erstellt.'
  });
  cache.put(pkey, '1', 5 * 60);
  cache.put('problem_total', String(total + 1), 60 * 60);
  return { ok: true };
}

/** Mitarbeiter meldet, dass sein Saldo nicht stimmt -> Mail an Rolle "Salden" (sonst RAPPORT_EMPFAENGER). */
function anfrageSaldoDetails(name, pin, text) {
  requirePin_(name, pin);
  var map = readMitarbeiter_(), rec = map[String(name || '').trim().toLowerCase()] || {};
  if (!rec.pin) throw new Error('Nur mit PIN möglich.');
  var cache = CacheService.getScriptCache(), key = 'saldoanfrage_' + String(rec.nr || rec.name);
  if (cache.get(key)) throw new Error('Deine Anfrage ist bereits unterwegs. Bitte 15 Minuten warten.');
  var an = [];
  Object.keys(map).forEach(function (k) { var r = map[k];
    if (/(^|[\s,;])salden($|[\s,;])/i.test(r.rolle || '') && /@/.test(r.email || '')) an.push(r.email); });
  if (!an.length) an = [RAPPORT_EMPFAENGER];
  var s = saldoFuer_(saldenMap_(), rec.name, antragRows_().map(antragObj_), '') || {};
  function f(v) { return v == null ? '–' : String(v).replace('.', ','); }
  MailApp.sendEmail({
    to: an.join(','),
    replyTo: /@/.test(rec.email || '') ? rec.email : undefined,
    subject: 'Saldo-Anfrage: ' + rec.name,
    body: rec.name + ' (Nr. ' + (rec.nr || '–') + ') möchte Details zum Saldo.\n\n' +
          'Angezeigt in der App (Stand ' + (s.stand || '–') + '):\n' +
          'Ferien: ' + f(s.ferien) + ' h\nÜberstunden total: ' + f(s.ueberstd == null && s.ueberzeit == null && s.ueberstdB == null ? null :
          Math.round(((s.ueberstd || 0) + (s.ueberstdB || 0) + (s.ueberzeit || 0)) * 100) / 100) + ' h' +
          ' (Überstunden ' + f(s.ueberstd) + ' h + Überstunden B ' + f(s.ueberstdB) + ' h + Überzeit ' + f(s.ueberzeit) + ' h)\n\n' +
          'Nachricht: ' + (String(text || '').trim().slice(0, 500) || '(keine)') + '\n\n' +
          (/@/.test(rec.email || '') ? 'Antworten geht direkt an ' + rec.email + '.' : 'Keine E-Mail-Adresse hinterlegt.') +
          '\n\nDiese Nachricht wurde automatisch erstellt.'
  });
  cache.put(key, '1', 15 * 60);
  return { ok: true };
}

/* ---------- Salden (Reiter "Salden") ----------
 * Spalten: A Nr., B Name, C Ferien-Saldo (h), D Überstunden-Saldo (h), E Überzeit-Saldo (h), F Stand,
 * G Hinweis (z. B. "Noch nicht erfasst: KW41 (05.–09.10.)") – erscheint beim Mitarbeiter unter dem Saldo,
 * H Überstunden-B-Saldo (h) = Mehrstunden aus Wochen über 45 h (Messerli führt sie als eigenes Konto).
 * Wird wöchentlich aus der Jahresstundenkontrolle eingefügt (alles ersetzen ab Zeile 2). */
var SALDEN_HEADER = ['Mitarbeiter Nr.', 'Name', 'Ferien-Saldo (h)', 'Überstunden-Saldo (h)', 'Überzeit-Saldo (h)', 'Stand',
                     'Hinweis an Mitarbeiter (z. B. fehlende Wochen)', 'Überstunden-B-Saldo (h)'];
function saldenSheet_() {
  var ss = ss_(), sh = ss.getSheetByName(SHEET_SALDEN);
  if (!sh) {
    sh = ss.insertSheet(SHEET_SALDEN);
    sh.getRange(1, 1, 1, SALDEN_HEADER.length).setValues([SALDEN_HEADER]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else {
    var head = sh.getRange(1, 1, 1, SALDEN_HEADER.length).getValues()[0];   // fehlende neue Spalten-Titel ergänzen
    SALDEN_HEADER.forEach(function (t, i) {
      if (!trim_(head[i])) sh.getRange(1, i + 1).setValue(t).setFontWeight('bold');
    });
  }
  return sh;
}
function saldenMap_() {
  var v = saldenSheet_().getDataRange().getValues(), map = {};
  function num(x) { var n = Number(String(x).replace(/'/g, '').replace(',', '.')); return isNaN(n) || x === '' ? null : n; }
  for (var i = 1; i < v.length; i++) {
    var name = trim_(v[i][1]); if (!name) continue;
    var st = parseAnyDate_(v[i][5]), stand = st ? isoText_(st) : '';
    var rec = { ferien: num(v[i][2]), ueberstd: num(v[i][3]), ueberzeit: num(v[i][4]), stand: stand,
                hinweis: trim_(v[i][6] || '').slice(0, 500), ueberstdB: num(v[i][7]) };
    map['n:' + name.toLowerCase()] = rec; if (trim_(v[i][0])) map['#' + trim_(v[i][0])] = rec;
  }
  return map;
}
/** Saldo eines Mitarbeiters + bereits bewilligte Ferientage ab Stand (noch nicht in Messerli). */
function saldoFuer_(salden, ma, alle, ohneId) {
  var rec = readMitarbeiter_()[String(ma || '').trim().toLowerCase()] || {};
  var s = salden['#' + (rec.nr || '')] || salden['n:' + String(ma || '').trim().toLowerCase()];
  if (!s) return null;
  var key = String(ma).trim().toLowerCase(), bewilligt = 0, geplant = [], maxJahr = 0;
  (alle || []).forEach(function (a) {
    if (a.id === ohneId || a.status !== 'bewilligt' || a.typ !== 'Ferien' || String(a.ma).trim().toLowerCase() !== key) return;
    if (!s.stand || a.bis > s.stand) {
      bewilligt += a.tage;
      geplant.push({ von: a.von, bis: a.bis, tage: a.tage });
      maxJahr = Math.max(maxJahr, Number(String(a.bis).slice(0, 4)) || 0);
    }
  });
  geplant.sort(function (x, y) { return x.von < y.von ? -1 : 1; });
  return { ferien: s.ferien, ueberstd: s.ueberstd, ueberstdB: s.ueberstdB, ueberzeit: s.ueberzeit, stand: s.stand ? chFromIso_(s.stand) : '',
           bewilligtTage: bewilligt, hinweis: s.hinweis || '', tagH: pensum_(rec).stunden,   // Tagessoll (Teilzeit) für die Umrechnung h ↔ Tage
           standJahr: s.stand ? Number(String(s.stand).slice(0, 4)) : new Date().getFullYear(), anspruchJahr: ferienAnspruch_(rec),
           geplant: geplant, saldoNachPlan: saldoNachPlan_(s, rec, bewilligt, maxJahr) };
}
/** Feriensaldo nach allen bewilligten, noch nicht gebuchten Ferien; Ferien in Folgejahren bekommen deren Anspruch dazu. */
function saldoNachPlan_(s, rec, tage, maxJahr) {
  if (s.ferien == null) return null;
  var stJahr = s.stand ? Number(String(s.stand).slice(0, 4)) : new Date().getFullYear();
  var plus = maxJahr > stJahr ? ferienAnspruch_(rec) * (maxJahr - stJahr) : 0;
  return { stunden: Math.round((s.ferien + plus - tage * pensum_(rec).stunden) * 100) / 100, bisJahr: maxJahr > stJahr ? maxJahr : stJahr, plus: plus };
}
/** Ferienanspruch pro Kalenderjahr in Stunden: Tage (Spalte J, leer = 27 nach GAV Art. 29.1) × 8 h × Pensum (Wochensoll / 40 h). */
function ferienAnspruch_(rec) {
  var tage = Number(String((rec || {}).ferientage || '').replace(',', '.'));
  if (!(tage > 0 && tage <= 40)) tage = 27;
  var p = pensum_(rec);
  return Math.round(tage * 8 * (p.stunden * p.tage.length / SOLL_STUNDEN) * 100) / 100;
}

/** Offenen Antrag zurückziehen (nur eigene; bewilligte nur über das Büro). */
function zurueckziehenAntrag(name, pin, id) {
  requirePin_(name, pin);
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var r = antragRows_().filter(function (x) { return String(x.v[A.ID]) === String(id); })[0];
    if (!r || String(r.v[A.MA]).trim().toLowerCase() !== String(name).trim().toLowerCase())
      throw new Error('Antrag nicht gefunden.');
    if (r.v[A.STATUS] !== 'offen') throw new Error('Nur offene Anträge können zurückgezogen werden. Bitte im Büro melden.');
    antragSheet_().getRange(r.row, A.STATUS + 1, 1, 2).setValues([['zurückgezogen', new Date()]]);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/** GL-Ansicht: offene Anträge plus Entscheide der letzten 30 Tage, mit Überschneidungen. */
function getFreigabeListe(name, pin) {
  var chk = requirePin_(name, pin);
  if (!chk.gl) throw new Error('Keine Berechtigung (nur GL).');
  var all = antragRows_().map(antragObj_);
  var aktiv = all.filter(function (a) { return a.status === 'offen' || a.status === 'bewilligt'; });
  var grenze = new Date(); grenze.setDate(grenze.getDate() - 30);
  function overlaps(a) {
    return aktiv.filter(function (b) { return b.id !== a.id && b.ma !== a.ma && b.von <= a.bis && b.bis >= a.von; })
      .map(function (b) { return b.ma + ' (' + chFromIso_(b.von) + '–' + chFromIso_(b.bis) + ', ' + b.status + ')'; });
  }
  var salden = saldenMap_();
  var offen = all.filter(function (a) { return a.status === 'offen'; })
    .map(function (a) { a.ueberschneidung = overlaps(a); a.saldo = saldoFuer_(salden, a.ma, all, a.id); return a; });
  var erledigt = antragRows_().filter(function (r) {
      var am = r.v[A.ENT_AM]; return r.v[A.STATUS] !== 'offen' && am instanceof Date && am >= grenze; })
    .map(antragObj_).reverse().slice(0, 30);
  return { offen: offen, erledigt: erledigt };
}

/* ================= Ferienübersicht (Menü) ================= */
var SHEET_FERIENPLAN = 'Ferienübersicht';

/** Arbeitstage laut Pensum (ohne Feiertage) eines Antrags, aufgeteilt nach Jahr; nur Tage nach "nachIso". */
function antragTageProJahr_(a, pens, nachIso) {
  var d = isoToDate_(a.von), end = isoToDate_(a.bis), proJahr = {}, total = 0, feiern = {};
  if (!d || !end) return {};
  for (; d <= end; d.setDate(d.getDate() + 1)) {
    var y = d.getFullYear(); if (!feiern[y]) feiern[y] = feiertage_(y);
    if (pens.tage.indexOf(d.getDay()) < 0 || feiern[y].indexOf(isoDate_(d)) >= 0) continue;
    total++;
    if (nachIso && isoDate_(d) <= nachIso) continue;
    proJahr[y] = (proJahr[y] || 0) + 1;
  }
  // Auf die vom Mitarbeiter eingetragene Anzahl Tage skalieren (halbe Tage, abweichende Zählung).
  var f = total > 0 && a.tage > 0 ? a.tage / total : 1;
  Object.keys(proJahr).forEach(function (y) { proJahr[y] = Math.round(proJahr[y] * f * 100) / 100; });
  return proJahr;
}

/**
 * Menü "Ferienübersicht erstellen": Reiter mit
 *  1) Saldo pro Person: Stand Messerli, bewilligte (noch nicht gebuchte) Ferien dieses und nächstes Jahr, Saldo Ende Jahr
 *  2) Liste aller bewilligten Ferien ab heute mit Überschneidungen.
 */
function erstelleFerienuebersicht() {
  var ss = ss_(), mit = readMitarbeiter_(), salden = saldenMap_(), rows = antragRows_();
  var heute = isoDate_(new Date()), Y = new Date().getFullYear(), Y1 = Y + 1;
  var ferien = rows.filter(function (r) {
    var aus = r.v[A.AUSGEBUCHT];
    return r.v[A.STATUS] === 'bewilligt' && String(r.v[A.TYP]) === 'Ferien' && !(aus === true || /^(ja|x|true)$/i.test(String(aus).trim()));
  }).map(antragObj_);

  // 1) pro Person
  var kopf = ['Nr.', 'Mitarbeiter', 'Tagessoll (h)', 'Ferien-Saldo (h)', 'Stand',
              'Bewilligt Rest ' + Y + ' (Tage)', 'Saldo Ende ' + Y + ' (h)', 'Saldo Ende ' + Y + ' (Tage)',
              'Anspruch ' + Y1 + ' (h)', 'Bewilligt ' + Y1 + ' (Tage)', 'Saldo nach Plan ' + Y1 + ' (h)'];
  var tab = [], namen = Object.keys(mit).sort();
  namen.forEach(function (k) {
    var rec = mit[k], s = salden['#' + (rec.nr || '')] || salden['n:' + k];
    if (!s || s.ferien == null) return;
    var pens = pensum_(rec), tagH = pens.stunden, nach = s.stand || '', tY = 0, tY1 = 0;
    ferien.forEach(function (a) {
      if (a.ma.trim().toLowerCase() !== k) return;
      var pj = antragTageProJahr_(a, pens, nach);
      tY += pj[Y] || 0; tY1 += pj[Y1] || 0;
    });
    var endeY = s.ferien - tY * tagH, ansp = ferienAnspruch_(rec), planY1 = endeY + ansp - tY1 * tagH;
    tab.push([rec.nr, rec.name, tagH, s.ferien, s.stand ? chFromIso_(s.stand) : '', tY || '',
              Math.round(endeY * 100) / 100, Math.round(endeY / tagH * 10) / 10, ansp, tY1 || '', Math.round(planY1 * 100) / 100]);
  });

  // 2) Liste bewilligter Ferien ab heute mit Überschneidungen
  var liste = ferien.filter(function (a) { return a.bis >= heute; })
    .sort(function (a, b) { return a.von < b.von ? -1 : a.von > b.von ? 1 : (a.ma < b.ma ? -1 : 1); });
  var kopf2 = ['Von', 'Bis', 'Mitarbeiter', 'Tage', 'Bewilligt von', 'Bemerkung', 'Gleichzeitig abwesend'];
  var tab2 = liste.map(function (a) {
    var ov = liste.filter(function (b) { return b.id !== a.id && b.ma !== a.ma && b.von <= a.bis && b.bis >= a.von; })
      .map(function (b) { return b.ma.split(',')[0]; });
    ov = ov.filter(function (x, i) { return ov.indexOf(x) === i; });
    return [chFromIso_(a.von), chFromIso_(a.bis), a.ma, a.tage, a.entVon, a.bem, ov.join(', ')];
  });

  var sh = ss.getSheetByName(SHEET_FERIENPLAN) || ss.insertSheet(SHEET_FERIENPLAN);
  sh.clear();
  var r = 1;
  sh.getRange(r, 1).setValue('Ferienübersicht – erstellt ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd.MM.yyyy HH:mm') +
    ' · Saldo laut Reiter Salden, bewilligte Ferien nach dem Saldo-Stand und nicht ausgebucht · Anspruch ' + Y1 + ' = Ferientage (Spalte J, leer 27) × 8 h × Pensum')
    .setFontStyle('italic');
  r = 3;
  sh.getRange(r, 1, 1, kopf.length).setValues([kopf]).setFontWeight('bold').setBackground('#EDF3F8').setWrap(true);
  if (tab.length) {
    sh.getRange(r + 1, 5, tab.length, 1).setNumberFormat('@');          // Stand als Text (sonst macht Sheets ein Datum/eine Zahl daraus)
    sh.getRange(r + 1, 1, tab.length, kopf.length).setValues(tab);
    [3, 4, 7, 9, 11].forEach(function (c) { sh.getRange(r + 1, c, tab.length, 1).setNumberFormat('0.00'); });
    [6, 8, 10].forEach(function (c) { sh.getRange(r + 1, c, tab.length, 1).setNumberFormat('0.0'); });
    var fg = tab.map(function (row) { return row.map(function (v, i) { return (i >= 3 && typeof v === 'number' && v < 0) ? '#B5551D' : '#000000'; }); });
    sh.getRange(r + 1, 1, tab.length, kopf.length).setFontColors(fg);
  }
  r = r + tab.length + 3;
  sh.getRange(r, 1).setValue('Bewilligte Ferien ab heute (' + liste.length + ')').setFontWeight('bold');
  r++;
  sh.getRange(r, 1, 1, kopf2.length).setValues([kopf2]).setFontWeight('bold').setBackground('#EDF3F8');
  if (tab2.length) {
    sh.getRange(r + 1, 1, tab2.length, kopf2.length).setValues(tab2);
    var bg = tab2.map(function (row) { return row.map(function () { return row[6] ? '#FFF2CC' : null; }); });
    sh.getRange(r + 1, 1, tab2.length, kopf2.length).setBackgrounds(bg);
  }
  sh.setFrozenRows(3);
  sh.setColumnWidth(2, 190); for (var c = 3; c <= 11; c++) sh.setColumnWidth(c, 105);
  sh.setColumnWidth(6, 120); sh.setColumnWidth(7, 160);
  ss.setActiveSheet(sh);
  try { SpreadsheetApp.getUi().alert('Ferienübersicht erstellt: ' + tab.length + ' Personen, ' + liste.length + ' bewilligte Ferien ab heute.'); } catch (e) {}
}

/* ================= Ferienplan / Zeitstrahl (Menü) ================= */
var SHEET_ZEITSTRAHL = 'Ferienplan';
var ZEITSTRAHL_WARN = 3;   // ab so vielen gleichzeitig Abwesenden wird der Tag in der Summenzeile orange (ab +2 rot)

/** Kürzel für eine Abwesenheit im Zeitstrahl. */
function planKuerzel_(a) {
  if (a.typ === 'Ferien') return 'F';
  var t = String(a.art || '').toLowerCase();
  if (/milit|zivil/.test(t)) return 'M';
  if (/weiterb|kurs/.test(t)) return 'W';
  if (/schule/.test(t)) return 'S';
  if (/kompens/.test(t)) return 'KO';
  if (/krank|unfall/.test(t)) return 'KR';
  return 'A';
}

/**
 * Menü "Ferienplan (Zeitstrahl) erstellen": Reiter "Ferienplan" mit einer Zeile pro Mitarbeiter und einer Spalte pro
 * Arbeitstag (Mo–Fr) ab dem Montag dieser Woche bis mindestens +6 Monate bzw. bis zur letzten eingetragenen Abwesenheit
 * (höchstens Ende nächstes Jahr). Grün = Ferien bewilligt, hellgrün "?" = Ferienantrag offen, blau = andere bewilligte
 * Absenz, grau = Feiertag bzw. kein Arbeitstag laut Pensum. Unten die Anzahl Abwesender pro Tag.
 */
function erstelleFerienplan() {
  var info = baueFerienplan_();
  try { SpreadsheetApp.getUi().alert('Ferienplan erstellt: ' + info.personen + ' Personen, ' + info.tage + ' Arbeitstage (' + info.zeitraum + ').'); } catch (e) {}
}
/** Baut den Reiter "Ferienplan" neu auf (ohne Meldung). Liefert { sheet, personen, tage, zeitraum }. */
function baueFerienplan_() {
  var ss = ss_(), mit = readMitarbeiter_();
  var heute = new Date(); heute.setHours(12, 0, 0, 0);
  var start = new Date(heute); start.setDate(start.getDate() - ((start.getDay() + 6) % 7));
  var startIso = isoDate_(start), Y1 = heute.getFullYear() + 1;
  var antraege = antragRows_().map(antragObj_).filter(function (a) {
    return (a.status === 'bewilligt' || a.status === 'offen') && a.von && a.bis && a.bis >= startIso;
  });

  // Zeitraum
  var ende = new Date(heute); ende.setMonth(ende.getMonth() + 6);
  antraege.forEach(function (a) { var b = isoToDate_(a.bis); if (b && b > ende) ende = b; });
  var max = new Date(Y1, 11, 31, 12); if (ende > max) ende = max;
  var tage = [], feiern = {};
  for (var d = new Date(start); d <= ende; d.setDate(d.getDate() + 1)) {
    var wd = d.getDay(); if (wd < 1 || wd > 5) continue;
    var y = d.getFullYear(); if (!feiern[y]) feiern[y] = feiertage_(y);
    tage.push({ iso: isoDate_(d), wd: wd, tag: d.getDate(), monat: d.getMonth(), jahr: y,
                kw: isoWeek_(d), woche: isoDate_(new Date(d.getFullYear(), d.getMonth(), d.getDate() - wd + 1, 12)),
                feiertag: feiern[y].indexOf(isoDate_(d)) >= 0 });
  }
  var idx = {}; tage.forEach(function (t, i) { idx[t.iso] = i; });

  // Personen: alle aus dem Reiter Mitarbeiter, dazu Namen aus Anträgen, die dort fehlen
  var personen = {};
  Object.keys(mit).forEach(function (k) { personen[k] = { name: mit[k].name, pens: pensum_(mit[k]), zellen: {} }; });
  antraege.forEach(function (a) {
    var k = a.ma.trim().toLowerCase();
    if (!personen[k]) personen[k] = { name: a.ma.trim(), pens: pensum_({}), zellen: {} };
  });

  // Zellen füllen; Rang: bewilligte Ferien 3 > andere bewilligte Absenz 2 > offener Antrag 1
  antraege.forEach(function (a) {
    var p = personen[a.ma.trim().toLowerCase()], rang = a.status === 'offen' ? 1 : (a.typ === 'Ferien' ? 3 : 2);
    var kz = planKuerzel_(a) + (a.halb ? '½' : ''), von = a.von < startIso ? startIso : a.von;
    var info = (a.typ === 'Ferien' ? 'Ferien' : a.art) + ' ' + chFromIso_(a.von) + (a.bis !== a.von ? '–' + chFromIso_(a.bis) : '') +
               ' (' + a.tage + ' T.) · ' + (a.status === 'offen' ? 'Antrag offen' : 'bewilligt' + (a.entVon ? ' von ' + a.entVon : '')) +
               (a.bem ? ' · ' + a.bem : '');
    for (var x = isoToDate_(von), e = isoToDate_(a.bis); x <= e; x.setDate(x.getDate() + 1)) {
      var i = idx[isoDate_(x)];
      if (i == null || tage[i].feiertag || p.pens.tage.indexOf(tage[i].wd) < 0) continue;
      var alt = p.zellen[i];
      if (alt && alt.rang >= rang) { alt.info += '\n' + info; continue; }
      p.zellen[i] = { rang: rang, kz: rang === 1 ? kz + '?' : kz, info: info + (alt ? '\n' + alt.info : '') };
    }
  });

  var keys = Object.keys(personen).sort(function (a, b) { return personen[a].name.localeCompare(personen[b].name, 'de'); });
  var FARBE = { 3: '#93C47D', 2: '#9FC5E8', 1: '#D9EAD3' }, FT = '#B7B7B7', FREI = '#EFEFEF';
  var n = tage.length, C0 = 3;   // Spalte A Name, B Ferientage im Zeitraum, ab C die Tage
  var werte = [], farben = [], notizen = [], summe = tage.map(function () { return 0; });
  keys.forEach(function (k) {
    var p = personen[k], fTage = 0, wRow = [p.name, 0], fRow = [null, null], nRow = ['', ''];
    tage.forEach(function (t, i) {
      var z = p.zellen[i];
      if (t.feiertag) { wRow.push(''); fRow.push(FT); nRow.push(''); return; }
      if (p.pens.tage.indexOf(t.wd) < 0) { wRow.push(''); fRow.push(FREI); nRow.push(''); return; }
      if (!z) { wRow.push(''); fRow.push(null); nRow.push(''); return; }
      wRow.push(z.kz); fRow.push(FARBE[z.rang]); nRow.push(z.info);
      if (z.rang >= 2) summe[i]++;
      if (z.rang === 3) fTage += /½/.test(z.kz) ? 0.5 : 1;
    });
    wRow[1] = fTage || '';
    werte.push(wRow); farben.push(fRow); notizen.push(nRow);
  });

  var sh = ss.getSheetByName(SHEET_ZEITSTRAHL) || ss.insertSheet(SHEET_ZEITSTRAHL);
  sh.clear(); sh.clearNotes();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  if (sh.getMaxColumns() < C0 - 1 + n) sh.insertColumnsAfter(sh.getMaxColumns(), C0 - 1 + n - sh.getMaxColumns());
  sh.getRange(1, 1).setValue('Ferienplan ' + chFromIso_(startIso) + ' – ' + chFromIso_(tage[n - 1].iso) + ' · erstellt ' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd.MM.yyyy HH:mm') + ' · Details: Maus über die Zelle').setFontWeight('bold');
  var leg = [['F', 'Ferien bewilligt', FARBE[3]], ['F?', 'Ferienantrag offen', FARBE[1]],
             ['M', 'andere Absenz bewilligt: M Militär, W Weiterbildung, S Schule, KO Kompensation, KR Krank, A andere', FARBE[2]],
             ['', 'Feiertag', FT], ['', 'kein Arbeitstag (Teilzeit)', FREI], ['½', 'halber Tag', null]];
  sh.getRange(2, 1).setValue('Legende:').setFontStyle('italic');
  var lc = C0;
  leg.forEach(function (l) {
    sh.getRange(2, lc).setValue(l[0]).setBackground(l[2]).setHorizontalAlignment('center');
    sh.getRange(2, lc + 1).setValue(l[1]).setFontSize(9);
    lc += Math.ceil(l[1].length * 5.5 / 24) + 2;
  });

  // Kopfzeilen 3–6: Monat, KW, Tag, Wochentag
  var MON = ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'];
  var WT = ['', 'Mo', 'Di', 'Mi', 'Do', 'Fr'];
  var kopf = [['', ''], ['', ''], ['', ''], ['Mitarbeiter', 'Ferien-tage']];
  var kopfFarbe = [[null, null], [null, null], [null, null], [null, null]];
  tage.forEach(function (t) {
    kopf[0].push(MON[t.monat] + ' ' + t.jahr); kopf[1].push('KW ' + t.kw); kopf[2].push(t.tag); kopf[3].push(WT[t.wd]);
    var f = t.feiertag ? FT : (t.iso === isoDate_(heute) ? '#FCE5CD' : '#EDF3F8');
    kopfFarbe.forEach(function (row, i) { row.push(i >= 2 ? f : '#EDF3F8'); });
  });
  sh.getRange(3, 1, 4, C0 - 1 + n).setValues(kopf).setBackgrounds(kopfFarbe).setFontWeight('bold')
    .setHorizontalAlignment('center').setFontSize(9);
  function verbinde(zeile, schluessel) {
    var von = 0;
    for (var i = 1; i <= n; i++) {
      if (i === n || schluessel(tage[i]) !== schluessel(tage[von])) {
        if (i - von > 1) sh.getRange(zeile, C0 + von, 1, i - von).merge();
        von = i;
      }
    }
  }
  verbinde(3, function (t) { return t.jahr * 100 + t.monat; });
  verbinde(4, function (t) { return t.woche; });

  var r0 = 7;
  if (werte.length) {
    var rng = sh.getRange(r0, 1, werte.length, C0 - 1 + n);
    rng.setValues(werte).setBackgrounds(farben).setNotes(notizen);
    sh.getRange(r0, C0, werte.length, n).setHorizontalAlignment('center').setFontSize(9);
    sh.getRange(r0, 2, werte.length, 1).setHorizontalAlignment('center').setNumberFormat('0.#');
  }
  var rs = r0 + werte.length;
  var sRow = ['Abwesend (bewilligt)', ''].concat(summe.map(function (x) { return x || ''; }));
  var sFarbe = [['#EDF3F8', '#EDF3F8'].concat(summe.map(function (x) {
    return x >= ZEITSTRAHL_WARN + 2 ? '#E06666' : x >= ZEITSTRAHL_WARN ? '#F6B26B' : '#EDF3F8'; }))];
  sh.getRange(rs, 1, 1, C0 - 1 + n).setValues([sRow]).setBackgrounds(sFarbe).setFontWeight('bold');
  sh.getRange(rs, C0, 1, n).setHorizontalAlignment('center').setFontSize(9);

  // Wochentrennung (Montag) und heute markieren
  tage.forEach(function (t, i) {
    if (t.wd === 1) sh.getRange(4, C0 + i, rs - 3, 1).setBorder(null, true, null, null, null, null, '#666666', SpreadsheetApp.BorderStyle.SOLID);
  });
  var iHeute = idx[isoDate_(heute)];
  if (iHeute != null) sh.getRange(5, C0 + iHeute, rs - 4, 1)
    .setBorder(null, true, null, true, null, null, '#CC0000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sh.setFrozenRows(6); sh.setFrozenColumns(2);
  sh.setColumnWidth(1, 190); sh.setColumnWidth(2, 55); sh.setColumnWidths(C0, n, 24);
  sh.getRange(6, 2).setWrap(true);
  ss.setActiveSheet(sh);
  return { sheet: sh, personen: keys.length, tage: n, zeitraum: chFromIso_(startIso) + ' – ' + chFromIso_(tage[n - 1].iso) };
}

/**
 * Menü "Ferienplan als Excel": baut den Ferienplan neu, kopiert NUR diesen Reiter in eine temporäre Tabelle
 * (keine anderen Reiter, also keine PINs), exportiert sie als .xlsx in den Drive-Ordner "Ferienplan Export"
 * und zeigt einen Download-Link. Die temporäre Tabelle wird gleich wieder gelöscht.
 */
function exportFerienplanExcel() {
  var info = baueFerienplan_();
  SpreadsheetApp.flush();
  var datum = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var name = 'Ferienplan_' + datum;
  var tmp = SpreadsheetApp.create(name + '_temp');
  var tmpFile = DriveApp.getFileById(tmp.getId());
  try {
    var kopie = info.sheet.copyTo(tmp).setName('Ferienplan');
    tmp.getSheets().forEach(function (x) { if (x.getSheetId() !== kopie.getSheetId()) tmp.deleteSheet(x); });
    kopie.setFrozenRows(6); kopie.setFrozenColumns(2);
    SpreadsheetApp.flush();
    var resp = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx',
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) throw new Error('Export fehlgeschlagen (HTTP ' + resp.getResponseCode() + ').');
    var it = DriveApp.getFoldersByName('Ferienplan Export');
    var folder = it.hasNext() ? it.next() : DriveApp.createFolder('Ferienplan Export');
    var alt = folder.getFilesByName(name + '.xlsx'); while (alt.hasNext()) alt.next().setTrashed(true);   // gleicher Tag: ersetzen
    var file = folder.createFile(resp.getBlob().setName(name + '.xlsx'));
  } finally {
    tmpFile.setTrashed(true);
  }
  var link = 'https://drive.google.com/uc?export=download&id=' + file.getId();
  var html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5">' +
    '<p>Ferienplan ' + esc_(info.zeitraum) + ' · ' + info.personen + ' Personen</p>' +
    '<p><a href="' + link + '" target="_blank" style="display:inline-block;padding:8px 14px;background:#1F4E79;color:#fff;' +
    'border-radius:4px;text-decoration:none">' + esc_(name) + '.xlsx herunterladen</a></p>' +
    '<p style="color:#666;font-size:12px">Enthält nur den Reiter Ferienplan. Danach in den Ordner ' +
    'Arbeitszeit_und_Absenzen verschieben. Die Datei liegt auch in Google Drive im Ordner „Ferienplan Export“.</p></div>')
    .setWidth(420).setHeight(200);
  try { SpreadsheetApp.getUi().showModalDialog(html, 'Ferienplan als Excel'); } catch (e) {}
  return file.getUrl();
}

/** GL-Übersicht: alle bewilligten Abwesenheiten, die heute oder später enden (nicht ausgebucht), nach Datum. */
function getBewilligteUebersicht(name, pin) {
  var chk = requirePin_(name, pin);
  if (!chk.gl) throw new Error('Keine Berechtigung (nur GL).');
  var heute = isoDate_(new Date()), rows = antragRows_(), all = rows.map(antragObj_), salden = saldenMap_(), cache = {};
  var out = [];
  rows.forEach(function (r) {
    var aus = r.v[A.AUSGEBUCHT];
    if (r.v[A.STATUS] !== 'bewilligt' || aus === true || /^(ja|x|true)$/i.test(String(aus).trim())) return;
    var a = antragObj_(r);
    if (a.bis < heute) return;
    var k = a.ma.trim().toLowerCase();
    if (!(k in cache)) cache[k] = saldoFuer_(salden, a.ma, all, '');
    var sal = cache[k];
    out.push({ id: a.id, ma: a.ma, typ: a.typ, art: a.art, von: a.von, bis: a.bis, tage: a.tage, halb: a.halb,
               bem: a.bem, entVon: a.entVon, dispo: dispoText_(r.v[A.DISPO]), saldoNach: (a.typ === 'Ferien' && sal && sal.saldoNachPlan) ? sal.saldoNachPlan : null,
               tagH: sal ? sal.tagH : 8 });
  });
  out.sort(function (x, y) { return x.von < y.von ? -1 : x.von > y.von ? 1 : (x.ma < y.ma ? -1 : 1); });
  return out;
}

/* ================= Dispo-Liste (GL) ================= */
function dispoText_(v) { return v instanceof Date ? fmtChDate_(v) : trim_(v); }

/**
 * Was im Messerli-Dispo / Outlook noch zu tun ist:
 *  neu      = alle bewilligten (auch vergangene), Spalte U "Im Dispo eingetragen" leer
 *  loeschen = storniert, war eingetragen (U gefüllt), Spalte V "Aus Dispo gelöscht" leer
 */
function getDispoListe(name, pin) {
  var chk = requirePin_(name, pin);
  if (!chk.dispo) throw new Error('Keine Berechtigung (Dispo).');
  var neu = [], loeschen = [];
  antragRows_().forEach(function (r) {
    var st = String(r.v[A.STATUS]), ein = dispoText_(r.v[A.DISPO]), weg = dispoText_(r.v[A.DISPO_WEG]);
    var a = antragObj_(r);
    var o = { id: a.id, ma: a.ma, typ: a.typ, art: a.art, von: a.von, bis: a.bis, tage: a.tage, halb: a.halb,
              bem: a.bem, entVon: a.entVon, kommentar: a.kommentar, dispo: ein };
    if (st === 'bewilligt' && !ein) neu.push(o);
    else if (st === 'storniert' && ein && !weg) loeschen.push(o);
  });
  function sort(x, y) { return x.von < y.von ? -1 : x.von > y.von ? 1 : (x.ma < y.ma ? -1 : 1); }
  return { neu: neu.sort(sort), loeschen: loeschen.sort(sort) };
}

/** GL hakt ab: act 'ein' = im Dispo eingetragen, 'weg' = aus Dispo gelöscht (nach Storno). */
function setDispo(name, pin, id, act) {
  var chk = requirePin_(name, pin);
  if (!chk.dispo) throw new Error('Nur wer das Dispo führt, kann hier abhaken.');
  if (act !== 'ein' && act !== 'weg') throw new Error('Unbekannte Aktion.');
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = antragSheet_();
    var kopf = sh.getRange(1, A.DISPO + 1, 1, 2).getValues()[0];
    if (!trim_(kopf[0]) || !trim_(kopf[1]))
      sh.getRange(1, A.DISPO + 1, 1, 2).setValues([[ANTRAG_HEADER[A.DISPO], ANTRAG_HEADER[A.DISPO_WEG]]]).setFontWeight('bold');
    var r = antragRows_().filter(function (x) { return String(x.v[A.ID]) === String(id); })[0];
    if (!r) throw new Error('Antrag nicht gefunden.');
    var gl = (readMitarbeiter_()[String(name).trim().toLowerCase()] || {}).name || name;
    var text = fmtChDate_(new Date()) + ' ' + gl;
    sh.getRange(r.row, (act === 'ein' ? A.DISPO : A.DISPO_WEG) + 1).setNumberFormat('@').setValue(text);
  } finally { lock.releaseLock(); }
  return true;
}

/** GL storniert einen bewilligten Antrag (z. B. verschoben). Kommentar Pflicht, Mail an den Mitarbeiter. */
function stornierenAntrag(name, pin, id, kommentar) {
  var chk = requirePin_(name, pin);
  if (!chk.gl) throw new Error('Keine Berechtigung (nur GL).');
  kommentar = String(kommentar || '').trim();
  if (!kommentar) throw new Error('Bitte beim Stornieren kurz begründen (z. B. „verschoben auf …“).');
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  var a;
  try {
    var r = antragRows_().filter(function (x) { return String(x.v[A.ID]) === String(id); })[0];
    if (!r) throw new Error('Antrag nicht gefunden.');
    if (r.v[A.STATUS] !== 'bewilligt') throw new Error('Nur bewilligte Anträge können storniert werden (Status: ' + r.v[A.STATUS] + ').');
    var gl = (readMitarbeiter_()[String(name).trim().toLowerCase()] || {}).name || name;
    var alt = trim_(r.v[A.KOMMENTAR]);
    var text = 'Storniert von ' + gl + ' am ' + fmtChDate_(new Date()) + ': ' + kommentar.slice(0, 250) + (alt ? ' | vorher: ' + alt : '');
    antragSheet_().getRange(r.row, A.STATUS + 1, 1, 4).setValues([['storniert', new Date(), gl, text.slice(0, 400)]]);
    r.v[A.STATUS] = 'storniert';
    a = antragObj_(r);
  } finally { lock.releaseLock(); }
  try {
    var mail = emailForName_(a.ma);
    if (mail) {
      var zeit = a.halb ? chFromIso_(a.von) + ' (halber Tag)' : chFromIso_(a.von) + ' – ' + chFromIso_(a.bis);
      MailApp.sendEmail({ to: mail,
        subject: (a.typ === 'Ferien' ? 'Ferien ' : 'Absenz ') + 'storniert: ' + zeit,
        body: 'Hallo ' + a.ma + '\n\nDeine bewilligte ' + (a.typ === 'Ferien' ? 'Ferien' : 'Absenz (' + a.art + ')') + ' für ' + zeit +
              ' wurde storniert.\nGrund: ' + kommentar + '\n\nDiese Tage erscheinen nicht mehr in deiner Wochenerfassung.' +
              '\n\nDiese Nachricht wurde automatisch erstellt.' });
    }
  } catch (e) {}
  return { ok: true };
}

/** GL entscheidet: entscheid = 'bewilligt' | 'abgelehnt'. */
function entscheidAntrag(name, pin, id, entscheid, kommentar) {
  var chk = requirePin_(name, pin);
  if (!chk.gl) throw new Error('Keine Berechtigung (nur GL).');
  if (entscheid !== 'bewilligt' && entscheid !== 'abgelehnt') throw new Error('Ungültiger Entscheid.');
  if (entscheid === 'abgelehnt' && !String(kommentar || '').trim()) throw new Error('Bitte bei einer Ablehnung kurz begründen.');
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  var a;
  try {
    var r = antragRows_().filter(function (x) { return String(x.v[A.ID]) === String(id); })[0];
    if (!r) throw new Error('Antrag nicht gefunden.');
    if (r.v[A.STATUS] !== 'offen') throw new Error('Bereits erledigt: ' + r.v[A.STATUS] + ' von ' + (r.v[A.ENT_VON] || '–') + '.');
    var gl = (readMitarbeiter_()[String(name).trim().toLowerCase()] || {}).name || name;
    antragSheet_().getRange(r.row, A.STATUS + 1, 1, 4)
      .setValues([[entscheid, new Date(), gl, String(kommentar || '').slice(0, 300)]]);
    r.v[A.STATUS] = entscheid; r.v[A.ENT_VON] = gl; r.v[A.KOMMENTAR] = kommentar || '';
    a = antragObj_(r);
  } finally { lock.releaseLock(); }
  try {
    var mail = emailForName_(a.ma);
    if (mail) {
      var zeit = a.halb ? chFromIso_(a.von) + ' (halber Tag)' : chFromIso_(a.von) + ' – ' + chFromIso_(a.bis);
      MailApp.sendEmail({
        to: mail,
        subject: (a.typ === 'Ferien' ? 'Ferienantrag ' : 'Absenzmeldung ') + entscheid + ': ' + zeit,
        body: 'Hallo ' + a.ma + '\n\nDein ' + (a.typ === 'Ferien' ? 'Ferienantrag' : 'Absenzmeldung (' + a.art + ')') +
              ' für ' + zeit + ' wurde von ' + a.entVon + ' ' + entscheid + '.' +
              (a.kommentar ? '\nKommentar: ' + a.kommentar : '') +
              (entscheid === 'bewilligt' ? '\n\nDie Tage erscheinen in der App automatisch in deiner Wochenerfassung.' : '') +
              '\n\nDiese Nachricht wurde automatisch erstellt.'
      });
    }
  } catch (e) {}
  return { ok: true };
}

/**
 * Bewilligte Abwesenheiten einer Woche für die Vorbefüllung der App:
 * [{ auftrag: 'Ferien Bezug', h: [Mo..So] }, ...]
 */
function getBewilligteWoche(name, pin, weekIso) {
  requirePin_(name, pin);
  var mon = isoToDate_(weekIso); if (!mon) return [];
  var key = String(name || '').trim().toLowerCase();
  return bewilligtFuer_(key, mon, Object.keys(readKostenarten_().absenz), antragRows_(), pensum_(readMitarbeiter_()[key]));
}
/** Vorfüllung einer Woche aus den bewilligten Anträgen einer Person: [{auftrag, h[7]}].
 *  pens = pensum_() der Person; ohne pens wie vor Version 5.6 (8 h, Mo–Fr). */
function bewilligtFuer_(key, mon, labels, rows, pens) {
  pens = pens || { stunden: SOLL_STUNDEN / 5, tage: [1, 2, 3, 4, 5] };
  var byLabel = {}, feiern = feiertage_(mon.getFullYear()).concat(feiertage_(mon.getFullYear() + 1));
  rows.forEach(function (r) {
    if (r.v[A.STATUS] !== 'bewilligt' || String(r.v[A.MA]).trim().toLowerCase() !== key) return;
    var a = antragObj_(r), lb = antragLabel_(a, labels);
    for (var i = 0; i < 5; i++) {
      var d = new Date(mon); d.setDate(d.getDate() + i);
      var iso = isoDate_(d);
      if (iso < a.von || iso > a.bis || feiern.indexOf(iso) >= 0 || pens.tage.indexOf(i + 1) < 0) continue;
      if (!byLabel[lb]) byLabel[lb] = [0, 0, 0, 0, 0, 0, 0];
      var tagH = pens.stunden * vortagFaktor_(d);
      byLabel[lb][i] = a.halb ? tagH / 2 : tagH;
    }
  });
  return Object.keys(byLabel).map(function (k) { return { auftrag: k, h: byLabel[k] }; });
}

/**
 * Menü: entfernt Karten, die durch den Fehler vor Version 5.2 (Personenwechsel auf einem Gerät) in
 * fremde Entwürfe geraten sind. Erkannt wird eine Karte, die genau der Vorfüllung aus einem bewilligten
 * Antrag einer ANDEREN Person entspricht (gleiche Absenz, gleiche Stunden pro Tag), während die Person
 * selbst für diese Woche nichts Bewilligtes hat. Zeigt die Liste und löscht erst nach Bestätigung.
 */
function bereinigeEntwuerfe() {
  var ui = SpreadsheetApp.getUi(), sh = entwurfSheet_(), v = sh.getDataRange().getValues();
  var labels = Object.keys(readKostenarten_().absenz), rows = antragRows_();
  var personen = {};
  rows.forEach(function (r) { if (r.v[A.STATUS] === 'bewilligt') personen[String(r.v[A.MA]).trim().toLowerCase()] = String(r.v[A.MA]).trim(); });
  var treffer = [], cache = {};
  function prefill(key, week) {
    var ck = key + '|' + week;
    if (!cache[ck]) cache[ck] = bewilligtFuer_(key, isoToDate_(week), labels, rows);
    return cache[ck];
  }
  for (var i = v.length - 1; i >= 1; i--) {
    var name = String(v[i][1] || '').trim(), key = name.toLowerCase(), week = entwurfWeek_(v[i][2]), d = null;
    try { d = JSON.parse(String(v[i][3] || '')); } catch (e) { continue; }
    if (!d || !d.cards || !isoToDate_(week)) continue;
    if (prefill(key, week).length) continue;                       // Person hat selbst Bewilligtes in dieser Woche
    var fremd = [];
    Object.keys(personen).forEach(function (p) { if (p !== key) fremd = fremd.concat(prefill(p, week)); });
    if (!fremd.length) continue;
    var rest = d.cards.filter(function (c) {
      return !fremd.some(function (f) { return f.auftrag === c.auftrag && JSON.stringify((c.h || []).map(Number)) === JSON.stringify(f.h); });
    });
    if (rest.length === d.cards.length) continue;
    treffer.push({ row: i + 1, name: name, week: week, weg: d.cards.length - rest.length, d: d, rest: rest });
  }
  if (!treffer.length) { ui.alert('Keine fremden Einträge in den Entwürfen gefunden.'); return; }
  var liste = treffer.map(function (t) { return '• ' + t.name + ', Woche ' + chFromIso_(t.week) + ': ' + t.weg + ' Karte(n)'; }).join('\n');
  var res = ui.alert('Fremde Einträge in Entwürfen', 'Diese Karten stammen aus Anträgen anderer Personen und werden entfernt:\n\n' +
                     liste + '\n\nJetzt entfernen?', ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    treffer.forEach(function (t) {                                   // von unten nach oben: Zeilennummern bleiben gültig
      var leer = !t.rest.some(function (c) { return (c.auftrag && String(c.auftrag).trim()) || (c.h || []).some(function (x) { return Number(x) > 0; }); });
      if (leer) sh.deleteRow(t.row);
      else { t.d.cards = t.rest; t.d.saved = new Date().toISOString(); sh.getRange(t.row, 4, 1, 2).setValues([[JSON.stringify(t.d), new Date()]]); }
    });
  } finally { lock.releaseLock(); }
  ui.alert(treffer.length + ' Entwurf/Entwürfe bereinigt. Betroffene Mitarbeiter sehen beim nächsten Öffnen der App die korrigierte Woche.');
}

/** Täglicher Hinweis an die GL, wenn Anträge seit mehr als 3 Tagen offen sind. */
function erinnerungAntraege() {
  var grenze = new Date(); grenze.setDate(grenze.getDate() - 3);
  var alt = antragRows_().filter(function (r) {
    return r.v[A.STATUS] === 'offen' && r.v[A.EINGANG] instanceof Date && r.v[A.EINGANG] < grenze; }).map(antragObj_);
  var an = glEmpfaenger_();
  if (!alt.length || !an.length) return;
  MailApp.sendEmail({
    to: an.join(','),
    subject: alt.length + ' offene Anträge warten auf Freigabe',
    body: alt.map(function (a) { return '- ' + a.ma + ': ' + a.typ + ' ' + chFromIso_(a.von) + ' – ' + chFromIso_(a.bis) +
                                  ' (eingegangen ' + a.eingang + ')'; }).join('\n') +
          '\n\nFreigabe in der App unter "Freigabe": ' + appUrl_()
  });
}
/** Menü: zeigt, wer die Antrag-Mails bekommt, und schickt eine Testmail dorthin. */
function testAntragMail() {
  var ui = SpreadsheetApp.getUi(), an = glEmpfaenger_();
  if (!an.length) { ui.alert('Niemand gefunden: Im Reiter Mitarbeiter braucht es in Spalte F "GL" und in Spalte C eine E-Mail.'); return; }
  try {
    MailApp.sendEmail({ to: an.join(','), subject: 'Test Ferienantrag-Mail',
      body: 'Testmail aus dem Wochenrapport. Diese Adressen erhalten neue Ferienanträge und Absenzmeldungen:\n' + an.join('\n') +
            '\n\nLink zur App (bitte anklicken und prüfen): ' + appUrl_() });
    ui.alert('Testmail gesendet an:\n' + an.join('\n') + '\n\nVerbleibendes Mail-Kontingent heute: ' + MailApp.getRemainingDailyQuota());
  } catch (e) { ui.alert('Mail fehlgeschlagen: ' + (e && e.message || e)); }
}

function setupErinnerung() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'erinnerungAntraege') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('erinnerungAntraege').timeBased().everyDays(1).atHour(7).create();
  try { SpreadsheetApp.getUi().alert('Tägliche Erinnerung (ca. 07:00) für offene Anträge ist eingerichtet.'); } catch (e) {}
}

/* ---------------- Hilfsfunktionen ---------------- */

function readKostenarten_() {
  var out = { arbeit: '', absenz: {} };
  var v = ss_().getSheetByName(SHEET_KOSTEN).getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    var typ = trim_(v[i][0]), nr = trim_(v[i][1]);
    if (!typ) continue;
    if (typ.toLowerCase() === 'arbeit') out.arbeit = nr;
    else out.absenz[typ] = nr;
  }
  return out;
}

/** name (klein) -> { nr, name, email, kostenart, pin, rolle } aus dem Mitarbeiter-Reiter (Spalten A–F). */
function readMitarbeiter_() {
  var map = {};
  var v = ss_().getSheetByName(SHEET_MITARBEITER).getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    var nr = trim_(v[i][0]), name = trim_(v[i][1]), kostenart = trim_(v[i][3]), pin = trim_(v[i][4]);
    if (name) map[name.toLowerCase()] = { nr: nr, name: name, email: trim_(v[i][2]), kostenart: kostenart,
                                          pin: pin, rolle: trim_(v[i][5]), tagSoll: trim_(v[i][6]), tagSollRaw: v[i][6], arbeitstage: trim_(v[i][7]),
                                          keineZeit: /^(x|ja|true)$/i.test(trim_(v[i][8])), ferientage: trim_(v[i][9]) };
  }
  return map;
}

function askDate_(ui, promptText) {
  var res = ui.prompt('Messerli-Export', promptText, ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return null;
  var d = parseChDate_(res.getResponseText().trim());
  if (!d) { ui.alert('Ungültiges Datum: "' + res.getResponseText() + '" – bitte als TT.MM.JJJJ eingeben.'); return null; }
  return d;
}

/** "16.01.2026" -> Date (12:00 lokal, damit Zeitzonen keine Tagesverschiebung verursachen). */
function parseChDate_(s) {
  // Akzeptiert 29.10.2026 und von Hand getippte Varianten wie 29,10,2026 oder 29/10/2026.
  var m = /^(\d{1,2})\s*[.,\/-]\s*(\d{1,2})\s*[.,\/-]\s*(\d{4})$/.exec(String(s || '').trim());
  if (!m) return null;
  var d = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]), 12, 0, 0);
  return isNaN(d.getTime()) ? null : d;
}

function fmtChDate_(d) {
  return ('0' + d.getDate()).slice(-2) + '.' + ('0' + (d.getMonth() + 1)).slice(-2) + '.' + d.getFullYear();
}

/** Dezimalstunden -> "HH:MM" (8.5 -> "08:30"). Minuten werden auf ganze gerundet. */
function toHHMM_(hours) {
  var totalMin = Math.round(Number(hours) * 60);
  var h = Math.floor(totalMin / 60), m = totalMin % 60;
  return ('0' + h).slice(-2) + ':' + ('0' + m).slice(-2);
}

function csvCell_(v) {
  v = (v == null ? '' : String(v));
  return /[";\r\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v;
}

function trim_(v) { return (v == null ? '' : String(v)).trim(); }
