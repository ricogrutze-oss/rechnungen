/**
 * Belege – Rechnungsablage · Hintergrunddienst (Google Apps Script)
 * ---------------------------------------------------------------
 * Läuft in deinem eigenen Google-Konto. Er
 *  - legt die Ordnerstruktur in deinem Drive-Ordner an (Eingang / Archiv / _System),
 *  - erkennt neue Belege alle 15 Minuten automatisch (auch wenn das Handy aus ist),
 *  - liest sie mit Gemini aus (Händler, Datum, Positionen, Beträge, Kategorie, Suchbegriffe),
 *  - legt sie SAP-artig ab: Archiv/JJJJ/MM/Datum_Belegnr_Händler_Betrag.pdf,
 *  - führt das Belegjournal in einer Tabelle (_System/Belegjournal),
 *  - schickt dir eine Mail, bevor eine Garantie/Gewährleistung abläuft,
 *  - stellt der App eine kleine Web-Schnittstelle bereit.
 *
 * EINRICHTUNG (einmalig, ca. 10 Minuten) – siehe README.md
 *  1. Die zwei Werte unten eintragen.
 *  2. Funktion "einrichten" auswählen und ▶ Ausführen, Berechtigungen bestätigen.
 *  3. Bereitstellen → Neue Bereitstellung → Web-App
 *     (Ausführen als: Ich · Zugriff: Jeder) → URL kopieren.
 *  4. In der App unter Einstellungen URL und Zugangscode (steht im Protokoll) eintragen.
 */

// ===== HIER EINTRAGEN =====
// Nur beim ersten „einrichten“ nötig: die Werte werden danach fest im Skript gespeichert
// (Projekteinstellungen → Skripteigenschaften). Automatische Updates von GitHub
// überschreiben diesen Block mit leeren Werten – die gespeicherten Einstellungen bleiben.
const ORDNER_LINK = '';   // Link zu deinem Drive-Ordner, z. B. https://drive.google.com/drive/folders/1AbC...
const GEMINI_KEY  = '';   // API-Schlüssel von https://aistudio.google.com/apikey

// Mail-Import (optional): weitergeleitete Mails dieser Adresse werden aus Gmail geholt.
const MAIL_ADRESSE = '';   // z. B. 'rico.mustermann@web.de' – leer = Mail-Import aus
const MAIL_LOESCHEN = true; // verarbeitete weitergeleitete Mails danach in den Gmail-Papierkorb (Original bleibt bei Web.de)
// ==========================

const VERSION = '2.0';
const KATEGORIEN = [
  'Lebensmittel', 'Technik', 'Haushalt', 'Werkstatt/Baumarkt', 'Auto', 'Kinder',
  'Haustiere', 'Gesundheit', 'Kleidung', 'Freizeit', 'Wohnen/Energie', 'Telefon/Internet',
  'Versicherungen', 'Sonstiges'
];
// Vertragsarten und in welche Ausgaben-Kategorie ihre Rechnungen fallen
const VERTRAGSARTEN = {
  'Handy': 'Telefon/Internet', 'Internet/Festnetz': 'Telefon/Internet', 'Strom': 'Wohnen/Energie',
  'Gas': 'Wohnen/Energie', 'Wärme/Wasser': 'Wohnen/Energie', 'Miete': 'Wohnen/Energie',
  'Versicherung': 'Versicherungen', 'Streaming/Abo': 'Freizeit', 'Fitness/Verein': 'Freizeit',
  'Kredit/Leasing': 'Sonstiges', 'Sonstiger Vertrag': 'Sonstiges'
};
const STEUER = ['', '35a', 'arbeitsmittel', 'studium'];
const DOKUMENTARTEN = ['Ausweis/Pass', 'Führerschein', 'Fahrzeug', 'Urkunde', 'Zeugnis/Zertifikat', 'Arbeit/Lohn', 'Bank/Finanzen',
  'Rente/Sozialversicherung', 'Gesundheit', 'Wohnen/Immobilie', 'Mitgliedschaft/Karte', 'Kinder/Schule', 'Sonstiges'];
const MIME_OK = ['application/pdf', 'image/jpeg', 'image/png', 'image/webp', 'image/heic', 'image/heif'];
const MAX_PRO_LAUF = 15;
const MAIL_STICHWORTE = /rechnung|invoice|beleg|quittung|kassenbon|gutschrift|vertrag|police|versicherungsschein|beitrag|abrechnung|nebenkosten|betriebskosten|abschlag|k(ü|ue)ndigung|bescheid|mahnung|zahlungserinnerung|zahlungsaufforderung|lastschrift|auftragsbest|bestellbest|kaufbeleg|order confirmation|receipt|vertragszusammenfassung|tarif|preis(ä|ae)nderung|hausverwaltung|vermieter|finanzamt|steuer/i;
const SPALTEN = ['id', 'belegnr', 'datum', 'haendler', 'summe', 'kategorie', 'status', 'fileId', 'erfasst', 'json'];

const P = PropertiesService.getScriptProperties();

/* ================================================================== */
/*  Einrichtung                                                       */
/* ================================================================== */

function einrichten() {
  const link = ORDNER_LINK || P.getProperty('ROOT_FOLDER_ID') || '';
  const m = String(link).match(/[-\w]{25,}/);
  if (!m) throw new Error('Bitte oben bei ORDNER_LINK den Link zu deinem Drive-Ordner eintragen.');
  const key = GEMINI_KEY || P.getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('Bitte oben bei GEMINI_KEY deinen Gemini-API-Schlüssel eintragen.');

  const root = DriveApp.getFolderById(m[0]);
  P.setProperty('ROOT_FOLDER_ID', root.getId());
  P.setProperty('GEMINI_API_KEY', key);

  const eingang = unterordner_(root, '00_Eingang');
  const archiv = unterordner_(root, 'Archiv');
  const sys = unterordner_(root, '_System');
  const vorschau = unterordner_(sys, 'Vorschau');
  P.setProperties({ INBOX_ID: eingang.getId(), ARCHIV_ID: archiv.getId(), SYS_ID: sys.getId(), PREVIEW_ID: vorschau.getId() });

  // Belegjournal (Tabelle)
  let dbId = P.getProperty('DB_ID');
  let ss = null;
  try { if (dbId) ss = SpreadsheetApp.openById(dbId); } catch (e) { ss = null; }
  if (!ss) {
    ss = SpreadsheetApp.create('Belegjournal');
    DriveApp.getFileById(ss.getId()).moveTo(sys);
    const sh = ss.getSheets()[0];
    sh.setName('Belege');
    sh.getRange(1, 1, 1, SPALTEN.length).setValues([SPALTEN]).setFontWeight('bold');
    sh.setFrozenRows(1);
    const th = ss.insertSheet('Vorschaubilder');
    th.getRange(1, 1, 1, 2).setValues([['id', 'data']]).setFontWeight('bold');
    P.setProperty('DB_ID', ss.getId());
  }

  vorgangsBlatt_();
  if (MAIL_ADRESSE) P.setProperty('MAIL_ADRESSE', MAIL_ADRESSE.trim().toLowerCase());
  if (ORDNER_LINK) P.setProperty('MAIL_LOESCHEN', MAIL_LOESCHEN ? 'true' : 'false');

  // Zugangscode für die App
  if (!P.getProperty('APP_TOKEN')) {
    P.setProperty('APP_TOKEN', Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  }
  if (!P.getProperty('MAIL_REMINDER')) P.setProperty('MAIL_REMINDER', 'true');

  // Zeitgesteuerte Auslöser neu anlegen
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['autoVerarbeiten', 'garantieErinnerung'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('autoVerarbeiten').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('garantieErinnerung').timeBased().everyDays(1).atHour(8).create();

  if (MAIL_ADRESSE) {
    try { gmailLabel_('Belege'); gmailLabel_('Belege/geprueft'); Logger.log('📧 Mail-Import aktiv für weitergeleitete Mails von ' + MAIL_ADRESSE); }
    catch (e) { Logger.log('⚠️ Gmail-Zugriff fehlt: ' + e.message); }
  }
  const model = modell_(true);
  Logger.log('✅ Einrichtung fertig.');
  Logger.log('Eingangsordner für Scans: ' + eingang.getUrl());
  Logger.log('Gemini-Modell: ' + model);
  Logger.log('🔑 ZUGANGSCODE für die App: ' + P.getProperty('APP_TOKEN'));
  Logger.log('Jetzt: Bereitstellen → Neue Bereitstellung → Typ "Web-App", Ausführen als "Ich", Zugriff "Jeder". Die URL in der App eintragen.');
}

/** Zeigt den Zugangscode erneut an. */
function zugangscodeAnzeigen() { Logger.log('Zugangscode: ' + P.getProperty('APP_TOKEN')); }

/** Erzeugt einen neuen Zugangscode (alter wird ungültig). */
function neuerZugangscode() {
  P.setProperty('APP_TOKEN', Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  zugangscodeAnzeigen();
}

function unterordner_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

/* ================================================================== */
/*  Web-Schnittstelle                                                 */
/* ================================================================== */

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'ping') return json_({ ok: true, version: VERSION });
  return handle_(p);
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json_({ ok: false, error: 'Ungültige Anfrage' }); }
  return handle_(body);
}

function handle_(req) {
  try {
    if (!P.getProperty('APP_TOKEN') || req.token !== P.getProperty('APP_TOKEN')) {
      return json_({ ok: false, error: 'Zugangscode falsch' });
    }
    switch (req.action) {
      case 'list': return json_({ ok: true, belege: alle_().map(ohneThumb_), vorgaenge: vorgaenge_(), config: config_() });
      case 'mail': {
        const m = mailImport_(30);
        const n = eingangVerarbeiten_(MAX_PRO_LAUF);
        return json_({ ok: true, mail: m, verarbeitet: n, belege: alle_().map(ohneThumb_), vorgaenge: vorgaenge_(), config: config_() });
      }
      case 'frage': return json_(frage_(String(req.q || '')));
      case 'steuerpaket': return json_(steuerpaket_(String(req.jahr || new Date().getFullYear())));
      case 'vertragNeu': { const v = vertragNeu_(req.daten || {}); return json_({ ok: true, beleg: ohneThumb_(v), belege: alle_().map(ohneThumb_) }); }
      case 'anleitung': return json_({ ok: true, beleg: ohneThumb_(anleitungSuchen_(req.id)) });
      case 'duplikate': { const n = duplikateBereinigen_(); return json_({ ok: true, entfernt: n, belege: alle_().map(ohneThumb_) }); }
      case 'budgets': P.setProperty('BUDGETS', JSON.stringify(req.budgets || {})); return json_({ ok: true, config: config_() });
      case 'vorgang': return json_({ ok: true, vorgang: vorgangSpeichern_(req.vorgang || {}), vorgaenge: vorgaenge_() });
      case 'vorgangDelete': vorgangLoeschen_(req.id); return json_({ ok: true, belege: alle_().map(ohneThumb_), vorgaenge: vorgaenge_() });
      case 'thumbs': return json_({ ok: true, thumbs: thumbs_(req.ids || []) });
      case 'preview': return json_({ ok: true, data: vorschauLesen_(req.id) });
      case 'upload': return json_(upload_(req));
      case 'process': {
        const n = eingangVerarbeiten_(MAX_PRO_LAUF);
        return json_({ ok: true, verarbeitet: n, belege: alle_().map(ohneThumb_), vorgaenge: vorgaenge_(), config: config_() });
      }
      case 'update': return json_({ ok: true, beleg: ohneThumb_(aktualisieren_(req.beleg, req.lernen)) });
      case 'reprocess': return json_({ ok: true, beleg: ohneThumb_(neuErkennen_(req.id)) });
      case 'delete': loeschen_(req.id); return json_({ ok: true });
      case 'aisearch': return json_(kiSuche_(String(req.q || '')));
      case 'rules': P.setProperty('RULES', JSON.stringify(req.rules || {})); return json_({ ok: true, config: config_() });
      case 'ping': return json_({ ok: true, version: VERSION, config: config_() });
      default: return json_({ ok: false, error: 'Unbekannte Aktion' });
    }
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function config_() {
  return {
    version: VERSION,
    kategorien: KATEGORIEN,
    vertragsarten: Object.keys(VERTRAGSARTEN),
    modell: P.getProperty('MODEL_AUTO') || P.getProperty('GEMINI_MODEL') || '',
    regeln: regeln_(),
    eingang: P.getProperty('INBOX_ID') ? 'https://drive.google.com/drive/folders/' + P.getProperty('INBOX_ID') : '',
    archiv: P.getProperty('ARCHIV_ID') ? 'https://drive.google.com/drive/folders/' + P.getProperty('ARCHIV_ID') : '',
    eingangOffen: eingangAnzahl_(),
    budgets: (() => { try { return JSON.parse(P.getProperty('BUDGETS') || '{}'); } catch (e) { return {}; } })(),
    mailAdresse: MAIL_ADRESSE || P.getProperty('MAIL_ADRESSE') || '',
    mailLoeschen: mailLoeschen_(),
    mailLetzter: (() => { try { return JSON.parse(P.getProperty('MAIL_LAST') || 'null'); } catch (e) { return null; } })(),
    mail: P.getProperty('MAIL_REMINDER') === 'true'
  };
}

function regeln_() {
  try { return JSON.parse(P.getProperty('RULES') || '{}'); } catch (e) { return {}; }
}

/* ================================================================== */
/*  Belegjournal (Tabelle)                                            */
/* ================================================================== */

function db_() {
  const ss = SpreadsheetApp.openById(P.getProperty('DB_ID'));
  return { sh: ss.getSheetByName('Belege'), th: ss.getSheetByName('Vorschaubilder') };
}

function alle_() {
  const sh = db_().sh;
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 10, n, 1).getValues()
    .map(r => { try { return JSON.parse(r[0]); } catch (e) { return null; } })
    .filter(Boolean);
}

function finde_(id) {
  return alle_().filter(b => b.id === id)[0] || null;
}

function zeile_(sh, id) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  const ids = sh.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  return -1;
}

function speichern_(b) {
  const sh = db_().sh;
  const row = [b.id, b.belegnr, b.datum, b.haendler, b.summe, b.kategorie, b.status, b.fileId, b.erfasst, JSON.stringify(b)];
  const r = zeile_(sh, b.id);
  if (r > 0) sh.getRange(r, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}

function thumbSpeichern_(id, data) {
  if (!data || data.length > 48000) return;
  const th = db_().th;
  const r = zeile_(th, id);
  if (r > 0) th.getRange(r, 2).setValue(data);
  else th.appendRow([id, data]);
}

function thumbs_(ids) {
  const th = db_().th;
  const n = th.getLastRow() - 1;
  const out = {};
  const map = {};
  if (n > 0) th.getRange(2, 1, n, 2).getValues().forEach(r => { map[r[0]] = r[1]; });
  ids.slice(0, 60).forEach(id => {
    if (map[id]) { out[id] = map[id]; return; }
    // Für gescannte PDFs nachträglich ein Drive-Vorschaubild holen
    const b = finde_(id);
    if (b && b.fileId) {
      const t = driveThumb_(b.fileId);
      if (t) { thumbSpeichern_(id, t); out[id] = t; }
    }
  });
  return out;
}

function driveThumb_(fileId) {
  try {
    const blob = DriveApp.getFileById(fileId).getThumbnail();
    if (!blob) return '';
    return 'data:' + (blob.getContentType() || 'image/png') + ';base64,' + Utilities.base64Encode(blob.getBytes());
  } catch (e) { return ''; }
}

function vorschauLesen_(id) {
  const b = finde_(id);
  if (!b) return '';
  try {
    if (b.previewId) {
      const blob = DriveApp.getFileById(b.previewId).getBlob();
      return 'data:image/jpeg;base64,' + Utilities.base64Encode(blob.getBytes());
    }
  } catch (e) { /* Vorschau fehlt */ }
  return '';
}

function ohneThumb_(b) {
  if (!b) return b;
  const c = JSON.parse(JSON.stringify(b));
  delete c.thumb;
  return c;
}

function naechsteVertragsnr_() {
  const lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    const n = Number(P.getProperty('CNT_VT') || 0) + 1;
    P.setProperty('CNT_VT', String(n));
    return 'VT-' + ('000' + n).slice(-4);
  } finally { lock.releaseLock(); }
}

function naechsteBelegnr_(jahr, praefix) {
  praefix = praefix || 'RE';
  const lock = LockService.getUserLock();   // eigene Sperre, unabhängig vom Verarbeitungslauf
  lock.waitLock(20000);
  try {
    const key = (praefix === 'RE' ? 'CNT_' : 'CNT_' + praefix + '_') + jahr;
    const n = Number(P.getProperty(key) || 0) + 1;
    P.setProperty(key, String(n));
    return praefix + '-' + jahr + '-' + ('0000' + n).slice(-5);
  } finally { lock.releaseLock(); }
}

/* ================================================================== */
/*  Verarbeitung                                                      */
/* ================================================================== */

/** Wird alle 15 Minuten vom Auslöser gestartet. */
function autoVerarbeiten() {
  try { mailImport_(25); } catch (e) { console.error('Mail-Import: ' + e); }
  eingangVerarbeiten_(MAX_PRO_LAUF);
}

/** Zum Testen von Hand: Postfach prüfen. */
function jetztMailsHolen() {
  Logger.log(JSON.stringify(mailImport_(30)));
}

/** Zum Testen von Hand: verarbeitet alles im Eingang. */
function jetztVerarbeiten() {
  Logger.log('Verarbeitet: ' + eingangVerarbeiten_(MAX_PRO_LAUF));
}

function eingangAnzahl_() {
  try {
    const it = DriveApp.getFolderById(P.getProperty('INBOX_ID')).getFiles();
    let n = 0;
    while (it.hasNext()) { const f = it.next(); if (MIME_OK.indexOf(f.getMimeType()) >= 0) n++; }
    return n;
  } catch (e) { return 0; }
}

function eingangVerarbeiten_(max) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(2000)) return 0;
  let n = 0;
  const start = Date.now();
  try {
    const it = DriveApp.getFolderById(P.getProperty('INBOX_ID')).getFiles();
    while (it.hasNext() && n < max && Date.now() - start < 270000) {
      const f = it.next();
      if (MIME_OK.indexOf(f.getMimeType()) < 0) continue;
      try {
        verarbeiteDatei_(f, {});
        P.deleteProperty('TRY_' + f.getId());
      } catch (err) {
        console.error('Fehler bei ' + f.getName() + ': ' + err);
        const versuche = Number(P.getProperty('TRY_' + f.getId()) || 0) + 1;
        P.setProperty('TRY_' + f.getId(), String(versuche));
        if (versuche >= 3) {
          fehlerBeleg_(f, err);
          P.deleteProperty('TRY_' + f.getId());
        }
      }
      n++;
    }
  } finally {
    lock.releaseLock();
  }
  return n;
}

/** Nach 3 Fehlversuchen: als "Fehler" ins Journal, damit es in der App sichtbar ist. */
function fehlerBeleg_(file, err) {
  const heute = Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyy-MM-dd');
  const b = grundBeleg_(heute);
  b.haendler = file.getName();
  b.status = 'fehler';
  b.fehler = String(err && err.message || err).slice(0, 300);
  b.fileId = file.getId();
  b.mime = file.getMimeType();
  ablegen_(file, b);
  speichern_(b);
}

function grundBeleg_(datum, typ) {
  return {
    id: Utilities.getUuid().replace(/-/g, '').slice(0, 12),
    typ: typ || 'rechnung',
    belegnr: typ === 'vertrag' ? naechsteVertragsnr_() : naechsteBelegnr_(String(datum).slice(0, 4), typ === 'schreiben' ? 'SV' : typ === 'garantie' ? 'GS' : typ === 'dokument' ? 'DK' : 'RE'),
    datum: datum, haendler: '', ort: '', summe: 0, waehrung: 'EUR', mwst: [], zahlungsart: '',
    rechnungsnr: '', kategorie: 'Sonstiges', positionen: [], steuer: '', arbeitskosten: 0,
    garantieBis: '', notiz: '', status: 'ok', fileId: '', mime: '', previewId: '',
    erfasst: new Date().toISOString(), quelle: 'drive'
  };
}

function fingerabdruck_(bytes) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, bytes).map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
}

function verarbeiteDatei_(file, extra) {
  const blob = file.getBlob();
  const hash = extra.hash || fingerabdruck_(blob.getBytes());
  const gleich = alle_().filter(x => x.hash === hash || (extra.clientId && x.clientId === extra.clientId))[0];
  if (gleich) { file.setTrashed(true); const k = JSON.parse(JSON.stringify(gleich)); k._duplikat = true; return k; }
  let mail = null;
  try { const d = file.getDescription() || ''; if (d.indexOf('MAIL|') === 0) { const t = d.split('|'); const force = t[t.length - 1] === 'FORCE'; mail = { von: t[1] || '', betreff: t.slice(2, force ? -1 : undefined).join('|'), bewusst: force }; } } catch (e) { }
  const ki = erkennen_(blob, mail);
  const heute = Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyy-MM-dd');
  const datum = /^\d{4}-\d{2}-\d{2}$/.test(ki.datum || '') ? ki.datum : heute;

  const b = grundBeleg_(datum, ['vertrag', 'schreiben', 'garantie', 'dokument'].indexOf(ki.belegtyp) >= 0 ? ki.belegtyp : 'rechnung');
  uebernehmeKi_(b, ki);
  b.fileId = file.getId();
  b.mime = file.getMimeType();
  b.quelle = mail ? 'mail' : (extra.quelle || 'drive');
  if (mail) b.mail = mail;

  b.hash = hash; if (extra.clientId) b.clientId = extra.clientId;
  const nachKi = alle_();               // nach der (langsamen) Erkennung erneut prüfen – parallele Uploads
  const zwischen = nachKi.filter(x => x.hash === hash || (b.clientId && x.clientId === b.clientId))[0];
  if (zwischen) { file.setTrashed(true); const k = JSON.parse(JSON.stringify(zwischen)); k._duplikat = true; return k; }
  const exakt = b.typ === 'rechnung' ? nachKi.filter(x => exaktDoppelt_(x, b))[0] : null;
  if (exakt) {                                   // gleiche Rechnung schon vorhanden → neue Datei verwerfen
    file.setTrashed(true);
    const kopie = JSON.parse(JSON.stringify(exakt)); kopie._duplikat = true;
    return kopie;
  }
  // Bestellbestätigung ↔ spätere Rechnung: nur einen Eintrag behalten (die Rechnung)
  const best = b.typ === 'rechnung' ? bestellPartner_(b, nachKi) : null;
  if (best && b.bestellung) {                    // Rechnung ist schon da → Bestätigung nicht nochmal ablegen
    file.setTrashed(true); const k = JSON.parse(JSON.stringify(best)); k._duplikat = true; return k;
  }
  duplikatPruefen_(b);
  ablegen_(file, b);
  if (best) { speichern_(b); doppeltEntfernen_(best, b); }
  if (b.typ === 'rechnung' && (ki.belegtyp === 'vertragsrechnung' || ki.belegtyp === 'abrechnung')) vertragVerknuepfen_(b, ki);
  vorgangZuordnen_(b, ki);
  if (b.typ === 'garantie') garantieVerknuepfen_(b);
  else if (b.typ === 'rechnung') offeneGarantienPruefen_(b);

  if (extra.preview) {
    try {
      const bytes = Utilities.base64Decode(String(extra.preview).split(',').pop());
      const pf = DriveApp.getFolderById(P.getProperty('PREVIEW_ID'))
        .createFile(Utilities.newBlob(bytes, 'image/jpeg', b.id + '.jpg'));
      b.previewId = pf.getId();
    } catch (e) { console.warn('Vorschau nicht gespeichert: ' + e); }
  }
  speichern_(b);
  thumbSpeichern_(b.id, extra.thumb || driveThumb_(file.getId()));
  return b;
}

function uebernehmeKi_(b, ki) {
  b.haendler = String(ki.haendler || 'Unbekannt').trim();
  b.ort = String(ki.ort || '').trim();
  b.rechnungsnr = String(ki.rechnungsnr || '').trim();
  b.summe = rund_(Number(ki.summe) || 0);
  b.waehrung = ki.waehrung || 'EUR';
  b.zahlungsart = ki.zahlungsart || '';
  if (ki.bestellbestaetigung) b.bestellung = true; else delete b.bestellung;
  b.mwst = (ki.mwst || []).map(m => ({ satz: Number(m.satz) || 0, betrag: rund_(Number(m.betrag) || 0) }));
  b.positionen = (ki.positionen || []).map(p => ({
    text: String(p.text || '').trim(),
    klartext: String(p.klartext || '').trim(),
    menge: Number(p.menge) || 1,
    betrag: rund_(Number(p.betrag) || 0),
    kategorie: KATEGORIEN.indexOf(p.kategorie) >= 0 ? p.kategorie : '',
    garantieMonate: Math.max(0, Math.round(Number(p.garantieMonate) || 0)),
    suchbegriffe: (p.suchbegriffe || []).map(String).slice(0, 15)
  }));
  b.kategorie = KATEGORIEN.indexOf(ki.kategorie) >= 0 ? ki.kategorie : 'Sonstiges';
  b.steuer = STEUER.indexOf(ki.steuer) >= 0 ? ki.steuer : '';
  b.arbeitskosten = rund_(Number(ki.arbeitskosten) || 0);

  // Gelernte Kontierungsregel (Händler → Kategorie) hat Vorrang
  const regel = regeln_()[haendlerKey_(b.haendler)];
  if (regel && KATEGORIEN.indexOf(regel) >= 0) {
    b.kategorie = regel;
    b.positionen.forEach(p => { if (!p.kategorie || p.kategorie === ki.kategorie) p.kategorie = regel; });
  }
  b.positionen.forEach(p => { if (!p.kategorie) p.kategorie = b.kategorie; });

  b.typ = ['vertrag', 'schreiben', 'garantie', 'dokument'].indexOf(ki.belegtyp) >= 0 ? ki.belegtyp : 'rechnung';
  if (b.typ === 'dokument') {
    const d = ki.dokument || {}, iso = x => /^\d{4}-\d{2}-\d{2}$/.test(x || '') ? x : '';
    b.dokument = {
      art: DOKUMENTARTEN.indexOf(d.art) >= 0 ? d.art : 'Sonstiges', titel: String(d.titel || '').trim(), aussteller: String(d.aussteller || b.haendler || '').trim(),
      inhaber: String(d.inhaber || '').trim(), nummer: String(d.nummer || '').trim(), ausgestellt: iso(d.ausgestellt), gueltigBis: iso(d.gueltigBis),
      kurzfassung: String(d.kurzfassung || '').trim(), betrag: rund_(Number(d.betrag) || 0), erinnerung: true
    };
    if (b.dokument.ausgestellt) b.datum = b.dokument.ausgestellt;
    b.summe = 0; b.positionen = []; b.garantieBis = ''; b.steuer = '';
    delete b.vertrag; delete b.abrechnung; delete b.schreiben; delete b.garantie;
    b.status = ki.unsicher ? 'pruefen' : 'ok';
    b.hinweis = ki.hinweis || '';
    return;
  }
  delete b.dokument;
  if (b.typ === 'garantie') {
    const g = ki.garantie || {}, iso = x => /^\d{4}-\d{2}-\d{2}$/.test(x || '') ? x : '';
    b.garantie = {
      produkt: String(g.produkt || '').trim(), hersteller: String(g.hersteller || b.haendler || '').trim(), modell: String(g.modell || '').trim(),
      seriennr: String(g.seriennr || '').trim(), kaufdatum: iso(g.kaufdatum), garantieMonate: Math.max(0, Math.round(Number(g.garantieMonate) || 0)),
      bedingungen: String(g.bedingungen || '').trim(), registriert: !!g.registriert
    };
    b.garantieBis = iso(g.garantieBis) || (b.garantie.kaufdatum && b.garantie.garantieMonate ? isoPlusMonate_(b.garantie.kaufdatum, b.garantie.garantieMonate) : '');
    if (b.garantie.kaufdatum) b.datum = b.garantie.kaufdatum;
    b.summe = 0; b.positionen = []; b.steuer = '';
    delete b.vertrag; delete b.abrechnung; delete b.schreiben;
    b.status = ki.unsicher || !b.garantieBis ? 'pruefen' : 'ok';
    b.hinweis = ki.hinweis || (!b.garantieBis ? 'Garantieende nicht erkennbar – bitte eintragen.' : '');
    return;
  }
  delete b.garantie;
  if (b.typ === 'schreiben') {
    const w = ki.schreiben || {}, iso = x => /^\d{4}-\d{2}-\d{2}$/.test(x || '') ? x : '';
    b.schreiben = {
      betreff: String(w.betreff || '').trim(), kurzfassung: String(w.kurzfassung || '').trim(),
      aktenzeichen: String(w.aktenzeichen || '').trim(), frist: iso(w.frist), fristArt: String(w.fristArt || '').trim(),
      betrag: rund_(Number(w.betrag) || 0), richtung: w.richtung === 'ausgang' ? 'ausgang' : 'eingang', erledigt: false
    };
    b.summe = b.schreiben.betrag;
    b.positionen = []; b.garantieBis = ''; b.steuer = b.steuer || '';
    delete b.vertrag; delete b.abrechnung;
    b.status = ki.unsicher ? 'pruefen' : 'ok';
    b.hinweis = ki.hinweis || '';
    return;
  }
  delete b.schreiben;
  if (b.typ === 'vertrag') {
    b.vertrag = vertragAusKi_(ki.vertrag || {}, b);
    if (b.vertrag.beitrag) b.summe = b.vertrag.beitrag;
    b.positionen.forEach(p => { p.garantieMonate = 0; });
    if (VERTRAGSARTEN[b.vertrag.art]) { b.kategorie = VERTRAGSARTEN[b.vertrag.art]; b.positionen.forEach(p => { p.kategorie = b.kategorie; }); }
  } else {
    delete b.vertrag;
    if (ki.belegtyp === 'vertragsrechnung' || ki.belegtyp === 'abrechnung') b.vertragsrechnung = true;
    if (ki.belegtyp === 'abrechnung') {
      const a = ki.abrechnung || {}, iso = x => /^\d{4}-\d{2}-\d{2}$/.test(x || '') ? x : '';
      b.abrechnung = {
        art: String(a.art || 'Nebenkosten'), zeitraumVon: iso(a.zeitraumVon), zeitraumBis: iso(a.zeitraumBis),
        gesamtkosten: rund_(Number(a.gesamtkosten) || 0), vorauszahlungen: rund_(Number(a.vorauszahlungen) || 0),
        ergebnis: rund_(Number(a.ergebnis) || Number(ki.summe) || 0), neuerAbschlag: rund_(Number(a.neuerAbschlag) || 0), abschlagAb: iso(a.abschlagAb)
      };
      b.summe = b.abrechnung.ergebnis;
      if (b.kategorie === 'Sonstiges') b.kategorie = 'Wohnen/Energie';
      b.positionen.forEach(p => { p.garantieMonate = 0; });
    } else delete b.abrechnung;
  }

  b.garantieBis = b.typ === 'vertrag' ? '' : garantieBis_(b);
  b.onlineKauf = b.typ === 'rechnung' && !b.abrechnung && !!ki.onlineKauf;
  b.rueckgabeBis = b.onlineKauf && b.datum ? isoPlusTage_(b.datum, Math.max(14, Math.round(Number(ki.rueckgabeTage) || 14))) : '';
  const posSumme = b.positionen.reduce((s, p) => s + p.betrag, 0);
  const unstimmig = b.summe > 0 && b.positionen.length && Math.abs(posSumme - b.summe) > Math.max(1, b.summe * 0.05);
  const sonder = b.typ === 'vertrag' || !!b.abrechnung;
  b.status = (ki.unsicher || (!b.summe && !b.abrechnung) || (unstimmig && !sonder)) ? 'pruefen' : 'ok';
  b.hinweis = ki.hinweis || (unstimmig && !sonder ? 'Summe der Positionen weicht vom Gesamtbetrag ab (Rabatt/Pfand?).' : '');
  if (b.typ === 'vertrag' && b.vertrag.annahmen) b.hinweis = (b.hinweis ? b.hinweis + ' ' : '') + 'Angenommen: ' + b.vertrag.annahmen;
}

/* ---------- Verträge ---------- */

function vertragAusKi_(v, b) {
  const iso = x => /^\d{4}-\d{2}-\d{2}$/.test(x || '') ? x : '';
  const art = VERTRAGSARTEN[v.art] ? v.art : 'Sonstiger Vertrag';
  const intervall = [0, 1, 3, 6, 12].indexOf(Number(v.intervallMonate)) >= 0 ? Number(v.intervallMonate) : 1;
  const verl = Number(v.verlaengerungMonate);
  return {
    art: art,
    vertragsnr: String(v.vertragsnr || '').trim(),
    kundennr: String(v.kundennr || '').trim(),
    tarif: String(v.tarif || '').trim(),
    beitrag: rund_(Number(v.beitrag) || Number(b.summe) || 0),
    intervallMonate: intervall,
    beginn: iso(v.beginn),
    mindestlaufzeitMonate: Math.max(0, Math.round(Number(v.mindestlaufzeitMonate) || 0)),
    ende: iso(v.ende),
    kuendigungsfristTage: Math.max(0, Math.round(Number(v.kuendigungsfristTage) || 0)),
    verlaengerungMonate: isNaN(verl) ? 0 : Math.round(verl),
    gekuendigtZum: '',
    erinnerung: true,
    annahmen: String(v.annahmen || '').trim()
  };
}

/** Hängt eine Vertragsrechnung (Handyrechnung, Abschlag, Beitrag) an den passenden Vertrag – oder legt ihn an. */
function vertragVerknuepfen_(b, ki) {
  const v = ki.vertrag || {};
  const nr = String(v.vertragsnr || '').replace(/\s/g, ''), kd = String(v.kundennr || '').replace(/\s/g, '');
  const key = haendlerKey_(b.haendler);
  const vertraege = alle_().filter(x => x.typ === 'vertrag' && x.vertrag);
  let treffer = vertraege.filter(x => (nr && x.vertrag.vertragsnr.replace(/\s/g, '') === nr) || (kd && x.vertrag.kundennr.replace(/\s/g, '') === kd))[0];
  if (!treffer) treffer = vertraege.filter(x => haendlerKey_(x.haendler) === key && (!v.art || x.vertrag.art === v.art))[0];
  if (treffer) {
    b.vertragId = treffer.id;
    if (VERTRAGSARTEN[treffer.vertrag.art]) b.kategorie = VERTRAGSARTEN[treffer.vertrag.art];
    // Neuer Abschlag aus der Jahresabrechnung → Vertrag aktualisieren
    if (b.abrechnung && b.abrechnung.neuerAbschlag && b.abrechnung.neuerAbschlag !== treffer.vertrag.beitrag) {
      b.hinweis = (b.hinweis ? b.hinweis + ' ' : '') + 'Abschlag bei ' + treffer.belegnr + ' von ' + treffer.vertrag.beitrag + ' € auf ' + b.abrechnung.neuerAbschlag + ' € angepasst.';
      treffer.vertrag.beitrag = b.abrechnung.neuerAbschlag; treffer.vertrag.intervallMonate = 1;
      treffer.summe = b.abrechnung.neuerAbschlag;
      speichern_(treffer);
    }
    speichern_(b);
    return;
  }
  // Abrechnung ohne bekannten Vertrag: nur bei Energie einen Vertrag anlegen, bei Nebenkosten nicht zwingend
  if (b.abrechnung && !b.abrechnung.neuerAbschlag) return;
  if (b.abrechnung) { v.beitrag = b.abrechnung.neuerAbschlag; v.intervallMonate = 1; if (!v.art) v.art = /neben|betrieb/i.test(b.abrechnung.art) ? 'Miete' : 'Strom'; if (v.art === 'Miete' && !v.tarif) v.tarif = 'Nebenkostenvorauszahlung'; }
  // Noch kein Vertrag bekannt → aus der Rechnung anlegen (ohne eigene Datei)
  const neu = grundBeleg_(b.datum, 'vertrag');
  neu.haendler = b.haendler; neu.ort = b.ort;
  neu.vertrag = vertragAusKi_(v, b);
  neu.summe = neu.vertrag.beitrag;
  neu.kategorie = VERTRAGSARTEN[neu.vertrag.art] || b.kategorie;
  neu.datum = neu.vertrag.beginn || b.datum;
  neu.status = 'pruefen';
  neu.hinweis = 'Aus einer Rechnung erkannt – bitte Laufzeit und Kündigungsfrist prüfen (oder den Vertrag selbst scannen).' +
    (neu.vertrag.annahmen ? ' Angenommen: ' + neu.vertrag.annahmen : '');
  neu.quelleBelegId = b.id;
  neu.quelle = 'auto';
  speichern_(neu);
  b.vertragId = neu.id;
  b.kategorie = neu.kategorie;
  speichern_(b);
}

function isoPlusTage_(iso, tage) {
  const d = new Date(iso + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + tage); return d.toISOString().slice(0, 10);
}
function isoPlusMonate_(iso, m) {
  const d = new Date(iso + 'T12:00:00Z'); const tag = d.getUTCDate();
  d.setUTCDate(1); d.setUTCMonth(d.getUTCMonth() + m);
  const letzter = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0)).getUTCDate();
  d.setUTCDate(Math.min(tag, letzter)); return d.toISOString().slice(0, 10);
}

/**
 * Termine eines Vertrags (gleiche Logik wie in der App):
 * ende = nächstes Laufzeitende, kuendigenBis = letzter Tag für die Kündigung,
 * jederzeit = nach Mindestlaufzeit mit kurzer Frist kündbar, auslaufend = endet ohne Kündigung.
 */
function vertragTermine_(v, heute) {
  if (!v) return {};
  if (v.gekuendigtZum) return { ende: v.gekuendigtZum, gekuendigt: true };
  const frist = Number(v.kuendigungsfristTage) || 0, verl = Number(v.verlaengerungMonate) || 0;
  let ende = v.ende || (v.beginn && v.mindestlaufzeitMonate ? isoPlusTage_(isoPlusMonate_(v.beginn, v.mindestlaufzeitMonate), -1) : '');
  if (verl < 0) return { ende: ende, auslaufend: true };
  if (!ende) return frist ? { ende: isoPlusTage_(heute, frist), kuendigenBis: heute, jederzeit: true } : {};
  let schritte = 0;
  while (verl > 0 && isoPlusTage_(ende, -frist) < heute && schritte++ < 600) ende = isoPlusMonate_(ende, verl);
  const bis = isoPlusTage_(ende, -frist);
  if (verl === 1 && bis >= heute) return { ende: ende, kuendigenBis: bis, jederzeit: true, monatlich: true };   // verlängert sich monatlich = praktisch jederzeit kündbar
  if (bis < heute) {               // Mindestlaufzeit vorbei, unbefristet: jederzeit mit Frist
    return { ende: isoPlusTage_(heute, frist), kuendigenBis: heute, jederzeit: true };
  }
  return { ende: ende, kuendigenBis: bis };
}

function garantieBis_(b) {
  const max = b.positionen.reduce((m, p) => Math.max(m, p.garantieMonate || 0), 0);
  if (!max || !b.datum) return '';
  const d = new Date(b.datum + 'T12:00:00');
  d.setMonth(d.getMonth() + max);
  return Utilities.formatDate(d, 'Europe/Berlin', 'yyyy-MM-dd');
}

function rund_(x) { return Math.round(x * 100) / 100; }

function haendlerKey_(h) {
  return String(h || '').toLowerCase().replace(/gmbh|ag|kg|e\.k\.|ohg|co\.?|&|\./g, ' ')
    .replace(/[^a-z0-9äöüß]+/g, ' ').trim().split(' ').slice(0, 2).join(' ');
}

/** SAP-artige Ablage: Archiv/JJJJ/MM/JJJJ-MM-TT_RE-JJJJ-00001_Händler_12,34EUR.ext */
function ablegen_(file, b) {
  if (b.typ === 'vertrag') return vertragAblegen_(file, b);
  if (b.typ === 'schreiben') return schreibenAblegen_(file, b);
  if (b.typ === 'garantie') return garantieAblegen_(file, b);
  if (b.typ === 'dokument') return dokumentAblegen_(file, b);
  const archiv = DriveApp.getFolderById(P.getProperty('ARCHIV_ID'));
  const jahr = unterordner_(archiv, b.datum.slice(0, 4));
  const monat = unterordner_(jahr, b.datum.slice(5, 7));
  const ext = (file.getName().match(/\.(\w{2,5})$/) || [, mimeExt_(file.getMimeType())])[1];
  const h = String(b.haendler || 'Beleg').replace(/[^\wäöüÄÖÜß\- ]+/g, '').trim().replace(/\s+/g, '-').slice(0, 40) || 'Beleg';
  const betrag = (Number(b.summe) || 0).toFixed(2).replace('.', ',');
  file.setName(b.datum + '_' + b.belegnr + '_' + h + '_' + betrag + 'EUR.' + ext);
  file.setDescription('Beleg ' + b.belegnr + ' · ' + b.kategorie + ' · ' +
    b.positionen.map(p => p.klartext || p.text).join(', ').slice(0, 400));
  if (!istIn_(file, monat)) file.moveTo(monat);
}

/** Verträge: Verträge/<Art>/<Anbieter>_<Art>_<Vertragsnr>_ab-<Beginn>.pdf */
function vertragAblegen_(file, b) {
  const v = b.vertrag || {};
  const root = DriveApp.getFolderById(P.getProperty('ROOT_FOLDER_ID'));
  const ordner = unterordner_(unterordner_(root, 'Verträge'), String(v.art || 'Sonstiger Vertrag').replace(/\//g, '-'));
  const ext = (file.getName().match(/\.(\w{2,5})$/) || [, mimeExt_(file.getMimeType())])[1];
  const sauber = x => String(x || '').replace(/[^\wäöüÄÖÜß\- ]+/g, '').trim().replace(/\s+/g, '-').slice(0, 40);
  const teile = [b.belegnr, sauber(b.haendler) || 'Vertrag', sauber(v.art), sauber(v.vertragsnr || v.kundennr), v.beginn ? 'ab-' + v.beginn : ''].filter(Boolean);
  file.setName(teile.join('_') + '.' + ext);
  file.setDescription('Vertrag ' + b.belegnr + ' · ' + v.art + ' · ' + (v.tarif || '') + ' · ' + (v.beitrag || 0) + ' € alle ' + (v.intervallMonate || 1) + ' Monat(e)');
  if (!istIn_(file, ordner)) file.moveTo(ordner);
}

/** Schriftverkehr/<Absender>/JJJJ-MM-TT_SV-JJJJ-00001_<Betreff>.pdf */
function schreibenAblegen_(file, b) {
  const w = b.schreiben || {};
  const root = DriveApp.getFolderById(P.getProperty('ROOT_FOLDER_ID'));
  const sauber = (x, n) => String(x || '').replace(/[^\wäöüÄÖÜß\- ]+/g, '').trim().replace(/\s+/g, '-').slice(0, n || 40);
  const ordner = unterordner_(unterordner_(root, 'Schriftverkehr'), sauber(b.haendler, 50) || 'Unbekannt');
  const ext = (file.getName().match(/\.(\w{2,5})$/) || [, mimeExt_(file.getMimeType())])[1];
  file.setName([b.datum, b.belegnr, sauber(w.betreff, 60) || 'Schreiben'].join('_') + '.' + ext);
  file.setDescription('Schreiben ' + b.belegnr + ' · ' + (w.betreff || '') + ' · ' + (w.kurzfassung || '').slice(0, 300));
  if (!istIn_(file, ordner)) file.moveTo(ordner);
}

/** Garantien/<Hersteller>/GS-JJJJ-00001_<Produkt>_<Seriennr>_bis-JJJJ-MM-TT.pdf */
function garantieAblegen_(file, b) {
  const g = b.garantie || {};
  const root = DriveApp.getFolderById(P.getProperty('ROOT_FOLDER_ID'));
  const sauber = (x, n) => String(x || '').replace(/[^\wäöüÄÖÜß\- ]+/g, '').trim().replace(/\s+/g, '-').slice(0, n || 40);
  const ordner = unterordner_(unterordner_(root, 'Garantien'), sauber(g.hersteller || b.haendler, 40) || 'Unbekannt');
  const ext = (file.getName().match(/\.(\w{2,5})$/) || [, mimeExt_(file.getMimeType())])[1];
  file.setName([b.belegnr, sauber(g.produkt || g.modell, 50) || 'Garantie', sauber(g.seriennr, 30), b.garantieBis ? 'bis-' + b.garantieBis : ''].filter(Boolean).join('_') + '.' + ext);
  file.setDescription('Garantieschein ' + b.belegnr + ' · ' + [g.hersteller, g.produkt, g.modell].filter(Boolean).join(' ') + (g.seriennr ? ' · SN ' + g.seriennr : '') + ' · bis ' + (b.garantieBis || '?'));
  if (!istIn_(file, ordner)) file.moveTo(ordner);
}

/** Dokumente/<Art>/JJJJ-MM-TT_DK-JJJJ-00001_<Titel>[_gueltig-bis-…].pdf */
function dokumentAblegen_(file, b) {
  const d = b.dokument || {};
  const root = DriveApp.getFolderById(P.getProperty('ROOT_FOLDER_ID'));
  const sauber = (x, n) => String(x || '').replace(/[^\wäöüÄÖÜß\- ]+/g, '').trim().replace(/\s+/g, '-').slice(0, n || 40);
  const ordner = unterordner_(unterordner_(root, 'Dokumente'), sauber(String(d.art || 'Sonstiges').replace(/\//g, '-'), 40) || 'Sonstiges');
  const ext = (file.getName().match(/\.(\w{2,5})$/) || [, mimeExt_(file.getMimeType())])[1];
  file.setName([b.datum, b.belegnr, sauber(d.titel || d.art, 60) || 'Dokument', sauber(d.inhaber, 25), d.gueltigBis ? 'gueltig-bis-' + d.gueltigBis : ''].filter(Boolean).join('_') + '.' + ext);
  file.setDescription('Dokument ' + b.belegnr + ' · ' + d.art + ' · ' + (d.titel || '') + (d.gueltigBis ? ' · gültig bis ' + d.gueltigBis : '') + ' · ' + (d.kurzfassung || '').slice(0, 300));
  if (!istIn_(file, ordner)) file.moveTo(ordner);
}

function wortTeile_(x) {
  return String(x || '').toLowerCase().replace(/[^a-z0-9äöüß]+/g, ' ').split(' ').filter(w => w.length >= 3 && !/^(und|der|die|das|mit|für|von|gmbh|inkl|stück|garantie)$/.test(w));
}

/** Bewertet, wie gut ein Garantieschein zu einer Rechnung passt (0 = gar nicht). */
function garantiePasst_(g, gb, r) {
  if (r.typ !== 'rechnung' || !r.positionen) return 0;
  const text = (r.haendler + ' ' + r.positionen.map(p => [p.text, p.klartext, (p.suchbegriffe || []).join(' ')].join(' ')).join(' ')).toLowerCase();
  const modell = wortTeile_(g.modell), produkt = wortTeile_(g.produkt), herst = wortTeile_(g.hersteller);
  let score = 0;
  modell.forEach(w => { if (text.indexOf(w) >= 0) score += 3; });
  produkt.forEach(w => { if (text.indexOf(w) >= 0) score += 1; });
  herst.forEach(w => { if (text.indexOf(w) >= 0) score += 1; });
  if (score < 2) return 0;                 // ohne Übereinstimmung im Text keine Zuordnung
  const kd = g.kaufdatum || gb.datum;
  if (kd && r.datum) {
    const tage = Math.abs((new Date(kd) - new Date(r.datum)) / 864e5);
    if (tage <= 3) score += 3; else if (tage <= 45) score += 1; else if (g.kaufdatum && tage > 120) score -= 4;
  }
  return score;
}

/** Garantieschein → passende Kaufrechnung suchen und deren Garantieende übernehmen. */
function garantieVerknuepfen_(b) {
  const kand = alle_().filter(r => r.typ === 'rechnung' && !r.garantieScheinId)
    .map(r => ({ r: r, s: garantiePasst_(b.garantie || {}, b, r) })).filter(x => x.s >= 3).sort((a, c) => c.s - a.s);
  if (!kand.length) return;
  garantieAnRechnung_(b, kand[0].r);
}

/** Neue Rechnung → gibt es schon einen Garantieschein ohne Rechnung, der dazu passt? */
function offeneGarantienPruefen_(r) {
  const offen = alle_().filter(b => b.typ === 'garantie' && !b.rechnungId)
    .map(b => ({ b: b, s: garantiePasst_(b.garantie || {}, b, r) })).filter(x => x.s >= 3).sort((a, c) => c.s - a.s);
  if (offen.length) garantieAnRechnung_(offen[0].b, r);
}

function garantieAnRechnung_(gs, r) {
  gs.rechnungId = r.id;
  r.garantieScheinId = gs.id;
  if (gs.garantieBis && (!r.garantieBis || gs.garantieBis > r.garantieBis)) {
    r.garantieBis = gs.garantieBis;
    r.hinweis = (r.hinweis ? r.hinweis + ' ' : '') + 'Garantie bis ' + datumDE_(gs.garantieBis) + ' laut Garantieschein ' + gs.belegnr + '.';
  }
  speichern_(r); speichern_(gs);
}

/** Gleicher Händler, gleiches Datum, gleicher Betrag → vermutlich doppelt (z. B. per Mail und als Foto). */
/** Exakt gleicher Beleg: gleiches Datum, gleicher Betrag, gleicher Händler und gleiche Rechnungsnr. bzw. gleiche Positionen. */
/** Passt eine Bestellbestätigung zu einer Rechnung (gleicher Händler, gleicher Betrag, max. 60 Tage auseinander)? */
function bestellPartner_(b, liste) {
  return liste.filter(x => x.id !== b.id && (x.typ || 'rechnung') === 'rechnung' && !!x.bestellung !== !!b.bestellung &&
    haendlerKey_(x.haendler).split(' ')[0] === haendlerKey_(b.haendler).split(' ')[0] && Math.abs((Number(x.summe) || 0) - (Number(b.summe) || 0)) < 0.01 &&
    Math.abs(new Date(x.datum) - new Date(b.datum)) <= 60 * 864e5)[0] || null;
}

function exaktDoppelt_(a, b) {
  const art = x => x.typ || 'rechnung';
  if (art(a) !== 'rechnung' || art(b) !== 'rechnung' || a.status === 'fehler' || b.status === 'fehler') return false;
  if (a.datum !== b.datum || Math.abs((Number(a.summe) || 0) - (Number(b.summe) || 0)) >= 0.01) return false;
  if (haendlerKey_(a.haendler) !== haendlerKey_(b.haendler)) return false;
  if (a.rechnungsnr && b.rechnungsnr) return a.rechnungsnr.replace(/\s/g, '') === b.rechnungsnr.replace(/\s/g, '');
  const sig = x => (x.positionen || []).map(p => String(p.text).toLowerCase().replace(/\s+/g, '') + ':' + (Number(p.betrag) || 0).toFixed(2)).sort().join('|');
  return sig(a) === sig(b);
}

/** Entfernt einen doppelten Beleg und übernimmt nützliche Angaben in den behaltenen. */
function doppeltEntfernen_(weg, bleibt) {
  ['vorgangId', 'vertragId', 'garantieScheinId', 'notiz', 'steuer', 'anleitung'].forEach(f => { if (weg[f] && !bleibt[f]) bleibt[f] = weg[f]; });
  if (weg.favorit) bleibt.favorit = true;
  if (weg.arbeitskosten && !bleibt.arbeitskosten) bleibt.arbeitskosten = weg.arbeitskosten;
  if (weg.garantieBis && (!bleibt.garantieBis || weg.garantieBis > bleibt.garantieBis)) bleibt.garantieBis = weg.garantieBis;
  if (bleibt.garantieScheinId) { const g = finde_(bleibt.garantieScheinId); if (g && g.rechnungId !== bleibt.id) { g.rechnungId = bleibt.id; speichern_(g); } }
  if (bleibt.duplikatVon === weg.id) { delete bleibt.duplikatVon; if (bleibt.status === 'pruefen' && /doppelt/i.test(bleibt.hinweis || '')) { bleibt.status = 'ok'; bleibt.hinweis = ''; } }
  speichern_(bleibt);
  try { if (weg.fileId && weg.fileId !== bleibt.fileId) DriveApp.getFileById(weg.fileId).setTrashed(true); } catch (e) { }
  try { if (weg.previewId) DriveApp.getFileById(weg.previewId).setTrashed(true); } catch (e) { }
  const d = db_();
  let r = zeile_(d.sh, weg.id); if (r > 0) d.sh.deleteRow(r);
  r = zeile_(d.th, weg.id); if (r > 0) d.th.deleteRow(r);
  alle_().filter(x => x.duplikatVon === weg.id).forEach(x => { x.duplikatVon = bleibt.id; speichern_(x); });
}

/** Sucht im ganzen Journal exakte Duplikate und entfernt sie (Datei → Drive-Papierkorb). */
function duplikateBereinigen_() {
  const gruppen = {};
  alle_().forEach(b => { if ((b.typ || 'rechnung') === 'rechnung') (gruppen[b.datum + '|' + (Number(b.summe) || 0).toFixed(2) + '|' + haendlerKey_(b.haendler)] = gruppen[b.datum + '|' + (Number(b.summe) || 0).toFixed(2) + '|' + haendlerKey_(b.haendler)] || []).push(b); });
  let n = 0;
  Object.keys(gruppen).forEach(k => {
    const l = gruppen[k].sort((a, c) => String(a.erfasst || '').localeCompare(String(c.erfasst || '')));
    const behalten = [];
    l.forEach(b => {
      const orig = behalten.filter(x => exaktDoppelt_(x, b))[0];
      if (orig) { doppeltEntfernen_(b, finde_(orig.id) || orig); n++; } else behalten.push(b);
    });
  });
  return n;
}

function duplikatPruefen_(b) {
  if (b.typ !== 'rechnung' || !b.summe) return;
  const key = haendlerKey_(b.haendler);
  const d = alle_().filter(x => x.id !== b.id && x.typ !== 'vertrag' && x.typ !== 'schreiben' && x.datum === b.datum &&
    Math.abs((Number(x.summe) || 0) - b.summe) < 0.01 && (haendlerKey_(x.haendler) === key || (b.rechnungsnr && x.rechnungsnr === b.rechnungsnr)))[0];
  if (d) {
    b.duplikatVon = d.id;
    b.status = 'pruefen';
    b.hinweis = 'Möglicherweise doppelt: ' + d.belegnr + ' (' + d.haendler + ', ' + d.summe + ' €). Wenn ja, diesen Beleg löschen.';
  }
}

function istIn_(file, folder) {
  const it = file.getParents();
  while (it.hasNext()) if (it.next().getId() === folder.getId()) return true;
  return false;
}

function mimeExt_(m) {
  return ({ 'application/pdf': 'pdf', 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'image/heic': 'heic', 'image/heif': 'heif' })[m] || 'bin';
}

/* ================================================================== */
/*  App-Aktionen                                                      */
/* ================================================================== */

function upload_(req) {
  if (!req.data) throw new Error('Keine Datei');
  const mime = req.mime || 'application/pdf';
  const bytes = Utilities.base64Decode(String(req.data).split(',').pop());
  const name = req.name || ('Scan_' + Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyyMMdd_HHmmss') + '.' + mimeExt_(mime));
  // Gleicher Upload schon da? (erneuter Versuch nach Verbindungsabbruch oder dieselbe Datei nochmal)
  const hash = fingerabdruck_(bytes);
  const schon = alle_().filter(x => (req.clientId && x.clientId === req.clientId) || x.hash === hash)[0];
  if (schon) { const k = ohneThumb_(schon); k._duplikat = true; return { ok: true, beleg: k }; }
  // Erst in _System anlegen, damit der 15-Minuten-Lauf die Datei nicht parallel greift
  const file = DriveApp.getFolderById(P.getProperty('SYS_ID')).createFile(Utilities.newBlob(bytes, mime, name));
  try {
    const b = verarbeiteDatei_(file, { thumb: req.thumb, preview: req.preview, quelle: 'app', hash: hash, clientId: req.clientId || '' });
    return { ok: true, beleg: ohneThumb_(b) };
  } catch (err) {
    // Datei in den Eingang legen, der Auslöser versucht es automatisch erneut.
    try { file.moveTo(DriveApp.getFolderById(P.getProperty('INBOX_ID'))); } catch (e) { }
    return { ok: false, imEingang: true, error: 'Hochgeladen, Erkennung fehlgeschlagen (' + (err.message || err) + '). Wird automatisch erneut versucht.' };
  }
}

function aktualisieren_(neu, lernen) {
  const alt = finde_(neu && neu.id);
  if (!alt) throw new Error('Beleg nicht gefunden');
  const felder = ['datum', 'haendler', 'ort', 'summe', 'kategorie', 'steuer', 'arbeitskosten', 'garantieBis', 'notiz', 'positionen', 'rechnungsnr', 'zahlungsart', 'favorit', 'typ', 'vertrag', 'vertragId', 'schreiben', 'vorgangId', 'garantie', 'rechnungId', 'behalten', 'rueckgabeBis', 'onlineKauf', 'anleitung', 'dokument'];
  const rechnungAlt = alt.rechnungId;
  const datumAlt = alt.datum, haendlerAlt = alt.haendler, summeAlt = alt.summe, typAlt = alt.typ, vAlt = JSON.stringify(alt.vertrag || {});
  if (neu.typ === 'vertrag' && !neu.vertrag && !alt.vertrag) neu.vertrag = vertragAusKi_({}, alt);
  felder.forEach(f => { if (neu[f] !== undefined) alt[f] = neu[f]; });
  alt.summe = rund_(Number(alt.summe) || 0);
  if (alt.status !== 'fehler') alt.status = 'ok';
  alt.hinweis = '';
  alt.geaendert = new Date().toISOString();

  if (lernen && alt.haendler && alt.kategorie) {
    const r = regeln_();
    r[haendlerKey_(alt.haendler)] = alt.kategorie;
    P.setProperty('RULES', JSON.stringify(r));
  }
  if (neu.neuerVorgang) {
    const vg = vorgangSpeichern_({ titel: String(neu.neuerVorgang).slice(0, 120), absender: alt.haendler, vertragId: alt.vertragId || '' });
    alt.vorgangId = vg.id;
  }
  if (alt.typ === 'dokument') {
    if (!alt.dokument) alt.dokument = { art: 'Sonstiges', titel: alt.haendler, aussteller: alt.haendler, inhaber: '', nummer: '', ausgestellt: alt.datum, gueltigBis: '', kurzfassung: '', betrag: 0, erinnerung: true };
    alt.summe = 0;
    if (typAlt !== 'dokument' && !/^DK-/.test(alt.belegnr || '')) alt.belegnr = naechsteBelegnr_(String(alt.datum).slice(0, 4), 'DK');
  }
  if (alt.typ === 'garantie') {
    if (!alt.garantie) alt.garantie = { produkt: '', hersteller: alt.haendler, modell: '', seriennr: '', kaufdatum: alt.datum, garantieMonate: 0, bedingungen: '' };
    alt.summe = 0;
    if (typAlt !== 'garantie' && !/^GS-/.test(alt.belegnr || '')) alt.belegnr = naechsteBelegnr_(String(alt.datum).slice(0, 4), 'GS');
    if (rechnungAlt && rechnungAlt !== alt.rechnungId) { const o = finde_(rechnungAlt); if (o && o.garantieScheinId === alt.id) { delete o.garantieScheinId; o.garantieBis = garantieBis_(o); speichern_(o); } }
    if (alt.rechnungId) { const r = finde_(alt.rechnungId); if (r) { speichern_(alt); garantieAnRechnung_(alt, r); } }
  }
  if (alt.typ === 'schreiben') {
    if (!alt.schreiben) alt.schreiben = { betreff: alt.haendler, kurzfassung: '', aktenzeichen: '', frist: '', fristArt: '', betrag: 0, richtung: 'eingang', erledigt: false };
    alt.summe = rund_(Number(alt.schreiben.betrag) || 0);
    if (typAlt !== 'schreiben' && !/^SV-/.test(alt.belegnr || '')) alt.belegnr = naechsteBelegnr_(String(alt.datum).slice(0, 4), 'SV');
    delete alt.vertrag;
  } else if (typAlt === 'schreiben' && alt.typ === 'rechnung' && /^SV-/.test(alt.belegnr || '')) alt.belegnr = naechsteBelegnr_(String(alt.datum).slice(0, 4));
  if (alt.typ === 'vertrag' && alt.vertrag) {
    if (JSON.stringify(alt.vertrag) !== vAlt) { delete alt.vertrag.mail30; delete alt.vertrag.mail7; }
    if (alt.vertrag.beitrag) alt.summe = rund_(Number(alt.vertrag.beitrag) || 0);
    if (typAlt !== 'vertrag' && /^RE-/.test(alt.belegnr || '')) alt.belegnr = naechsteVertragsnr_();
  }
  if (alt.vorgangId) vorgangBeruehrt_(alt.vorgangId);
  if (alt.fileId && (datumAlt !== alt.datum || haendlerAlt !== alt.haendler || summeAlt !== alt.summe || typAlt !== alt.typ || JSON.stringify(alt.vertrag || {}) !== vAlt || alt.typ === 'schreiben' || alt.typ === 'garantie' || alt.typ === 'dokument')) {
    try { ablegen_(DriveApp.getFileById(alt.fileId), alt); } catch (e) { console.warn(e); }
  }
  speichern_(alt);
  return alt;
}

function neuErkennen_(id) {
  const b = finde_(id);
  if (!b || !b.fileId) throw new Error('Beleg/Datei nicht gefunden');
  const file = DriveApp.getFileById(b.fileId);
  const ki = erkennen_(file.getBlob());
  const behalten = { id: b.id, belegnr: b.belegnr, fileId: b.fileId, mime: b.mime, previewId: b.previewId, erfasst: b.erfasst, quelle: b.quelle, notiz: b.notiz, favorit: b.favorit, mail: b.mail, vorgangId: b.vorgangId };
  if (/^\d{4}-\d{2}-\d{2}$/.test(ki.datum || '')) b.datum = ki.datum;
  uebernehmeKi_(b, ki);
  Object.keys(behalten).forEach(k => { b[k] = behalten[k]; });
  if (b.typ === 'vertrag' && !/^VT-/.test(b.belegnr)) b.belegnr = naechsteVertragsnr_();
  if (b.typ === 'schreiben' && !/^SV-/.test(b.belegnr)) b.belegnr = naechsteBelegnr_(String(b.datum).slice(0, 4), 'SV');
  if (b.typ === 'garantie' && !/^GS-/.test(b.belegnr)) b.belegnr = naechsteBelegnr_(String(b.datum).slice(0, 4), 'GS');
  if (b.typ === 'dokument' && !/^DK-/.test(b.belegnr)) b.belegnr = naechsteBelegnr_(String(b.datum).slice(0, 4), 'DK');
  if (b.typ === 'garantie' && !b.rechnungId) { ablegen_(file, b); speichern_(b); garantieVerknuepfen_(b); return finde_(b.id); }
  if (!b.vorgangId) vorgangZuordnen_(b, ki);
  delete b.fehler;
  if (b.typ === 'rechnung' && (ki.belegtyp === 'vertragsrechnung' || ki.belegtyp === 'abrechnung') && !b.vertragId) { ablegen_(file, b); vertragVerknuepfen_(b, ki); return finde_(b.id); }
  ablegen_(file, b);
  speichern_(b);
  return b;
}

function loeschen_(id) {
  const b = finde_(id);
  const d = db_();
  if (b) {
    try { if (b.fileId) DriveApp.getFileById(b.fileId).setTrashed(true); } catch (e) { }
    try { if (b.previewId) DriveApp.getFileById(b.previewId).setTrashed(true); } catch (e) { }
  }
  let r = zeile_(d.sh, id); if (r > 0) d.sh.deleteRow(r);
  r = zeile_(d.th, id); if (r > 0) d.th.deleteRow(r);
  if (b && b.typ === 'garantie' && b.rechnungId) { const r = finde_(b.rechnungId); if (r) { delete r.garantieScheinId; r.garantieBis = garantieBis_(r); speichern_(r); } }
  if (b && b.typ === 'rechnung' && b.garantieScheinId) { const g = finde_(b.garantieScheinId); if (g) { delete g.rechnungId; speichern_(g); } }
  if (b && b.typ === 'vertrag') alle_().filter(x => x.vertragId === id).forEach(x => { delete x.vertragId; speichern_(x); });
}

/* ================================================================== */
/*  Garantie-Erinnerung                                               */
/* ================================================================== */

function garantieErinnerung() {
  if (P.getProperty('MAIL_REMINDER') !== 'true') return;
  try { vertragsErinnerung_(); } catch (e) { console.error('Vertragserinnerung: ' + e); }
  try { fristErinnerung_(); } catch (e) { console.error('Fristerinnerung: ' + e); }
  try { rueckgabeErinnerung_(); } catch (e) { console.error('Rückgabeerinnerung: ' + e); }
  try { dokumentErinnerung_(); } catch (e) { console.error('Dokumenterinnerung: ' + e); }
  try { duplikateBereinigen_(); } catch (e) { console.error('Duplikate: ' + e); }
  const heute = new Date();
  const grenze = new Date(heute.getTime() + 30 * 864e5);
  const fmt = d => Utilities.formatDate(d, 'Europe/Berlin', 'yyyy-MM-dd');
  const liste = [];
  alle_().forEach(b => {
    if (!b.garantieBis || b.garantieMail === b.garantieBis) return;
    if (b.typ === 'garantie' && b.rechnungId) return;        // läuft über die verknüpfte Rechnung
    if (b.garantieBis >= fmt(heute) && b.garantieBis <= fmt(grenze)) {
      liste.push(b);
      b.garantieMail = b.garantieBis;
      speichern_(b);
    }
  });
  if (!liste.length) return;
  const zeilen = liste.map(b => '• ' + (b.typ === 'garantie' ? 'Garantieschein ' + [b.garantie.hersteller, b.garantie.produkt, b.garantie.modell].filter(Boolean).join(' ') + (b.garantie.seriennr ? ' (SN ' + b.garantie.seriennr + ')' : '') :
    b.haendler + ' (' + b.datum + ', ' + b.summe.toFixed(2).replace('.', ',') + ' €): ' + b.positionen.filter(p => p.garantieMonate).map(p => p.klartext || p.text).join(', ')) + ' – endet am ' + datumDE_(b.garantieBis) +
    (b.fileId ? '\n  Beleg: https://drive.google.com/file/d/' + b.fileId + '/view' : ''));
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
    'Belege: ' + liste.length + ' Garantie(n) laufen in den nächsten 30 Tagen ab',
    'Diese Gewährleistungen/Garantien enden bald:\n\n' + zeilen.join('\n\n') +
    '\n\nFalls etwas defekt ist: jetzt reklamieren.\n\n– Deine Rechnungsablage');
}

/** Mail 30 und 7 Tage vor Ablauf der Kündigungsfrist bzw. vor Vertragsende (auslaufende Verträge). */
function vertragsErinnerung_() {
  const heute = Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyy-MM-dd');
  const tageBis = iso => Math.round((new Date(iso + 'T12:00:00Z') - new Date(heute + 'T12:00:00Z')) / 864e5);
  const zeilen = [];
  alle_().forEach(b => {
    const v = b.vertrag;
    if (b.typ !== 'vertrag' || !v || v.erinnerung === false || v.gekuendigtZum) return;
    const t = vertragTermine_(v, heute);
    if (t.jederzeit) return;
    const stichtag = t.auslaufend ? t.ende : t.kuendigenBis;
    if (!stichtag) return;
    const tage = tageBis(stichtag);
    if (tage < 0 || tage > 30) return;
    const stufe = tage <= 7 ? 'mail7' : 'mail30';
    if (v[stufe] === stichtag) return;
    v[stufe] = stichtag;
    if (stufe === 'mail7') v.mail30 = stichtag;
    speichern_(b);
    zeilen.push('• ' + b.haendler + ' – ' + v.art + (v.tarif ? ' (' + v.tarif + ')' : '') + ', ' + (v.beitrag || 0).toFixed(2).replace('.', ',') + ' € ' + intervallText_(v.intervallMonate) +
      (t.auslaufend ? '\n  Läuft am ' + datumDE_(t.ende) + ' aus (in ' + tage + ' Tagen).'
        : '\n  Kündigen bis spätestens ' + datumDE_(t.kuendigenBis) + ' (in ' + tage + ' Tagen), sonst Verlängerung bis ' + datumDE_(isoPlusMonate_(t.ende, Number(v.verlaengerungMonate) || 12)) + '.') +
      (v.vertragsnr ? '\n  Vertragsnr.: ' + v.vertragsnr : '') + (v.kundennr ? ' · Kundennr.: ' + v.kundennr : '') +
      (b.fileId ? '\n  Vertrag: https://drive.google.com/file/d/' + b.fileId + '/view' : ''));
  });
  if (!zeilen.length) return;
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
    'Belege: ' + zeilen.length + ' Vertrag/Verträge – Kündigungsfrist läuft ab',
    'Bei diesen Verträgen endet bald die Kündigungsfrist bzw. die Laufzeit:\n\n' + zeilen.join('\n\n') +
    '\n\nFristen wurden aus den Unterlagen gelesen oder angenommen – im Zweifel im Vertrag nachsehen.\n\n– Deine Rechnungsablage');
}

/** Dokumente mit Ablaufdatum (Ausweis, Pass, Führerschein, HU …): Mail 90 und 30 Tage vorher. */
function dokumentErinnerung_() {
  const heute = Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyy-MM-dd');
  const zeilen = [];
  alle_().forEach(b => {
    const d = b.dokument;
    if (b.typ !== 'dokument' || !d || !d.gueltigBis || d.erinnerung === false) return;
    const t = Math.round((new Date(d.gueltigBis + 'T12:00:00Z') - new Date(heute + 'T12:00:00Z')) / 864e5);
    if (t < 0 || t > 90) return;
    const stufe = t <= 30 ? 'mail30' : 'mail90';
    if (d[stufe] === d.gueltigBis) return;
    d[stufe] = d.gueltigBis; if (stufe === 'mail30') d.mail90 = d.gueltigBis;
    speichern_(b);
    zeilen.push('• ' + (d.titel || d.art) + (d.inhaber ? ' (' + d.inhaber + ')' : '') + ' – gültig bis ' + datumDE_(d.gueltigBis) + ' (in ' + t + ' Tagen)' +
      (b.fileId ? '\n  Dokument: https://drive.google.com/file/d/' + b.fileId + '/view' : ''));
  });
  if (!zeilen.length) return;
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Belege: ' + zeilen.length + ' Dokument(e) laufen bald ab',
    'Diese Dokumente laufen bald ab – an Verlängerung bzw. neuen Termin denken (Ausweis/Pass: Bearbeitung dauert oft mehrere Wochen):\n\n' + zeilen.join('\n\n') + '\n\n– Deine Rechnungsablage');
}

/** Online-Käufe: Mail 3 Tage bevor die Widerrufs-/Rückgabefrist endet (außer „behalten“). */
function rueckgabeErinnerung_() {
  const heute = Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyy-MM-dd');
  const zeilen = [];
  alle_().forEach(b => {
    if (!b.rueckgabeBis || b.behalten || b.rueckgabeMail === b.rueckgabeBis) return;
    const t = Math.round((new Date(b.rueckgabeBis + 'T12:00:00Z') - new Date(heute + 'T12:00:00Z')) / 864e5);
    if (t < 0 || t > 3) return;
    b.rueckgabeMail = b.rueckgabeBis; speichern_(b);
    zeilen.push('• ' + b.haendler + ' (' + datumDE_(b.datum) + ', ' + (b.summe || 0).toFixed(2).replace('.', ',') + ' €): ' +
      (b.positionen || []).filter(p => p.betrag > 0).map(p => p.klartext || p.text).slice(0, 4).join(', ') + '\n  Rückgabe bis ' + datumDE_(b.rueckgabeBis) + ' (in ' + t + ' Tagen)');
  });
  if (!zeilen.length) return;
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Belege: Rückgabefrist endet bald (' + zeilen.length + ')',
    'Falls du etwas zurückschicken willst – diese Fristen enden bald (gerechnet ab Rechnungsdatum, ab Lieferung oft etwas länger):\n\n' + zeilen.join('\n\n') +
    '\n\nIn der App beim Beleg auf „Behalten“ tippen, dann kommt keine Erinnerung mehr.\n\n– Deine Rechnungsablage');
}

/* ================================================================== */
/*  Extras: Fragen, Steuerpaket, Abo → Vertrag, Bedienungsanleitung    */
/* ================================================================== */

function frage_(q) {
  if (!q.trim()) return { ok: true, antwort: '', ids: [] };
  const heute = Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyy-MM-dd');
  const zeilen = alle_().map(b => {
    const t = [b.id, b.typ || 'rechnung', b.datum, b.haendler, (Number(b.summe) || 0).toFixed(2), b.kategorie];
    if (b.typ === 'vertrag' && b.vertrag) t.push('Vertrag ' + b.vertrag.art + ' ' + (b.vertrag.tarif || '') + ' ' + b.vertrag.beitrag + '€/' + (b.vertrag.intervallMonate || 1) + 'M' + (b.vertrag.gekuendigtZum ? ' gekündigt ' + b.vertrag.gekuendigtZum : ''));
    else if (b.typ === 'schreiben' && b.schreiben) t.push('Schreiben: ' + b.schreiben.betreff + ' – ' + (b.schreiben.kurzfassung || '').slice(0, 160));
    else if (b.typ === 'dokument' && b.dokument) t.push('Dokument ' + b.dokument.art + ': ' + b.dokument.titel + (b.dokument.inhaber ? ' (' + b.dokument.inhaber + ')' : '') + (b.dokument.gueltigBis ? ' gültig bis ' + b.dokument.gueltigBis : '') + (b.dokument.betrag ? ' Betrag ' + b.dokument.betrag : ''));
    else if (b.typ === 'garantie' && b.garantie) t.push('Garantieschein ' + [b.garantie.hersteller, b.garantie.produkt, b.garantie.modell].join(' ') + ' bis ' + b.garantieBis);
    else t.push((b.positionen || []).map(p => (p.klartext || p.text) + ':' + p.betrag).join('; ').slice(0, 500) + (b.garantieBis ? ' | Garantie bis ' + b.garantieBis : '') + (b.abrechnung ? ' | Abrechnung ' + b.abrechnung.art : '') + (b.steuer ? ' | Steuer ' + b.steuer : ''));
    return t.join('|');
  });
  const prompt = 'Heute ist ' + heute + '. Hier sind alle Belege des Nutzers, eine Zeile pro Beleg (id|typ|datum|händler|betrag €|kategorie|details). ' +
    'Beantworte seine Frage kurz und konkret auf Deutsch (höchstens 5 Sätze, Beträge mit €, Datum TT.MM.JJJJ). Rechne Summen sorgfältig nur über die passenden Belege; Verträge, Schreiben, Dokumente und Garantiescheine sind keine Ausgaben. ' +
    'Wenn die Daten die Frage nicht beantworten, sag das ehrlich. Gib in ids die relevanten Belege an (höchstens 25).\n\nFrage: ' + q + '\n\n' + zeilen.join('\n').slice(0, 600000);
  const schema = { type: 'OBJECT', properties: { antwort: { type: 'STRING' }, ids: { type: 'ARRAY', items: { type: 'STRING' } } }, required: ['antwort'] };
  const r = jsonAus_(gemini_({ contents: [{ role: 'user', parts: [{ text: prompt }] }], generationConfig: { temperature: 0.1, responseMimeType: 'application/json', responseSchema: schema } }, true));
  return { ok: true, antwort: r.antwort || '', ids: r.ids || [] };
}

/** Steuer/<Jahr>/: Übersicht als PDF + alle markierten Belege als ZIP. */
function steuerpaket_(jahr) {
  const belege = alle_().filter(b => b.steuer && String(b.datum || '').indexOf(jahr) === 0).sort((a, c) => a.datum.localeCompare(c.datum));
  if (!belege.length) return { ok: false, error: 'Keine steuerrelevanten Belege für ' + jahr + ' markiert.' };
  const root = DriveApp.getFolderById(P.getProperty('ROOT_FOLDER_ID'));
  const ordner = unterordner_(unterordner_(root, 'Steuer'), jahr);
  const art = { '35a': '§35a Handwerker/haushaltsnahe Dienstleistungen', arbeitsmittel: 'Arbeitsmittel (Beruf)', studium: 'Studium/Fortbildung' };
  const eur = x => (Number(x) || 0).toFixed(2).replace('.', ',') + ' €';
  let html = '<html><head><meta charset="utf-8"><style>body{font-family:Arial,sans-serif;font-size:10pt}table{border-collapse:collapse;width:100%;margin-bottom:14px}td,th{border-bottom:1px solid #ccc;padding:4px 6px;text-align:left}th{background:#eef7f1}.r{text-align:right}h2{color:#1c9a5a;margin:16px 0 6px}</style></head><body>' +
    '<h1>Steuerbelege ' + jahr + '</h1><p>Erstellt am ' + new Date().toLocaleDateString('de-DE') + ' · ' + belege.length + ' Belege · Vorschläge der KI, bitte prüfen (keine Steuerberatung).</p>';
  Object.keys(art).forEach(k => {
    const l = belege.filter(b => b.steuer === k); if (!l.length) return;
    const sum = l.reduce((s, b) => s + (Number(b.summe) || 0), 0), ak = l.reduce((s, b) => s + (Number(b.arbeitskosten) || 0), 0);
    html += '<h2>' + art[k] + '</h2><table><tr><th>Datum</th><th>Beleg</th><th>Händler</th><th>Leistung</th><th class="r">Betrag</th>' + (k === '35a' ? '<th class="r">Arbeitskosten</th>' : '') + '</tr>' +
      l.map(b => '<tr><td>' + datumDE_(b.datum) + '</td><td>' + b.belegnr + '</td><td>' + escHtml_(b.haendler) + '</td><td>' + escHtml_((b.positionen || []).map(p => p.klartext || p.text).slice(0, 3).join(', ') || (b.abrechnung ? b.abrechnung.art : '')) + '</td><td class="r">' + eur(b.summe) + '</td>' + (k === '35a' ? '<td class="r">' + eur(b.arbeitskosten) + '</td>' : '') + '</tr>').join('') +
      '<tr><th colspan="4">Summe</th><th class="r">' + eur(sum) + '</th>' + (k === '35a' ? '<th class="r">' + eur(ak) + '</th>' : '') + '</tr></table>';
  });
  html += '</body></html>';
  const pdf = Utilities.newBlob(html, 'text/html', 'x.html').getAs('application/pdf').setName('Steuerbelege_' + jahr + '_Uebersicht.pdf');
  const blobs = [pdf.copyBlob().setName('00_Uebersicht_' + jahr + '.pdf')];
  belege.forEach((b, i) => {
    if (!b.fileId) return;
    try {
      const f = DriveApp.getFileById(b.fileId), ext = (f.getName().match(/\.(\w{2,5})$/) || [, 'pdf'])[1];
      blobs.push(f.getBlob().setName(('0' + (i + 1)).slice(-2) + '_' + b.steuer + '_' + b.datum + '_' + String(b.haendler).replace(/[^\wäöüÄÖÜß\- ]+/g, '').slice(0, 30) + '.' + ext));
    } catch (e) { }
  });
  const zip = Utilities.zip(blobs, 'Steuerbelege_' + jahr + '.zip');
  ['Steuerbelege_' + jahr + '_Uebersicht.pdf', 'Steuerbelege_' + jahr + '.zip'].forEach(n => { const it = ordner.getFilesByName(n); while (it.hasNext()) it.next().setTrashed(true); });
  const pf = ordner.createFile(pdf), zf = ordner.createFile(zip);
  return { ok: true, anzahl: belege.length, pdf: pf.getUrl(), zip: zf.getUrl(), ordner: ordner.getUrl() };
}

/** Abo-Finder: Vertrag aus wiederkehrenden Rechnungen anlegen und die Rechnungen verknüpfen. */
function vertragNeu_(d) {
  const beginn = /^\d{4}-\d{2}-\d{2}$/.test(d.beginn || '') ? d.beginn : Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyy-MM-dd');
  const b = grundBeleg_(beginn, 'vertrag');
  b.haendler = String(d.haendler || 'Abo').trim();
  b.vertrag = vertragAusKi_({ art: d.art, beitrag: d.beitrag, intervallMonate: d.intervallMonate, beginn: beginn, kuendigungsfristTage: 30, verlaengerungMonate: 0,
    annahmen: 'Laufzeit und Frist unbekannt (aus Rechnungen erkannt).' }, b);
  b.summe = b.vertrag.beitrag;
  b.kategorie = VERTRAGSARTEN[b.vertrag.art] || d.kategorie || 'Sonstiges';
  b.status = 'pruefen'; b.quelle = 'auto';
  b.hinweis = 'Vom Abo-Finder aus wiederkehrenden Rechnungen angelegt – Laufzeit und Kündigungsfrist bitte prüfen.';
  speichern_(b);
  (d.rechnungIds || []).forEach(id => { const r = finde_(id); if (r && !r.vertragId) { r.vertragId = b.id; speichern_(r); } });
  return b;
}

/** Sucht per Google-Suche (Gemini) die offizielle Bedienungsanleitung und merkt sich den Link. */
function anleitungSuchen_(id) {
  const b = finde_(id);
  if (!b) throw new Error('Beleg nicht gefunden');
  let produkt = '';
  if (b.typ === 'garantie' && b.garantie) produkt = [b.garantie.hersteller, b.garantie.modell, b.garantie.produkt].filter(Boolean).join(' ');
  else {
    const p = (b.positionen || []).filter(x => x.garantieMonate > 0 || x.betrag >= 30).sort((a, c) => c.betrag - a.betrag)[0] || (b.positionen || [])[0];
    produkt = p ? p.text + ' (' + (p.klartext || '') + ')' : b.haendler;
  }
  const prompt = 'Finde die offizielle Bedienungsanleitung (am besten als PDF beim Hersteller) oder die offizielle Support-/Downloadseite für dieses Produkt: "' + produkt + '". ' +
    'Antworte nur mit JSON: {"url": "...", "titel": "...", "produkt": "Hersteller Modell"}. Keine erfundenen Links – wenn nichts Offizielles zu finden ist, nimm die Support-Seite des Herstellers.';
  const res = gemini_({ contents: [{ role: 'user', parts: [{ text: prompt }] }], tools: [{ google_search: {} }], generationConfig: { temperature: 0 } }, false);
  let r = {};
  try { r = jsonAus_(res); } catch (e) { const m = String(res).match(/https?:\/\/[^\s"')]+/); r = { url: m ? m[0] : '', titel: 'Bedienungsanleitung' }; }
  if (!r.url) throw new Error('Keine Anleitung gefunden');
  b.anleitung = { url: r.url, titel: r.titel || 'Bedienungsanleitung', produkt: r.produkt || produkt, gesucht: new Date().toISOString() };
  speichern_(b);
  return b;
}

/** Fristen aus Schreiben (Widerspruch, Zahlung, Rückmeldung): Mail 7 Tage und 1 Tag vorher. */
function fristErinnerung_() {
  const heute = Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyy-MM-dd');
  const tageBis = iso => Math.round((new Date(iso + 'T12:00:00Z') - new Date(heute + 'T12:00:00Z')) / 864e5);
  const vg = {}; vorgaenge_().forEach(v => { vg[v.id] = v; });
  const zeilen = [];
  alle_().forEach(b => {
    const w = b.schreiben;
    if (b.typ !== 'schreiben' || !w || !w.frist || w.erledigt) return;
    if (b.vorgangId && vg[b.vorgangId] && vg[b.vorgangId].status === 'erledigt') return;
    const t = tageBis(w.frist);
    if (t < 0 || t > 7) return;
    const stufe = t <= 1 ? 'mail1' : 'mail7';
    if (w[stufe] === w.frist) return;
    w[stufe] = w.frist; if (stufe === 'mail1') w.mail7 = w.frist;
    speichern_(b);
    zeilen.push('• ' + (w.fristArt || 'Frist') + ' bis ' + datumDE_(w.frist) + (t === 0 ? ' (HEUTE)' : ' (in ' + t + ' Tag' + (t === 1 ? '' : 'en') + ')') +
      '\n  ' + b.haendler + ': ' + (w.betreff || '') + (w.betrag ? ' – ' + w.betrag.toFixed(2).replace('.', ',') + ' €' : '') +
      (b.vorgangId && vg[b.vorgangId] ? '\n  Vorgang: ' + vg[b.vorgangId].titel : '') +
      (b.fileId ? '\n  Schreiben: https://drive.google.com/file/d/' + b.fileId + '/view' : ''));
  });
  if (!zeilen.length) return;
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Belege: ' + zeilen.length + ' Frist(en) aus deinem Schriftverkehr',
    'Diese Fristen laufen bald ab:\n\n' + zeilen.join('\n\n') + '\n\nIn der App unter Ablage → Vorgänge als erledigt markieren, dann kommt keine Erinnerung mehr.\n\n– Deine Rechnungsablage');
}

/* ================================================================== */
/*  Vorgänge (digitale Akten)                                         */
/* ================================================================== */

function vorgangsBlatt_() {
  const ss = SpreadsheetApp.openById(P.getProperty('DB_ID'));
  let sh = ss.getSheetByName('Vorgaenge');
  if (!sh) {
    sh = ss.insertSheet('Vorgaenge');
    sh.getRange(1, 1, 1, 5).setValues([['id', 'nr', 'titel', 'status', 'json']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function vorgaenge_() {
  const sh = vorgangsBlatt_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 5, n, 1).getValues().map(r => { try { return JSON.parse(r[0]); } catch (e) { return null; } }).filter(Boolean);
}

function vorgangSpeichern_(v) {
  const sh = vorgangsBlatt_();
  let alt = v.id ? vorgaenge_().filter(x => x.id === v.id)[0] : null;
  if (!alt) {
    const lock = LockService.getUserLock(); lock.waitLock(20000);
    let nr;
    try { const c = Number(P.getProperty('CNT_VG') || 0) + 1; P.setProperty('CNT_VG', String(c)); nr = 'VG-' + ('000' + c).slice(-4); }
    finally { lock.releaseLock(); }
    alt = { id: 'v' + Utilities.getUuid().replace(/-/g, '').slice(0, 11), nr: nr, titel: 'Neuer Vorgang', absender: '', status: 'offen',
      vertragId: '', notiz: '', stichworte: '', erstellt: new Date().toISOString() };
  }
  ['titel', 'absender', 'status', 'vertragId', 'notiz', 'stichworte'].forEach(f => { if (v[f] !== undefined) alt[f] = v[f]; });
  alt.geaendert = new Date().toISOString();
  const row = [alt.id, alt.nr, alt.titel, alt.status, JSON.stringify(alt)];
  const r = zeile_(sh, alt.id);
  if (r > 0) sh.getRange(r, 1, 1, 5).setValues([row]); else sh.appendRow(row);
  return alt;
}

function vorgangBeruehrt_(id) {
  const v = vorgaenge_().filter(x => x.id === id)[0];
  if (v) vorgangSpeichern_({ id: v.id, status: v.status === 'erledigt' ? 'erledigt' : 'offen' });
}

function vorgangLoeschen_(id) {
  const sh = vorgangsBlatt_();
  const r = zeile_(sh, id); if (r > 0) sh.deleteRow(r);
  alle_().filter(b => b.vorgangId === id).forEach(b => { delete b.vorgangId; speichern_(b); });
}

/** Ordnet einen Beleg nach dem Vorschlag der KI einem Vorgang zu (oder legt einen an). */
function vorgangZuordnen_(b, ki) {
  const z = ki.vorgang || {};
  const offen = vorgaenge_();
  let vg = z.id ? offen.filter(v => v.id === z.id)[0] : null;
  if (!vg && z.id) vg = offen.filter(v => v.nr === z.id)[0];
  const darfNeu = b.typ === 'schreiben' || !!b.abrechnung;
  if (!vg && darfNeu && z.neuTitel) {
    vg = vorgangSpeichern_({ titel: String(z.neuTitel).slice(0, 120), absender: b.haendler, vertragId: b.vertragId || '',
      stichworte: [b.schreiben && b.schreiben.aktenzeichen, b.abrechnung && b.abrechnung.art].filter(Boolean).join(' ') });
  }
  if (!vg) return;
  b.vorgangId = vg.id;
  if (vg.status === 'erledigt' && b.typ === 'schreiben' && b.schreiben && b.schreiben.richtung === 'eingang') vorgangSpeichern_({ id: vg.id, status: 'offen' });
  else vorgangBeruehrt_(vg.id);
  speichern_(b);
}

/** Kurzliste der Vorgänge für die KI (die neuesten zuerst). */
function vorgangListeFuerKi_() {
  return vorgaenge_().sort((a, c) => String(c.geaendert || '').localeCompare(String(a.geaendert || ''))).slice(0, 80)
    .map(v => v.id + ' | ' + v.titel + ' | ' + (v.absender || '') + ' | ' + v.status + (v.stichworte ? ' | ' + v.stichworte : '')).join('\n');
}

/* ================================================================== */
/*  Mail-Import (Gmail)                                               */
/* ================================================================== */

function mailLoeschen_() { const v = P.getProperty('MAIL_LOESCHEN'); return v ? v === 'true' : MAIL_LOESCHEN; }

function gmailLabel_(name) { return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name); }

/**
 * Holt weitergeleitete Mails (an/von MAIL_ADRESSE) oder von Hand mit „Belege“ markierte Mails,
 * filtert Werbung per Stichwort-Vorprüfung + KI, legt wichtige Anhänge (oder den Mailtext als PDF)
 * in den Eingang und verschiebt die Mail danach in den Papierkorb (bzw. archiviert sie).
 */
function mailImport_(max) {
  const adr = (MAIL_ADRESSE || P.getProperty('MAIL_ADRESSE') || '').trim().toLowerCase();
  gmailLabel_('Belege');
  const erledigt = gmailLabel_('Belege/geprueft');
  const teile = ['label:belege'];
  if (adr) teile.push('to:(' + adr + ')', 'from:(' + adr + ')');
  const q = '(' + teile.join(' OR ') + ') -label:belege-geprueft -in:trash -in:spam newer_than:120d';
  const threads = GmailApp.search(q, 0, max || 25);
  const inbox = DriveApp.getFolderById(P.getProperty('INBOX_ID'));
  const start = Date.now();
  const st = { geprueft: 0, importiert: 0, werbung: 0, zeit: new Date().toISOString() };
  for (const th of threads) {
    if (Date.now() - start > 150000) break;
    let fehler = false;
    const erzwungen = th.getMessages().some(m => /##|#ablage/i.test(m.getSubject() || ''));
    if (erzwungen) {
      try { st.importiert += threadAblegen_(th, inbox); st.geprueft++; }
      catch (e) { console.error('##-Ablage ' + th.getFirstMessageSubject() + ': ' + e); fehler = true; }
    } else
    for (const m of th.getMessages()) {
      try {
        const r = mailPruefen_(m, inbox);
        st.geprueft++; st.importiert += r.importiert; if (!r.relevant) st.werbung++;
      } catch (e) { console.error('Mail ' + m.getSubject() + ': ' + e); fehler = true; }
    }
    if (fehler) continue;                     // beim nächsten Lauf erneut versuchen
    th.addLabel(erledigt);
    const weitergeleitet = adr && th.getMessages().some(m => (m.getTo() + ' ' + m.getFrom()).toLowerCase().indexOf(adr) >= 0);
    if (weitergeleitet && mailLoeschen_()) th.moveToTrash(); else th.moveToArchive();
  }
  const alt = (() => { try { return JSON.parse(P.getProperty('MAIL_LAST') || '{}'); } catch (e) { return {}; } })();
  st.gesamtImportiert = (alt.gesamtImportiert || 0) + st.importiert;
  st.gesamtGeprueft = (alt.gesamtGeprueft || 0) + st.geprueft;
  if (st.geprueft || !alt.zeit) P.setProperty('MAIL_LAST', JSON.stringify(st));
  return st;
}

function mailPruefen_(m, inbox) {
  const von = m.getFrom(), betreff = m.getSubject() || '';
  const text = (m.getPlainBody() || '').replace(/\s+/g, ' ').slice(0, 6000);
  const anh = m.getAttachments({ includeInlineImages: false }).filter(a => {
    const t = a.getContentType(), g = a.getSize();
    return (t === 'application/pdf' || (t.indexOf('image/') === 0 && g > 40000)) && g < 15 * 1024 * 1024;
  });
  // 1. Vorprüfung ohne KI: keine Anhänge und keine typischen Wörter → Werbung/Info
  if (!anh.length && !MAIL_STICHWORTE.test(betreff + ' ' + text.slice(0, 3000))) return { relevant: false, importiert: 0 };
  // 2. KI entscheidet
  const k = mailKlassifizieren_(von, betreff, text, anh.map(a => a.getName()));
  if (!k.relevant) return { relevant: false, importiert: 0 };
  let n = 0;
  const wahl = (k.anhaenge || []).map(String);
  const beschreibung = ('MAIL|' + von.replace(/\|/g, '/') + '|' + betreff).slice(0, 480);
  anh.forEach(a => {
    if (wahl.length && wahl.indexOf(a.getName()) < 0) return;    // AGB, Widerrufsbelehrung usw. weglassen
    const f = inbox.createFile(a.copyBlob().setName(a.getName() || 'Anhang.pdf'));
    f.setDescription(beschreibung); n++;
  });
  if (!n && (k.mailtextAlsBeleg || !anh.length)) {
    const html = '<html><head><meta charset="utf-8"><style>body{font-family:Arial,sans-serif;font-size:11pt}</style></head><body>' +
      '<p style="color:#666;font-size:9pt">Von: ' + escHtml_(von) + '<br>Datum: ' + m.getDate().toLocaleString('de-DE') + '<br>Betreff: ' + escHtml_(betreff) + '</p><hr>' +
      (m.getBody() || escHtml_(text)) + '</body></html>';
    const pdf = Utilities.newBlob(html, 'text/html', 'mail.html').getAs('application/pdf').setName('Mail_' + betreff.replace(/[^\wäöüÄÖÜß\- ]+/g, '').slice(0, 60) + '.pdf');
    const f = inbox.createFile(pdf); f.setDescription(beschreibung); n++;
  }
  return { relevant: true, importiert: n };
}

/** „##“ im Betreff: ganzen Verlauf ohne Prüfung als ein PDF ablegen, dazu alle Anhänge. */
function threadAblegen_(th, inbox) {
  const msgs = th.getMessages();
  const sauber = x => String(x || '').replace(/##|#ablage/gi, '').replace(/\s+/g, ' ').trim();
  const betreff = sauber(th.getFirstMessageSubject()) || 'E-Mail-Verlauf';
  const beschreibung = ('MAIL|' + msgs[0].getFrom().replace(/\|/g, '/') + '|' + betreff + '|FORCE').slice(0, 480);
  const html = '<html><head><meta charset="utf-8"><style>body{font-family:Arial,sans-serif;font-size:10.5pt}.k{color:#555;font-size:9pt;border-top:2px solid #1c9a5a;padding-top:6px;margin-top:18px}</style></head><body>' +
    '<h2 style="margin:0 0 4px">' + escHtml_(betreff) + '</h2><p style="color:#777;font-size:9pt">E-Mail-Verlauf · ' + msgs.length + ' Nachricht(en) · abgelegt am ' + new Date().toLocaleString('de-DE') + '</p>' +
    msgs.map(m => '<div class="k">Von: ' + escHtml_(m.getFrom()) + '<br>An: ' + escHtml_(m.getTo()) + (m.getCc() ? '<br>Cc: ' + escHtml_(m.getCc()) : '') +
      '<br>Datum: ' + m.getDate().toLocaleString('de-DE') + '<br>Betreff: ' + escHtml_(sauber(m.getSubject())) + '</div>' + (m.getBody() || escHtml_(m.getPlainBody()))).join('') +
    '</body></html>';
  const pdf = Utilities.newBlob(html, 'text/html', 'verlauf.html').getAs('application/pdf')
    .setName('Mail_' + betreff.replace(/[^\wäöüÄÖÜß\- ]+/g, '').slice(0, 60) + '.pdf');
  let n = 0;
  const f = inbox.createFile(pdf); f.setDescription(beschreibung); n++;
  msgs.forEach(m => m.getAttachments({ includeInlineImages: false }).forEach(a => {
    const t = a.getContentType(), g = a.getSize();
    if (!(t === 'application/pdf' || (t.indexOf('image/') === 0 && g > 40000)) || g >= 15 * 1024 * 1024) return;
    const af = inbox.createFile(a.copyBlob().setName(a.getName() || 'Anhang.pdf')); af.setDescription(beschreibung); n++;
  }));
  return n;
}

function escHtml_(s) { return String(s || '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]); }

function mailKlassifizieren_(von, betreff, text, anhaenge) {
  const prompt = [
    'Du filterst E-Mails für eine private Beleg- und Dokumentenablage. Entscheide, ob die Mail abgelegt werden soll.',
    'RELEVANT (ablegen): Rechnungen, Quittungen, Gutschriften, Kaufbelege; Verträge, Vertragsbestätigungen, Vertragszusammenfassungen, Versicherungsscheine/Policen, Beitragsrechnungen, Preis- oder Tarifänderungen; Jahres-/Nebenkosten-/Verbrauchsabrechnungen; Kündigungsbestätigungen; Mahnungen und Zahlungsaufforderungen; Bescheide von Behörden/Finanzamt; wichtige Schreiben von Vermieter, Hausverwaltung, Versicherung, Bank, Arbeitgeber, Hochschule mit Inhalt oder Handlungsbedarf.',
    'NICHT RELEVANT: Werbung, Newsletter, Angebote, Gutscheine, Umfragen, Bewertungsanfragen, Versand-/Lieferbenachrichtigungen ohne Preise, Passwort-/Login-/Sicherheitscodes, Kontoauszugs-Hinweise ohne Inhalt, Spendenaufrufe, soziale Netzwerke, private Unterhaltungen.',
    'BESTELLUNGEN: Bestellbestätigungen, Auftrags- und Buchungsbestätigungen aus Online-Shops und von Webseiten (Amazon, eBay, Otto, Booking, Bahn, Ticketshops usw.) sind RELEVANT, wenn sie bestellte Artikel bzw. Leistungen mit Preis oder Gesamtbetrag nennen – auch wenn später noch eine Rechnung kommt. Rechnungen von Webseiten/Shops (auch als Link-Mail mit Betrag) sind immer relevant. Werbung des Shops (Empfehlungen, Rabattaktionen, „Das könnte dir gefallen“) ist NICHT relevant.',
    'anhaenge: Namen der Anhänge, die abgelegt werden sollen (keine AGB, Widerrufsbelehrungen, Datenschutzhinweise, Logos). Leer, wenn keiner passt.',
    'mailtextAlsBeleg: true, wenn die Rechnung/das Schreiben selbst im Mailtext steht und kein passender Anhang da ist.',
    '',
    'Von: ' + von, 'Betreff: ' + betreff, 'Anhänge: ' + (anhaenge.join(', ') || 'keine'), 'Text: ' + text.slice(0, 5000)
  ].join('\n');
  const schema = { type: 'OBJECT', properties: {
    relevant: { type: 'BOOLEAN' }, art: { type: 'STRING', enum: ['rechnung', 'vertrag', 'abrechnung', 'schreiben', 'werbung', 'info', 'sonstiges'] },
    anhaenge: { type: 'ARRAY', items: { type: 'STRING' } }, mailtextAlsBeleg: { type: 'BOOLEAN' }, grund: { type: 'STRING' }
  }, required: ['relevant', 'art'] };
  const txt = gemini_({ contents: [{ role: 'user', parts: [{ text: prompt }] }],
    generationConfig: { temperature: 0, responseMimeType: 'application/json', responseSchema: schema } }, true);
  const r = jsonAus_(txt);
  if (r.art === 'werbung' || r.art === 'info') r.relevant = false;
  return r;
}

function intervallText_(m) { return ({ 0: 'einmalig', 1: 'monatlich', 3: 'vierteljährlich', 6: 'halbjährlich', 12: 'jährlich' })[Number(m)] || 'monatlich'; }
function datumDE_(iso) { return iso ? iso.slice(8, 10) + '.' + iso.slice(5, 7) + '.' + iso.slice(0, 4) : ''; }

/* ================================================================== */
/*  Gemini                                                            */
/* ================================================================== */

function erkennen_(blob, mail) {
  const mime = blob.getContentType();
  if (blob.getBytes().length > 18 * 1024 * 1024) throw new Error('Datei zu groß (max. 18 MB)');
  const regeln = regeln_();
  const regelText = Object.keys(regeln).slice(0, 80).map(k => k + ' → ' + regeln[k]).join('; ');

  const prompt = [
    'Du bist die Belegerfassung einer privaten Rechnungsablage (ähnlich SAP-Belegerfassung). Lies den Beleg (Kassenbon, Rechnung, Quittung, Online-Bestellung) vollständig aus.',
    'Heute ist ' + Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyy-MM-dd') + '. Der Beleg stammt fast immer aus Deutschland.',
    '',
    'Regeln:',
    '- datum: Rechnungs-/Kaufdatum im Format JJJJ-MM-TT.',
    '- haendler: kurzer, üblicher Name des Geschäfts (z. B. "MediaMarkt", "REWE", "Amazon", "Hornbach"), ort: Stadt falls erkennbar.',
    '- summe: zu zahlender Gesamtbetrag (brutto) als Zahl. mwst: Liste der Steuersätze mit Steuerbetrag.',
    '- positionen: jede gekaufte Position. text = so wie auf dem Beleg. betrag = Gesamtpreis der Zeile brutto (Rabatte als negative Positionen, Pfand als eigene Position).',
    '- klartext: was das eigentlich ist, als allgemeiner deutscher Begriff, auch wenn auf dem Beleg nur Herstellername/Modellnummer/Kürzel steht. Beispiel: "ROBOROCK S8 MAXV ULTRA" → "Saugroboter"; "BOSCH GSR 12V-15" → "Akkuschrauber"; "ALN MILCH 3,5%" → "Milch".',
    '- suchbegriffe: 4–10 deutsche Suchwörter, unter denen man die Position finden würde: Gattungsbegriffe, Synonyme, Oberbegriffe, Hersteller, Modell. Beispiel Saugroboter: ["Staubsaugerroboter","Saugroboter","Robotersauger","Saug- und Wischroboter","Staubsauger","Roborock","S8"].',
    '- kategorie (je Position und für den ganzen Beleg die wertmäßig größte) – genau einer von: ' + KATEGORIEN.join(', ') + '.',
    '  Hinweise: Drogerie/Hygiene → Haushalt; Medikamente/Apotheke/Arzt → Gesundheit; Tanken/Werkstatt/Kfz-Teile → Auto; Strom/Gas/Fernwärme/Miete/Möbel → Wohnen/Energie; Werkzeug/Baumaterial/Holz/Schrauben/Elektroinstallationsmaterial → Werkstatt/Baumarkt; Spielzeug/Schulbedarf/Kinderkleidung → Kinder; Restaurant/Kino/Urlaub/Sport/Hobby → Freizeit.',
    regelText ? '  Gelernte Zuordnungen des Nutzers (Händler → Kategorie), bitte beachten: ' + regelText : '',
    '- garantieMonate je Position: 24 für langlebige Waren (gesetzliche Gewährleistung, z. B. Elektronik, Geräte, Werkzeug, Möbel, Kleidung), mehr wenn eine Herstellergarantie auf dem Beleg steht; 0 für Lebensmittel, Verbrauchsmaterial, Dienstleistungen, Pfand, Rabatte.',
    '- steuer: "35a" bei Handwerkerleistungen/haushaltsnahen Dienstleistungen mit ausgewiesenen Arbeitskosten (dann arbeitskosten = Lohnanteil brutto), "arbeitsmittel" bei eindeutig beruflichen Arbeitsmitteln, "studium" bei Fachliteratur/Studienbedarf, sonst "".',
    '  Bei Nebenkosten-/Betriebskostenabrechnungen: haushaltsnahe Dienstleistungen und Handwerkerleistungen (Hausmeister, Treppenhausreinigung, Gartenpflege, Winterdienst, Schornsteinfeger, Wartung) → steuer "35a", arbeitskosten = dein Anteil an diesen Kosten (oft als §35a-Bescheinigung ausgewiesen).',
    '',
    'BELEGTYP – belegtyp ist genau einer von (Reihenfolge der Prüfung: abrechnung, vertrag, vertragsrechnung, garantie, rechnung, schreiben, dokument):',
    '- "rechnung": normaler Kauf, Kassenbon, Handwerkerrechnung, Online-Bestellung.',
    '- "vertrag": Vertragsdokument, Auftragsbestätigung, Versicherungsschein/Police, Vertragszusammenfassung, Tarif-/Preisblatt, Beitragsrechnung mit Vertragsbeginn. Dann vertrag ausfüllen.',
    '- "vertragsrechnung": regelmäßige Rechnung zu einem laufenden Vertrag (Handy-/Internetrechnung, Strom-/Gasabschlag, Versicherungsbeitrag, Abo). summe = Rechnungsbetrag; vertrag mit den erkennbaren Vertragsdaten ausfüllen (vertragsnr, kundennr, art, tarif, beitrag, Mindestlaufzeit-Ende falls angegeben).',
    '- "schreiben": Brief/Schreiben ohne eigentliche Rechnung: Hausverwaltung/Vermieter, Behörde, Finanzamt-Bescheid, Versicherung (Schadenfall), Bank, Mahnung, Kündigungsbestätigung, Widerspruch, eigene Briefe. Dann schreiben ausfüllen: betreff (kurz, sachlich), kurzfassung (1–2 Sätze: worum geht es, was wird verlangt), aktenzeichen/Zeichen falls vorhanden, frist (JJJJ-MM-TT, z. B. Zahlungsziel, Widerspruchsfrist, Rückmeldefrist), fristArt (z. B. "Zahlung", "Widerspruch", "Rückmeldung"), betrag (geforderter Betrag oder 0), richtung ("eingang" an den Nutzer, "ausgang" vom Nutzer). haendler = Absender (bei richtung ausgang: Empfänger). summe = betrag. positionen = [].',
    '- "garantie": Garantieschein, Garantiekarte, Garantiezertifikat, Herstellergarantie-Bestätigung oder Registrierungsbestätigung OHNE Rechnungsbetrag. Dann garantie ausfüllen: produkt (allgemeiner Begriff, z. B. "Waschmaschine"), hersteller, modell, seriennr, kaufdatum, garantieMonate, garantieBis (JJJJ-MM-TT, falls angegeben), bedingungen (1 Satz, z. B. "5 Jahre nur nach Registrierung"), registriert. haendler = Hersteller oder ausstellender Händler. summe = 0, positionen = [].',
    '- "dokument": Unterlage zum Aufbewahren, die weder Rechnung noch Brief mit Anliegen ist: Personalausweis, Reisepass, Führerschein, Fahrzeugschein/-brief, HU-/TÜV-Bericht, Urkunden (Geburt, Heirat, Grundbuch), Zeugnisse, Zertifikate, Diplome, Lohn-/Gehaltsabrechnungen, Rentenauskunft, Sozialversicherungsausweis, Kontoauszüge, Depotauszüge, Mitglieds-/Kundenkarten, Bahncard, Impfpass, ärztliche Unterlagen, Schulzeugnisse der Kinder. Dann dokument ausfüllen: art (genau einer von ' + DOKUMENTARTEN.join(', ') + '), titel (z. B. "Personalausweis", "HU-Bericht Skoda", "Gehaltsabrechnung November 2026"), aussteller, inhaber (Person, auf die es ausgestellt ist), nummer (Dokument-/Kennnummer, falls vorhanden), ausgestellt (JJJJ-MM-TT), gueltigBis (Ablauf-/Gültigkeitsdatum; bei HU-Bericht die nächste HU als letzter Tag des Monats), kurzfassung (1 Satz), betrag (z. B. Nettolohn, sonst 0). haendler = aussteller. summe = 0, positionen = []. Steuerbescheide und Briefe mit Frist bleiben "schreiben".',
    '- "abrechnung": Jahres-/Schlussabrechnung (Nebenkosten-/Betriebskostenabrechnung, Strom-/Gas-/Wasser-/Heizkostenabrechnung). summe = Nachzahlung als positive Zahl bzw. Guthaben als NEGATIVE Zahl. abrechnung ausfüllen; vertrag.vertragsnr/kundennr/art soweit erkennbar (bei Nebenkosten art "Miete").',
    '',
    'VERTRAG (bei vertrag/vertragsrechnung/abrechnung):',
    '- art: genau einer von ' + Object.keys(VERTRAGSARTEN).join(', ') + '.',
    '- beitrag: regelmäßiger Betrag brutto pro Intervall; intervallMonate: 1, 3, 6, 12 (0 = einmalig).',
    '- beginn, ende (Ende der Mindestlaufzeit bzw. des Versicherungsjahres, falls angegeben) als JJJJ-MM-TT; mindestlaufzeitMonate.',
    '- kuendigungsfristTage: "1 Monat" = 30, "3 Monate" = 90, "6 Wochen" = 42.',
    '- verlaengerungMonate: 12 bei stillschweigender Verlängerung um ein Jahr; 0 = nach Mindestlaufzeit unbefristet und mit der Frist jederzeit kündbar; -1 = endet automatisch.',
    '- Steht etwas nicht im Dokument, nimm die in Deutschland üblichen Regeln an und nenne das in annahmen: Mobilfunk/Internet/Strom/Gas/Abos nach der Mindestlaufzeit verlaengerungMonate 0 und Frist 30 Tage; Versicherungen Verlängerung 12 Monate und Frist 90 Tage zum Ende des Versicherungsjahres; Miete unbefristet, Frist 90 Tage.',
    '',
    'ABRECHNUNG: art (Nebenkosten, Strom, Gas, Wasser, Heizung), zeitraumVon, zeitraumBis, gesamtkosten (dein Anteil), vorauszahlungen (bereits gezahlt), ergebnis (Nachzahlung positiv, Guthaben negativ), neuerAbschlag (neuer monatlicher Abschlag/Vorauszahlung) und abschlagAb.',
    '',
    'VORGANG: Zusammengehörige Dokumente bilden einen Vorgang (Akte), z. B. Nebenkostenabrechnung → Widerspruch → Antwort der Hausverwaltung. Bestehende Vorgänge (id | titel | absender | status | stichworte):',
    vorgangListeFuerKi_() || '(noch keine)',
    'vorgang.id = id eines bestehenden Vorgangs, wenn das Dokument eindeutig dazugehört (gleicher Absender UND gleiches Thema/Aktenzeichen/Abrechnungsjahr). Sonst leer.',
    'vorgang.neuTitel = nur bei schreiben oder abrechnung ohne passenden Vorgang: kurzer Titel "<Thema> – <Absender>", z. B. "Nebenkostenabrechnung 2025 – Wohnungsgenossenschaft". Sonst leer.',
    mail ? 'Das Dokument kam per E-Mail. Von: ' + mail.von + ' · Betreff: ' + mail.betreff : '',
    mail && mail.bewusst ? 'Der Nutzer hat diesen E-Mail-Verlauf bewusst zur Ablage geschickt. Ist es keine Rechnung/kein Vertrag/keine Abrechnung, dann belegtyp "schreiben"; kurzfassung fasst den ganzen Verlauf zusammen, richtung nach der letzten Nachricht, datum = Datum der letzten Nachricht.' : '',
    '',
    '- onlineKauf = true bei Fernabsatz (Online-Shop, Bestellung per Internet/Telefon/Katalog mit Lieferung) – dort gilt das Widerrufsrecht. rueckgabeTage = auf dem Beleg genannte Rückgabe-/Widerrufsfrist in Tagen (z. B. 30), sonst 14.',
    '- bestellbestaetigung = true, wenn das Dokument eine Bestell-, Auftrags- oder Buchungsbestätigung ist und KEINE Rechnung (keine Rechnungsnummer, Wörter wie „Bestellbestätigung“, „Ihre Bestellung“, „Order confirmation“). belegtyp dann "rechnung"; rechnungsnr = Bestellnummer.',
    '- unsicher = true, wenn der Beleg schwer lesbar ist oder wichtige Angaben fehlen; hinweis = kurzer Grund.',
    'Antworte nur mit JSON nach dem Schema.'
  ].filter(Boolean).join('\n');

  const schema = {
    type: 'OBJECT',
    properties: {
      datum: { type: 'STRING' }, haendler: { type: 'STRING' }, ort: { type: 'STRING' },
      rechnungsnr: { type: 'STRING' }, summe: { type: 'NUMBER' }, waehrung: { type: 'STRING' },
      zahlungsart: { type: 'STRING' },
      mwst: { type: 'ARRAY', items: { type: 'OBJECT', properties: { satz: { type: 'NUMBER' }, betrag: { type: 'NUMBER' } } } },
      kategorie: { type: 'STRING', enum: KATEGORIEN },
      positionen: {
        type: 'ARRAY', items: {
          type: 'OBJECT', properties: {
            text: { type: 'STRING' }, klartext: { type: 'STRING' }, menge: { type: 'NUMBER' }, betrag: { type: 'NUMBER' },
            kategorie: { type: 'STRING', enum: KATEGORIEN }, garantieMonate: { type: 'INTEGER' },
            suchbegriffe: { type: 'ARRAY', items: { type: 'STRING' } }
          }, required: ['text', 'klartext', 'betrag', 'kategorie']
        }
      },
      steuer: { type: 'STRING', enum: STEUER }, arbeitskosten: { type: 'NUMBER' },
      unsicher: { type: 'BOOLEAN' }, hinweis: { type: 'STRING' },
      onlineKauf: { type: 'BOOLEAN' }, rueckgabeTage: { type: 'INTEGER' }, bestellbestaetigung: { type: 'BOOLEAN' },
      belegtyp: { type: 'STRING', enum: ['rechnung', 'vertrag', 'vertragsrechnung', 'abrechnung', 'schreiben', 'garantie', 'dokument'] },
      dokument: { type: 'OBJECT', properties: {
        art: { type: 'STRING', enum: DOKUMENTARTEN }, titel: { type: 'STRING' }, aussteller: { type: 'STRING' }, inhaber: { type: 'STRING' },
        nummer: { type: 'STRING' }, ausgestellt: { type: 'STRING' }, gueltigBis: { type: 'STRING' }, kurzfassung: { type: 'STRING' }, betrag: { type: 'NUMBER' }
      } },
      garantie: { type: 'OBJECT', properties: {
        produkt: { type: 'STRING' }, hersteller: { type: 'STRING' }, modell: { type: 'STRING' }, seriennr: { type: 'STRING' },
        kaufdatum: { type: 'STRING' }, garantieMonate: { type: 'INTEGER' }, garantieBis: { type: 'STRING' }, bedingungen: { type: 'STRING' }, registriert: { type: 'BOOLEAN' }
      } },
      schreiben: { type: 'OBJECT', properties: {
        betreff: { type: 'STRING' }, kurzfassung: { type: 'STRING' }, aktenzeichen: { type: 'STRING' }, frist: { type: 'STRING' },
        fristArt: { type: 'STRING' }, betrag: { type: 'NUMBER' }, richtung: { type: 'STRING', enum: ['eingang', 'ausgang'] }
      } },
      vorgang: { type: 'OBJECT', properties: { id: { type: 'STRING' }, neuTitel: { type: 'STRING' } } },
      vertrag: { type: 'OBJECT', properties: {
        art: { type: 'STRING', enum: Object.keys(VERTRAGSARTEN) }, vertragsnr: { type: 'STRING' }, kundennr: { type: 'STRING' },
        tarif: { type: 'STRING' }, beitrag: { type: 'NUMBER' }, intervallMonate: { type: 'INTEGER' },
        beginn: { type: 'STRING' }, mindestlaufzeitMonate: { type: 'INTEGER' }, ende: { type: 'STRING' },
        kuendigungsfristTage: { type: 'INTEGER' }, verlaengerungMonate: { type: 'INTEGER' }, annahmen: { type: 'STRING' }
      } },
      abrechnung: { type: 'OBJECT', properties: {
        art: { type: 'STRING' }, zeitraumVon: { type: 'STRING' }, zeitraumBis: { type: 'STRING' },
        gesamtkosten: { type: 'NUMBER' }, vorauszahlungen: { type: 'NUMBER' }, ergebnis: { type: 'NUMBER' },
        neuerAbschlag: { type: 'NUMBER' }, abschlagAb: { type: 'STRING' }
      } }
    },
    required: ['datum', 'haendler', 'summe', 'kategorie', 'positionen', 'belegtyp']
  };

  const contents = [{ role: 'user', parts: [
    { inline_data: { mime_type: mime, data: Utilities.base64Encode(blob.getBytes()) } },
    { text: prompt }
  ] }];
  const txt = gemini_({ contents: contents, generationConfig: { temperature: 0.1, responseMimeType: 'application/json', responseSchema: schema } }, true);
  return jsonAus_(txt);
}

function kiSuche_(q) {
  if (!q.trim()) return { ok: true, ids: [] };
  const zeilen = alle_().map(b => b.id + '|' + b.datum + '|' + b.haendler + '|' +
    (b.positionen || []).map(p => (p.text + (p.klartext ? ' (' + p.klartext + ')' : ''))).join('; ').slice(0, 600));
  if (!zeilen.length) return { ok: true, ids: [] };
  const prompt = 'Hier ist eine Liste von Belegen (id|datum|händler|positionen). Die Suchanfrage lautet: "' + q + '".\n' +
    'Gib die ids aller Belege zurück, die zur Anfrage passen – auch wenn die Begriffe anders heißen (Herstellernamen, Modellnummern, Abkürzungen, Oberbegriffe, Zeiträume, Beträge). ' +
    'Sortiere nach Relevanz. Nenne in "treffer" je id kurz die passende Position.\n\n' + zeilen.join('\n').slice(0, 400000);
  const schema = { type: 'OBJECT', properties: {
    ids: { type: 'ARRAY', items: { type: 'STRING' } },
    treffer: { type: 'ARRAY', items: { type: 'OBJECT', properties: { id: { type: 'STRING' }, position: { type: 'STRING' } } } }
  }, required: ['ids'] };
  const txt = gemini_({ contents: [{ role: 'user', parts: [{ text: prompt }] }],
    generationConfig: { temperature: 0, responseMimeType: 'application/json', responseSchema: schema } }, true);
  const r = jsonAus_(txt);
  return { ok: true, ids: r.ids || [], treffer: r.treffer || [] };
}

function jsonAus_(txt) {
  let t = String(txt || '').trim().replace(/^```(?:json)?/i, '').replace(/```$/, '').trim();
  const a = t.indexOf('{'), z = t.lastIndexOf('}');
  if (a >= 0 && z > a) t = t.slice(a, z + 1);
  return JSON.parse(t);
}

function gemini_(body, mitSchema) {
  const key = P.getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('Gemini-Schlüssel fehlt – bitte einrichten() ausführen.');
  let modell = modell_(false);
  for (let versuch = 0; versuch < 4; versuch++) {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + modell + ':generateContent', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body)
    });
    const code = res.getResponseCode();
    const text = res.getContentText();
    if (code === 200) {
      const j = JSON.parse(text);
      const parts = (((j.candidates || [])[0] || {}).content || {}).parts || [];
      const out = parts.filter(p => !p.thought && p.text).map(p => p.text).join('');
      if (!out) throw new Error('Leere Antwort von Gemini');
      return out;
    }
    if (code === 404) { modell = modell_(true); continue; }               // Modell abgeschaltet → neu wählen
    if (code === 400 && mitSchema && /schema/i.test(text)) {              // Schema nicht unterstützt → ohne
      delete body.generationConfig.responseSchema; mitSchema = false; continue;
    }
    if (code === 429 || code >= 500) { Utilities.sleep(4000 * (versuch + 1)); continue; }
    throw new Error('Gemini ' + code + ': ' + text.slice(0, 200));
  }
  throw new Error('Gemini ist gerade überlastet – später erneut.');
}

/** Wählt automatisch das neueste stabile "Flash"-Modell (oder GEMINI_MODEL aus den Skripteigenschaften). */
function modell_(neu) {
  const fest = P.getProperty('GEMINI_MODEL');
  if (fest) return fest;
  const cache = P.getProperty('MODEL_AUTO'), t = Number(P.getProperty('MODEL_AUTO_T') || 0);
  if (!neu && cache && Date.now() - t < 7 * 864e5) return cache;
  let gewaehlt = 'gemini-2.5-flash';
  try {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=1000',
      { headers: { 'x-goog-api-key': P.getProperty('GEMINI_API_KEY') }, muteHttpExceptions: true });
    if (res.getResponseCode() === 200) {
      const liste = (JSON.parse(res.getContentText()).models || [])
        .filter(m => (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0)
        .map(m => m.name.replace('models/', ''))
        .filter(n => /^gemini-[\d.]+-flash/.test(n) && !/lite|image|tts|audio|live|thinking|embedding|8b|exp|learnlm|robotics|computer|native/.test(n));
      const ver = n => parseFloat((n.match(/gemini-([\d.]+)/) || [, '0'])[1]);
      const sort = arr => arr.sort((a, b) => ver(b) - ver(a) || a.length - b.length);
      const stabil = sort(liste.filter(n => !/preview/.test(n)));
      const alle = sort(liste.slice());
      if (stabil.length) gewaehlt = stabil[0];
      else if (alle.length) gewaehlt = alle[0];
    }
  } catch (e) { console.warn('Modellliste nicht abrufbar: ' + e); }
  P.setProperties({ MODEL_AUTO: gewaehlt, MODEL_AUTO_T: String(Date.now()) });
  return gewaehlt;
}
