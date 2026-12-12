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
const ORDNER_LINK = '';   // Link zu deinem Drive-Ordner, z. B. https://drive.google.com/drive/folders/1AbC...
const GEMINI_KEY  = '';   // API-Schlüssel von https://aistudio.google.com/apikey
// ==========================

const VERSION = '1.0';
const KATEGORIEN = [
  'Lebensmittel', 'Technik', 'Haushalt', 'Werkstatt/Baumarkt', 'Auto', 'Kinder',
  'Haustiere', 'Gesundheit', 'Kleidung', 'Freizeit', 'Wohnen/Energie', 'Sonstiges'
];
const STEUER = ['', '35a', 'arbeitsmittel', 'studium'];
const MIME_OK = ['application/pdf', 'image/jpeg', 'image/png', 'image/webp', 'image/heic', 'image/heif'];
const MAX_PRO_LAUF = 15;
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
      case 'list': return json_({ ok: true, belege: alle_().map(ohneThumb_), config: config_() });
      case 'thumbs': return json_({ ok: true, thumbs: thumbs_(req.ids || []) });
      case 'preview': return json_({ ok: true, data: vorschauLesen_(req.id) });
      case 'upload': return json_(upload_(req));
      case 'process': {
        const n = eingangVerarbeiten_(MAX_PRO_LAUF);
        return json_({ ok: true, verarbeitet: n, belege: alle_().map(ohneThumb_), config: config_() });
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
    modell: P.getProperty('MODEL_AUTO') || P.getProperty('GEMINI_MODEL') || '',
    regeln: regeln_(),
    eingang: P.getProperty('INBOX_ID') ? 'https://drive.google.com/drive/folders/' + P.getProperty('INBOX_ID') : '',
    archiv: P.getProperty('ARCHIV_ID') ? 'https://drive.google.com/drive/folders/' + P.getProperty('ARCHIV_ID') : '',
    eingangOffen: eingangAnzahl_(),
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

function naechsteBelegnr_(jahr) {
  const lock = LockService.getUserLock();   // eigene Sperre, unabhängig vom Verarbeitungslauf
  lock.waitLock(20000);
  try {
    const key = 'CNT_' + jahr;
    const n = Number(P.getProperty(key) || 0) + 1;
    P.setProperty(key, String(n));
    return 'RE-' + jahr + '-' + ('0000' + n).slice(-5);
  } finally { lock.releaseLock(); }
}

/* ================================================================== */
/*  Verarbeitung                                                      */
/* ================================================================== */

/** Wird alle 15 Minuten vom Auslöser gestartet. */
function autoVerarbeiten() {
  eingangVerarbeiten_(MAX_PRO_LAUF);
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

function grundBeleg_(datum) {
  return {
    id: Utilities.getUuid().replace(/-/g, '').slice(0, 12),
    belegnr: naechsteBelegnr_(String(datum).slice(0, 4)),
    datum: datum, haendler: '', ort: '', summe: 0, waehrung: 'EUR', mwst: [], zahlungsart: '',
    rechnungsnr: '', kategorie: 'Sonstiges', positionen: [], steuer: '', arbeitskosten: 0,
    garantieBis: '', notiz: '', status: 'ok', fileId: '', mime: '', previewId: '',
    erfasst: new Date().toISOString(), quelle: 'drive'
  };
}

function verarbeiteDatei_(file, extra) {
  const blob = file.getBlob();
  const ki = erkennen_(blob);
  const heute = Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyy-MM-dd');
  const datum = /^\d{4}-\d{2}-\d{2}$/.test(ki.datum || '') ? ki.datum : heute;

  const b = grundBeleg_(datum);
  uebernehmeKi_(b, ki);
  b.fileId = file.getId();
  b.mime = file.getMimeType();
  b.quelle = extra.quelle || 'drive';

  ablegen_(file, b);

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

  b.garantieBis = garantieBis_(b);
  const posSumme = b.positionen.reduce((s, p) => s + p.betrag, 0);
  const unstimmig = b.summe > 0 && b.positionen.length && Math.abs(posSumme - b.summe) > Math.max(1, b.summe * 0.05);
  b.status = (ki.unsicher || !b.summe || unstimmig) ? 'pruefen' : 'ok';
  b.hinweis = ki.hinweis || (unstimmig ? 'Summe der Positionen weicht vom Gesamtbetrag ab (Rabatt/Pfand?).' : '');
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
  // Erst in _System anlegen, damit der 15-Minuten-Lauf die Datei nicht parallel greift
  const file = DriveApp.getFolderById(P.getProperty('SYS_ID')).createFile(Utilities.newBlob(bytes, mime, name));
  try {
    const b = verarbeiteDatei_(file, { thumb: req.thumb, preview: req.preview, quelle: 'app' });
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
  const felder = ['datum', 'haendler', 'ort', 'summe', 'kategorie', 'steuer', 'arbeitskosten', 'garantieBis', 'notiz', 'positionen', 'rechnungsnr', 'zahlungsart', 'favorit'];
  const datumAlt = alt.datum, haendlerAlt = alt.haendler, summeAlt = alt.summe;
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
  if (alt.fileId && (datumAlt !== alt.datum || haendlerAlt !== alt.haendler || summeAlt !== alt.summe)) {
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
  const behalten = { id: b.id, belegnr: b.belegnr, fileId: b.fileId, mime: b.mime, previewId: b.previewId, erfasst: b.erfasst, quelle: b.quelle, notiz: b.notiz, favorit: b.favorit };
  if (/^\d{4}-\d{2}-\d{2}$/.test(ki.datum || '')) b.datum = ki.datum;
  uebernehmeKi_(b, ki);
  Object.keys(behalten).forEach(k => { b[k] = behalten[k]; });
  delete b.fehler;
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
}

/* ================================================================== */
/*  Garantie-Erinnerung                                               */
/* ================================================================== */

function garantieErinnerung() {
  if (P.getProperty('MAIL_REMINDER') !== 'true') return;
  const heute = new Date();
  const grenze = new Date(heute.getTime() + 30 * 864e5);
  const fmt = d => Utilities.formatDate(d, 'Europe/Berlin', 'yyyy-MM-dd');
  const liste = [];
  alle_().forEach(b => {
    if (!b.garantieBis || b.garantieMail) return;
    if (b.garantieBis >= fmt(heute) && b.garantieBis <= fmt(grenze)) {
      liste.push(b);
      b.garantieMail = fmt(heute);
      speichern_(b);
    }
  });
  if (!liste.length) return;
  const zeilen = liste.map(b => '• ' + b.haendler + ' (' + b.datum + ', ' + b.summe.toFixed(2).replace('.', ',') + ' €): ' +
    b.positionen.filter(p => p.garantieMonate).map(p => p.klartext || p.text).join(', ') + ' – endet am ' + b.garantieBis +
    (b.fileId ? '\n  Beleg: https://drive.google.com/file/d/' + b.fileId + '/view' : ''));
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
    'Belege: ' + liste.length + ' Garantie(n) laufen in den nächsten 30 Tagen ab',
    'Diese Gewährleistungen/Garantien enden bald:\n\n' + zeilen.join('\n\n') +
    '\n\nFalls etwas defekt ist: jetzt reklamieren.\n\n– Deine Rechnungsablage');
}

/* ================================================================== */
/*  Gemini                                                            */
/* ================================================================== */

function erkennen_(blob) {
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
      unsicher: { type: 'BOOLEAN' }, hinweis: { type: 'STRING' }
    },
    required: ['datum', 'haendler', 'summe', 'kategorie', 'positionen']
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
