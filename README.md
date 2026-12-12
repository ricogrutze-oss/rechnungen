# Belege – Rechnungsablage

Rechnungen scannen → landen in deinem Google Drive → werden automatisch erkannt und kategorisiert → Feed im Insta-Stil, Suche, Dashboard, Belegjournal.

```
App (Android-APK oder PWA)  ⇄  Google Apps Script (läuft in deinem Google-Konto)  ⇄  Google Drive + Gemini
```

Der Hintergrunddienst läuft in deinem eigenen Google-Konto: kein Server, keine Kosten außer ggf. Cent-Beträgen bei Gemini. Neue Scans im Drive-Ordner werden **alle 15 Minuten automatisch** verarbeitet, auch wenn das Handy aus ist.

## Ablage in Drive (SAP-Stil)

```
Rechnungen/                      ← dein Ordner
├─ 00_Eingang/                   ← hier hinein scannen (Drive-App) – wird automatisch geleert
├─ Archiv/2026/12/2026-12-10_RE-2026-00042_MediaMarkt_911,99EUR.pdf
└─ _System/
   ├─ Belegjournal (Tabelle)     ← alle Belege mit Positionen, auch direkt in Sheets lesbar
   └─ Vorschau/                  ← Vorschaubilder für die App
```

Jeder Beleg bekommt eine fortlaufende Belegnummer `RE-JJJJ-00001`. Händler, Ort, Rechnungsnummer, Zahlungsart, MwSt, alle Positionen mit Klartext („ROBOROCK S8 MAXV“ → „Saugroboter“) und Suchbegriffen, Kategorie je Position, Gewährleistungsende und Steuer-Markierung (§35a, Arbeitsmittel, Studium) werden mitgespeichert.

---

## Einrichtung (einmalig, ca. 15 Minuten)

### 1. Drive-Ordner
In Google Drive einen Ordner anlegen, z. B. **Rechnungen**. Ordner öffnen und den Link aus der Adresszeile kopieren.

### 2. Gemini-Schlüssel
<https://aistudio.google.com/apikey> → **API-Schlüssel erstellen** → kopieren.

> **Datenschutz:** Im kostenlosen Tarif darf Google die Eingaben zur Verbesserung seiner Produkte verwenden. Wenn du das nicht willst, in AI Studio die **Abrechnung aktivieren** (bezahlter Tarif, dann keine Nutzung deiner Daten). Kosten: wenige Cent pro Monat bei normaler Belegmenge.

### 3. Hintergrunddienst (Apps Script)
1. <https://script.google.com> → **Neues Projekt** → oben links in **Belege** umbenennen.
2. Den Inhalt von `apps-script/Code.gs` komplett in `Code.gs` einfügen (vorhandenen Text ersetzen).
3. Ganz oben `ORDNER_LINK` und `GEMINI_KEY` eintragen → Speichern (💾).
4. Oben in der Funktionsauswahl **einrichten** wählen → **▶ Ausführen**.
   Google fragt nach Berechtigungen → Konto wählen → „Google hat diese App nicht überprüft“ → **Erweitert** → **Zu Belege wechseln (unsicher)** → **Zulassen**. (Das ist dein eigenes Skript.)
5. Im Ausführungsprotokoll steht der **🔑 ZUGANGSCODE** → kopieren.
6. **Bereitstellen → Neue Bereitstellung** → Zahnrad → **Web-App**
   - Ausführen als: **Ich**
   - Zugriff: **Jeder**
   → **Bereitstellen** → **Web-App-URL** kopieren (endet auf `/exec`).

> „Zugriff: Jeder“ ist nötig, damit die App ohne Google-Anmeldung zugreifen kann. Geschützt ist alles durch den Zugangscode. Neuen Code erzeugen: Funktion `neuerZugangscode` ausführen.

**Code später aktualisieren:** Code einfügen → Speichern → **Bereitstellen → Bereitstellungen verwalten → ✏️ → Version: Neue Version → Bereitstellen**. Die URL bleibt gleich.

### 4. App bauen (GitHub)
1. Auf GitHub ein neues Repository **rechnungen** anlegen.
2. Alle Dateien aus diesem Ordner hochladen (inkl. `.github/workflows/apk.yml`).
3. GitHub Actions baut automatisch die APK → unter **Releases → apk → Belege.apk** herunterladen und installieren.
   Fester Link: `https://github.com/<DEIN-NAME>/rechnungen/releases/download/apk/Belege.apk`
4. Optional als Web-App (PWA): **Settings → Pages → Branch main / root** → dann unter `https://<DEIN-NAME>.github.io/rechnungen/` erreichbar und installierbar.

### 5. App verbinden
App öffnen → ⚙️ **Einstellungen** → Web-App-URL und Zugangscode eintragen → **Speichern & verbinden**.

---

## Benutzung

| Was | Wie |
|---|---|
| Beleg fotografieren | **Scannen → Foto aufnehmen**, mehrere Seiten möglich → wird zu einem PDF |
| Rechnung aus E-Mail | PDF in der Mail-App **teilen → Belege** oder **Scannen → PDF hochladen** |
| Mit der Drive-App scannen | Drive-App → **+ → Scannen** → Speicherort **00_Eingang**. Wird spätestens nach 15 Min. erkannt, beim Öffnen der App sofort |
| Suchen | findet auch „Staubsaugerroboter“, wenn auf dem Bon „ROBOROCK S8“ steht; Tippfehler und Wortteile gehen auch. **✨ KI-Suche** für freie Fragen |
| Falsch erkannt | Beleg öffnen → **Bearbeiten**; Kategorie je Position änderbar; „Kategorie für Händler merken“ lernt dauerhaft |
| Garantie | Mail an dein Google-Konto 30 Tage vor Ablauf (täglich um 8 Uhr geprüft) |
| Steuer | Dashboard → Steuer-Jahr → CSV mit allen markierten Belegen |
| Export | Journal → CSV (mit/ohne Positionen), öffnet in Excel (Semikolon, UTF-8) |

### Verträge, Abos und Jahresabrechnungen

Einfach wie eine Rechnung scannen – die KI erkennt die Belegart selbst:

| Belegart | Beispiele | Was passiert |
|---|---|---|
| **Vertrag** | Handyvertrag, Stromvertrag, Versicherungsschein, Abo-Bestätigung | Ablage unter `Verträge/<Art>/`, Nummer `VT-0001`, Beitrag, Laufzeit, Kündigungsfrist und Verlängerung werden gelesen |
| **Vertragsrechnung** | monatliche Handyrechnung, Stromabschlag, Versicherungsbeitrag | normale Ausgabe, wird automatisch dem Vertrag zugeordnet – gibt es noch keinen, wird er aus der Rechnung angelegt (Status „prüfen“) |
| **Jahresabrechnung** | Nebenkosten-, Strom-, Gas-, Heizkostenabrechnung | Nachzahlung oder Guthaben, Zeitraum, neuer Abschlag (wird beim Vertrag übernommen), §35a-Anteil (Hausmeister, Reinigung …) für die Steuer |

**Ablage → Verträge** zeigt alle laufenden Verträge mit Fixkosten pro Monat/Jahr und dem Tag, bis zu dem gekündigt werden muss. Erinnerungs-Mail **30 und 7 Tage** vor Ablauf der Kündigungsfrist. Steht keine Frist im Dokument, nimmt die App die üblichen Regeln an (Handy/Internet/Strom/Gas nach Mindestlaufzeit monatlich kündbar, Versicherungen 3 Monate zum Ablauf) und markiert den Vertrag mit „prüfen“ – keine Rechtsberatung.

Ohne Netz: Scans werden auf dem Handy zwischengespeichert und automatisch hochgeladen, sobald wieder Verbindung besteht.

## Grenzen
- Google Apps Script: max. 6 Minuten je Lauf → pro Durchgang bis zu 15 Belege aus dem Eingang, der Rest beim nächsten Lauf.
- Dateien bis 15 MB.
- Steuer-Markierungen sind Vorschläge der KI, keine Steuerberatung.
