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

### 3b. Automatische Updates des Hintergrunddienstes (optional, einmalig)

Damit Änderungen an `apps-script/` automatisch in dein Apps-Script kommen (gleiche URL, kein Copy & Paste mehr):

1. **Apps-Script-API einschalten:** <https://script.google.com/home/usersettings> → „Google Apps Script API“ → **An**.
2. **Anmelden (am PC, einmalig):** Node.js installieren (<https://nodejs.org>, LTS), dann in der Eingabeaufforderung
   `npx @google/clasp@2.4.2 login` → Browser öffnet sich → mit deinem Google-Konto anmelden → Zulassen.
   Danach liegt die Datei `C:\Users\<Name>\.clasprc.json` (Mac/Linux: `~/.clasprc.json`) auf dem PC.
3. **Zwei Secrets im Repo anlegen:** GitHub → Repo **rechnungen** → Settings → Secrets and variables → Actions → New repository secret
   - `CLASPRC_JSON` = kompletter Inhalt der Datei `.clasprc.json`
   - `SCRIPT_ID` = Apps-Script → ⚙️ Projekteinstellungen → **Skript-ID**
4. Fertig. Test: GitHub → Actions → „Apps-Script aktualisieren“ → Run workflow.

Deine Einstellungen (Ordner, Gemini-Schlüssel, Mail-Adresse) sind nach dem ersten „einrichten“ fest im Skript gespeichert und werden durch Updates nicht überschrieben. Braucht ein Update neue Google-Berechtigungen, einmal von Hand „einrichten“ ausführen.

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

### Schriftverkehr & Vorgänge

Briefe (Hausverwaltung, Behörden, Versicherung, Bank, Mahnungen, eigene Widersprüche) einfach genauso hochladen. Die KI erkennt „Schreiben“, liest Absender, Betreff, Kurzfassung, Aktenzeichen, Frist und Betrag und ordnet das Dokument einem **Vorgang** zu (z. B. „Nebenkostenabrechnung 2025 – Wohnungsgenossenschaft“: Abrechnung → Widerspruch → Antwort). Ablage unter `Schriftverkehr/<Absender>/`, Nummer `SV-JJJJ-00001`. **Ablage → Vorgänge** zeigt jeden Vorgang als Zeitstrahl; Fristen kommen 7 Tage und 1 Tag vorher per Mail. Gleiche Rechnung doppelt (Mail + Foto) wird als „doppelt?“ markiert.

### Dokumente

Ausweis, Reisepass, Führerschein, Fahrzeugpapiere/HU-Bericht, Urkunden, Zeugnisse, Lohnabrechnungen, Renten- und Bankunterlagen … werden als **Dokument** erkannt (Nummer `DK-JJJJ-00001`, Ablage `Dokumente/<Art>/`). Titel, Inhaber, Aussteller, Nummer und Gültigkeit werden ausgelesen. **Ablage → Dokumente** zeigt alles nach Art sortiert; bei Ablaufdatum kommt eine Mail **90 und 30 Tage** vorher. Passwörter, PINs oder TAN-Listen gehören nicht in die Ablage.

### Garantiescheine

Garantiekarten und Herstellergarantien ohne Betrag werden als **Garantieschein** erkannt (Nummer `GS-JJJJ-00001`, Ablage `Garantien/<Hersteller>/`). Produkt, Modell, Seriennummer und Garantieende werden ausgelesen und der Schein automatisch der passenden Kaufrechnung zugeordnet – deren Garantieende wird dann verlängert. Kommt die Rechnung erst später, wird nachträglich verknüpft. Zuordnung jederzeit im Schein unter „Bearbeiten → Kaufrechnung“ änderbar.

### E-Mail-Import (Web.de → Gmail)

1. Im Apps-Script oben `MAIL_ADRESSE` auf deine Web.de-Adresse setzen (`MAIL_LOESCHEN = true` lässt verarbeitete Weiterleitungen danach in den Gmail-Papierkorb wandern – das Original bleibt bei Web.de).
2. `einrichten` ausführen → Google fragt nach Gmail-Zugriff → alles zulassen. Danach **neue Version bereitstellen**.
3. In Web.de: **Einstellungen → E-Mail → Weiterleitung** (oder Filterregel) an deine Gmail-Adresse. Die Bestätigungsmail in Gmail einmal anklicken.

Alle 15 Minuten holt der Dienst neue weitergeleitete Mails. Ohne Anhang und ohne typische Wörter (Rechnung, Vertrag, Abrechnung, Mahnung …) fliegen sie ohne KI raus; der Rest wird von der KI geprüft. Werbung, Newsletter, Versand- und Login-Mails werden aussortiert, Rechnungen/Verträge/Schreiben als PDF abgelegt (AGB und Widerrufsbelehrungen nicht). Steht die Rechnung nur im Mailtext, wird daraus ein PDF. Einzelne Mails kannst du in Gmail auch von Hand mit dem Label **Belege** markieren.

**Bewusst ablegen:** Steht **„##“** im Betreff (z. B. beim Weiterleiten „WG: ## Termin Heizung“), wird der ganze Mail-Verlauf ohne Werbeprüfung als ein PDF abgelegt – mit allen Anhängen – und von der KI als Schreiben dem passenden Vorgang zugeordnet.

### Extras (✨ oben rechts bzw. „Mehr“ am PC)

- **Frag deine Belege:** freie Fragen wie „Was habe ich dieses Jahr für die Kinder ausgegeben?“ – Antwort plus passende Belege.
- **Jahresrückblick:** dein Jahr als Stories (Gesamtausgaben, Top-Bereiche, Lieblingshändler, größte Anschaffung, Fixkosten).
- **Inventarliste:** alle langlebigen Gegenstände mit Kaufpreis und Beleg, als CSV für die Hausratversicherung.
- **Rückgaben:** Online-Käufe werden erkannt, Widerrufs-/Rückgabefrist mit Mail 3 Tage vorher; „Behalten“ beendet die Erinnerung.
- **Budgets:** Monatslimit je Bereich, im Dashboard orange ab 80 %, rot ab 100 %.
- **Preisentwicklung:** Stückpreise wiederholt gekaufter Artikel im Zeitverlauf.
- **Abo-Finder:** regelmäßige Rechnungen ohne Vertrag → mit einem Tipp als Vertrag anlegen.
- **Steuerpaket:** Übersicht-PDF + ZIP aller markierten Belege in `Steuer/<Jahr>/`.
- Im Beleg: **Reklamieren** (fertiger Mail-Entwurf an den Händler) und **Anleitung suchen** (Link zur offiziellen Bedienungsanleitung per Google-Suche).

Ohne Netz: Scans werden auf dem Handy zwischengespeichert und automatisch hochgeladen, sobald wieder Verbindung besteht.

## Grenzen
- Google Apps Script: max. 6 Minuten je Lauf → pro Durchgang bis zu 15 Belege aus dem Eingang, der Rest beim nächsten Lauf.
- Dateien bis 15 MB.
- Steuer-Markierungen sind Vorschläge der KI, keine Steuerberatung.
