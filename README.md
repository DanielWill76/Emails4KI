# Emails4KI

**Emails4KI** (v1.2.1) ist ein Desktop- und Zusatzprogramm für den **enaio® Client** sowie **Outlook (classic)** (.NET 10, WinForms). Es exportiert markierte E-Mails (`.eml` / `.msg` / `.ima` / `.mim`), bereinigt sie von fremden Zitatverläufen und technischem Ballast und stellt sie als schlanke **UTF-8-Textdateien** für den Skill `e-mail-stil-vorlagen` in **meinGPT** bereit.

## Auf einen Blick

| | |
|---|---|
| **Zweck** | E-Mails aus enaio® und Outlook (classic) bereinigt und vorselektiert als Stilvorlagen für meinGPT bereitstellen |
| **Eingabe** | Markierte Objekte der enaio-Trefferliste (`%i` oder laufende Auswahl) und/oder markierte E-Mails in Outlook (classic) |
| **Ausgabe** | Laufordner `Mailexport_yyyyMMdd_HHmmss` mit `Alle_Mails\` und kuratierter `Auswahl_meinGPT\` (`Absender_JJJJMMTT_Betreff.txt`) |
| **Formate** | `.eml`, `.ima` (ältere enaio-Mails) und `.mim` (OS.5\|ECM-Container) über MimeKit; `.msg` (inkl. RTF-Fallback) über MsgReader |
| **Sicherheit** | Originale bleiben unverändert; Doppelstartschutz (`Mutex`); Arbeitskopie in `_work`, Fehlerfälle in `_fehler` |
| **Plattform** | Windows, .NET 10.0 Windows Desktop Runtime (x64) |

## Funktionen

- **Zwei Quellen, ein Ablauf:** Exportiert sowohl aus dem **enaio® Client** (als Zusatzprogramm mit `%i` oder aus der laufenden Auswahl) als auch direkt aus **Outlook (classic)**. Sind in beiden Clients Mails markiert, fragt Emails4KI nach; geschlossene Clients werden nicht ungewollt gestartet.
- **Qualitätsprüfung je Eintrag:** Ordner, Register und Nicht-Mail-Elemente (Termine, Besprechungsanfragen) sowie Mails mit fachlicher Löschmarkierung (`DeleteFlagField`, je Objekttyp konfigurierbar) oder enaio-Löschvormerkung werden übersprungen und gemeldet.
- **Stil-Bereinigung (`MailStyleCleaner`):** Entfernt `AW:`/`WG:`/`Re:`/`Fwd:` aus dem Betreff sowie fremde Zitatverläufe, Bild-Platzhalter (`[cid:…]`), M365-SafeLinks und Teams-Besprechungsblöcke. Fremde Empfängeradressen und Anhänge werden nicht übernommen.
- **Kuratierte Auswahl (`Auswahl_meinGPT`):** Filtert sehr kurze Mails (`MinBodyChars`, Standard: `40`), entfernt Text-Duplikate, wählt maximal 1 Mail je Thema/Betreff (die aktuellste) und begrenzt auf `MaxSelectedMails` (Standard: `40`, ausgewogener Längen-Mix). Wiederholte identische Firmen-/Signaturblöcke werden ab der 2. Mail gekürzt – die persönliche Grußformel und der Name bleiben überall erhalten.
- **Vollständige Ablage (`Alle_Mails`):** Alle lesbaren E-Mails des Durchlaufs bleiben zusätzlich im Unterordner `Alle_Mails\` erhalten.
- **Sinnvolle Dateinamen:** `<Absender>_<JJJJMMTT>_<Betreff>.txt` (Windows-/Teams-/SharePoint-Zeichen entschärft, Längenbegrenzung, Kollisionsbehandlung) zur automatischen Gruppierung nach Absender und Datum.
- **Robuste Verarbeitung & Fortschritt:** Defekte Mails brechen den Lauf nicht ab, sondern landen im Original in `_fehler`; leere Laufordner werden wieder entfernt. Fortschrittsfenster mit Abbruch- und Aufräumoption sowie Ergebnisdialog mit direktem Zugriff auf Auswahlordner und Tagesprotokoll.

## So sieht es aus

| Während der Verarbeitung | Nach Abschluss |
|---|---|
| ![Fortschrittsfenster](docs/screenshots/gui_verarbeitung.png) | ![Ergebnisdialog](docs/screenshots/gui_ergebnis.png) |

### Beispiel für eine erzeugte Textdatei

`Erika Mustermann_20261201_Einladung zum Workshop.txt`

```text
Betreff: Einladung zum Workshop

Guten Morgen Herr Beispiel,

vielen Dank für die schnelle Rückmeldung. Ich habe den Termin für Dienstag,
den 8. Dezember, um 10:00 Uhr fest eingeplant und sende Ihnen vorab die
kurze Agenda zu.

Herzliche Grüße
Erika Mustermann
```

Antwort-Präfixe (`AW:`, `WG:`), fremde Empfängeradressen, zitierte Mailverläufe und Anhänge werden bewusst nicht übernommen.

## Voraussetzungen & Installation

1. **.NET 10.0 Windows Desktop Runtime (x64)** auf dem Client *(kompatibel mit 32-Bit- und 64-Bit-enaio® Client sowie 32-Bit- und 64-Bit-Outlook classic via Out-of-Process-COM; bei reinen 32-Bit-Umgebungen alternativ `dotnet publish -c Release -r win-x86 --self-contained false`)*.
2. Programmordner (Inhalt von `bin\Release\net10.0-windows`) auf den Client oder eine Freigabe kopieren – inklusive `Emails4KI.json` und `docs\`.
3. Für den enaio® Client: `Emails4KI.exe` als **Zusatzprogramm** mit Parameter **`%i`** einrichten (falsche Parameter wie `%f`/`%p` werden erkannt und gemeldet).
4. Für Outlook (classic): `Emails4KI.exe` ohne Parameter starten (z. B. per Desktop-Verknüpfung). Das neue Outlook (`olk.exe`) wird nicht unterstützt und mit einem Hinweis gemeldet.
5. Optional `Emails4KI.json` anpassen (siehe Konfiguration); Änderungen gelten ab dem nächsten Start.

## Rückgabecodes

| Code | Bedeutung |
|---|---|
| `0` | Lauf abgeschlossen ohne Dokumentfehler (oder bereits laufende Instanz / Benutzerabbruch) |
| `1` | Lauf abgeschlossen, mindestens ein Dokument fehlgeschlagen |
| `2` | Kritischer Fehler oder ungültige `%i`-Übergabekonfiguration |

## Abhängigkeiten

| Paket | Version | Verwendung |
|---|---|---|
| MimeKit | `5.0.0` | Lesen von `.eml`, `.ima` und `.mim`, HTML-zu-Text |
| MsgReader | `6.2.1` | Lesen von `.msg` (inkl. RTF-Fallback) ohne Outlook |
| Microsoft.Extensions.Configuration.* | `10.0.0` | Konfiguration (`Emails4KI.json` + Umgebungsvariablen `EMAILS4KI_`) |
| Microsoft.Extensions.Logging.* | `10.0.0` | Strukturiertes Tagesprotokoll (`DailyFileLoggerProvider`) |

## Anleitungen

| Zielgruppe | HTML | Markdown | Word |
|---|---|---|---|
| Anwender (Fachbereich) | [HTML](docs/Anleitung_Anwender.html) | [MD](docs/Anleitung_Anwender.md) | [DOCX](docs/Anleitung_Anwender.docx) |
| IT & Betrieb | [HTML](docs/Anleitung_IT.html) | [MD](docs/Anleitung_IT.md) | [DOCX](docs/Anleitung_IT.docx) |

Der [Projektplan](docs/Projektplan.md) beschreibt Ziel, Architektur, Auswahlkriterien und Testplan.

## Grafischer Programmablauf

![Programmablauf – Übersicht für Anwender](docs/Programmablauf_Uebersicht.svg)

![Grafischer Programmablauf (Technisch)](docs/Programmablauf.svg)

```mermaid
flowchart TD
    START["enaio (%i / Auswahl) oder Outlook (classic)"] --> CHK{"Prüfung je Element"}
    CHK -->|"Ordner / Register / Termin / Löschflag"| SKIP["Überspringen & Hinweis"]
    CHK -->|"Mail"| READ["Lesen (.eml/.ima/.mim/.msg) & Stil-Bereinigung"]
    READ -->|"Defekt"| ERR["Original nach _fehler"]
    READ -->|"OK"| ALL[("Alle_Mails: Absender_Datum_Betreff.txt")]
    ALL --> SEL{"Zielführend für meinGPT?<br/>(>= 40 Zeichen, kein Duplikat,<br/>1x je Betreff, max. 40)"}
    SEL -->|"Ja + Signatur-Deduplizierung"| GPT[("Auswahl_meinGPT: kuratierte TXTs")]
    SEL -->|"Nein"| INFO["Bleibt nur in Alle_Mails (Hinweis im Dialog)"]
    ERR --> DLG["Ergebnisdialog & Öffnen von Auswahl_meinGPT"]
    GPT --> DLG
    INFO --> DLG
```

```text
enaio® Client (%i / Auswahl) oder Outlook (classic)
        |
        v
%USERPROFILE%\Downloads\Mail_Export\
  \-- Mailexport_yyyyMMdd_HHmmss\                  <- Laufordner (wird entfernt, falls leer)
        |-- Alle_Mails\                            <- alle bereinigten Einzel-TXTs
        |     \-- Absender_JJJJMMTT_Betreff.txt
        |-- Auswahl_meinGPT\                       <- kuratierte Auswahl (öffnet sich automatisch)
        |     \-- Absender_JJJJMMTT_Betreff.txt
        |-- _work\                                 <- Arbeitskopien (wird immer entfernt)
        \-- _fehler\                               <- nur bei nicht konvertierbaren Originalen

%LOCALAPPDATA%\Emails4KI\Logs\Emails4KI-JJJJ-MM-TT.log   <- Protokoll (30 Tage)
```

## Ablauf

1. Der Nutzer markiert E-Mails in enaio® oder im klassischen Outlook und startet Emails4KI (per Zusatzprogramm `%i` oder direkt). Ein lokaler `Mutex` verhindert Doppelstarts.
2. Pro Lauf entsteht ein Ordner `<ExportPath>\Mailexport_yyyyMMdd_HHmmss` (`RunFolderPattern`) mit `Alle_Mails\` und `Auswahl_meinGPT\`.
3. Je Eintrag werden geprüft: Ordner, Register, Nicht-Mail-Elemente (Termine), fachliche Löschmarkierung (`DeleteFlagField`) und enaio-Löschvormerkung.
4. Die Mail wird über `_work\` eingelesen (`.eml`/`.ima`/`.mim` per MimeKit, `.msg` per MsgReader), vom Zitatverlauf und technischen Artefakten bereinigt (`MailStyleCleaner`) und als `<Absender>_<JJJJMMTT>_<Betreff>.txt` (UTF-8) in `Alle_Mails\` gespeichert.
5. Anschließend erstellt Emails4KI in `Auswahl_meinGPT\` die kuratierte Auswahl (Mindestlänge, keine Duplikate, 1 Mail je Thema, max. `MaxSelectedMails`, Signatur-Deduplizierung ab der 2. Mail).
6. Nicht konvertierbare Originale landen in `_fehler\`. `_work\` und komplett leere Laufordner werden am Ende entfernt; der Ergebnisdialog öffnet standardmäßig `Auswahl_meinGPT\`.

## Projektstruktur

- `Emails4KI.sln` / `Emails4KI.csproj` – Hauptprojekt (.NET 10 Windows / WinForms, v1.2.1)
- `Program.cs` – Start, Single-Instance-Mutex, Fehlerbehandlung, Rückgabecodes
- `ExportProgressForm.cs` / `ExportSummaryForm.cs` – Fortschrittsfenster (STA-Worker), Quellenwahl und Ergebnisdialog
- `ExportRunner.cs` – Zweistufiger Export (`Alle_Mails` + Kuratierung nach `Auswahl_meinGPT`, Fehlerordner, Cleanup)
- `EnaioClient.cs` / `OutlookClient.cs` – COM-Automation (Late Binding) hinter `IEnaioClient`
- `ParameterParser.cs` – `%i`-Datei- und Direktparameter-Parser inkl. Fehlererkennung für `%f`/`%p`/`%o`/`%g`
- `MailToTextConverter.cs` / `MailStyleCleaner.cs` – Mail-Parsing (`.eml`/`.ima`/`.mim`/`.msg`), Textbereinigung, Signatur-Deduplizierung und Auswahlkriterien
- `FileNameBuilder.cs` – Dateinamen `<Absender>_<JJJJMMTT>_<Betreff>.txt`, Zeichenbereinigung, Kollisionsschutz
- `ExportConfig.cs` / `LoggingSettings.cs` / `Logger.cs` / `DailyFileLoggerProvider.cs` – Konfiguration (`Emails4KI.json`) und Tagesprotokoll
- `docs/` – Anleitungen (HTML/MD/DOCX), Ablaufgrafiken (SVG), Screenshots und `Projektplan.md`
- `tests/Emails4KI.Tests/` – Automatisierte Offline-Unit-Tests und optionaler Live-Test

## Konfiguration (`Emails4KI.json`)

Alle Werte können über Umgebungsvariablen mit dem Präfix `EMAILS4KI_` überschrieben werden (z. B. `EMAILS4KI_FileLogging__Directory` oder `EMAILS4KI_MaxSelectedMails`).

| Schlüssel | Bedeutung |
|---|---|
| `ExportPath` | Gemeinsamer Basisordner (Standard: `%USERPROFILE%\Downloads\Mail_Export`) |
| `RunFolderPattern` | Datumsmuster des Laufordners, Festtext in Hochkommas (Standard: `'Mailexport'_yyyyMMdd_HHmmss`) |
| `DeleteFlagField` | Fachliches enaio-Löschfeld (Standard: `zahl1`) |
| `DeleteFlagFieldByType` | Abweichendes Löschfeld je Objekttyp-ID, z. B. `{ "65537": "zahl2" }` |
| `CheckSystemDeleteFlag` | enaio-Löschvormerkung prüfen (`CheckObjectAccess = 8`, Standard: `true`) |
| `MaxFileNameLength` | Maximale Dateinamenlänge inkl. Endung (Standard: `140`, mind. `20`) |
| `Utf8Bom` | Textdateien mit UTF-8-BOM schreiben (Standard: `true`) |
| `StripQuotedHistory` | Zitierte Verläufe, SafeLinks, Teams-Blöcke und Bild-Platzhalter entfernen (Standard: `true`) |
| `DeduplicateSignatures` | Wiederholte identische Firmen-/Signaturblöcke ab 2. Mail in `Auswahl_meinGPT` kürzen (Standard: `true`) |
| `MinBodyChars` | Mindestlänge des bereinigten eigenen Mailtexts in Zeichen für `Auswahl_meinGPT` (Standard: `40`) |
| `MaxSelectedMails` | Maximale Anzahl Mails in `Auswahl_meinGPT` (Standard: `40`, `0` = unbegrenzt) |
| `AutoOpenExportFolders` | Auswahlordner nach dem Export automatisch im Explorer öffnen (Standard: `true`) |
| `FileLogging.Directory` / `RetentionDays` | Logverzeichnis (`%LOCALAPPDATA%\Emails4KI\Logs`) und Aufbewahrungsdauer (Standard: `30` Tage) |

- **Standard-Logverzeichnis:** `%LOCALAPPDATA%\Emails4KI\Logs`
- **Logdatei:** `Emails4KI-JJJJ-MM-TT.log` (Aufbewahrung standardmäßig 30 Tage)

## Build & Tests

```powershell
dotnet build Emails4KI.sln -c Release
dotnet run --project tests\Emails4KI.Tests\Emails4KI.Tests.csproj -c Release
```

Optional: Live-Tests gegen einen laufenden enaio Client (Objekte markieren, dann ausführen):

```powershell
dotnet run --project tests\Emails4KI.Tests\Emails4KI.Tests.csproj -c Release -- --live
powershell -ExecutionPolicy Bypass -File tests\enaio-com-probe.ps1
```
