# Projektplan Emails4KI

Stand: Dezember 2026 · Nach dem Phasenmodell des Skills `projekt-standard` gepflegt (Zielversion 1.2.1).

## Arbeitsstand

- **Stand:** Phase 3 (Doku für v1.2.1) abgeschlossen – `README.md`, Ablaufgrafiken (`Programmablauf_Uebersicht.svg`, `Programmablauf.svg`), GUI-Screenshots sowie `Anleitung_Anwender` und `Anleitung_IT` (je HTML/MD/DOCX) sind vollständig auf Stand v1.2.1 (Dezember 2026) aktualisiert und ins Release-Verzeichnis übernommen.
- **Offen:** Optionaler 32-Bit-Publish (`win-x86`), falls auf Ziel-Clients ausschließlich die 32-Bit-.NET-10-Desktop-Runtime bereitgestellt wird; Commit/Push nach Freigabe.
- **Nächster Schritt:** Bereitstellung von `bin\Release\net10.0-windows\` (inkl. `docs\`) auf den Clients bzw. Freigabe zum Commit.

## 1. Ziel und Zielgruppe

- **Was:** Desktop- und Zusatzprogramm (`Emails4KI.exe`) für den **enaio® Client** und **Outlook (classic)**, das markierte E-Mails in bereinigte UTF-8-Textdateien umwandelt.
- **Für wen:** Ca. 50 Anwender:innen (gelegentliche Nutzung mehrmals pro Woche), die E-Mails im eigenen Schreibstil oder Team-Stil über den Skill `e-mail-stil-vorlagen` in **meinGPT** verfassen lassen möchten.
- **Wozu:** E-Mails ohne fremde Zitatverläufe, ohne wiederholte Firmen-Signaturblöcke, ohne fremde Empfängeradressen und ohne Dateiformat-Ballast als saubere Stilvorlagen bereitstellen – vorselektiert in einem eigenen Auswahlordner.

## 2. Eingabe und Ausgabe

| | |
| :--- | :--- |
| **Eingabe** | 1) Mit Parameter `%i` aus enaio: Textdatei mit `ID,Typ` je Zeile.<br>2) Ohne Parameter: aktuelle Markierung aus laufendem **Outlook (classic)** und/oder laufendem **enaio Client** (ohne geschlossene Clients neu zu starten; bei beidseitiger Auswahl Rückfrage). |
| **Mailformate** | `.eml`, `.ima` (ältere enaio-Mails, RFC 822) und `.mim` (OS.5\|ECM-Container inkl. `MessagePart`/`MimePart`) über MimeKit; `.msg` (inkl. `BodyRtf`-Fallback) über MsgReader. |
| **Zielordner** | Gemeinsamer Basisordner `%USERPROFILE%\Downloads\Mail_Export`, darin je Lauf `Mailexport_yyyyMMdd_HHmmss\` mit:<br>• `Alle_Mails\` – alle konvertierten Einzel-TXTs<br>• `Auswahl_meinGPT\` – kuratierte, zielführende Einzel-TXTs für den Skill (wird am Ende im Explorer geöffnet)<br>• `_fehler\` – nur bei nicht konvertierbaren Originaldateien |
| **Dateiname & Inhalt** | `<Absender>_<JJJJMMTT>_<Betreff>.txt` (UTF-8 mit BOM); Inhalt: nur `Betreff: <bereinigter Betreff ohne AW:/WG:>` + Leerzeile + bereinigter eigener Mailtext. |
| **Rückgabecodes** | `0` ok (oder bereits laufende Instanz / Benutzerabbruch), `1` mindestens ein Dokument fehlgeschlagen, `2` kritischer Fehler / ungültige `%i`-Konfiguration |

## 3. Ablauf und Kriterien für die Textdateien

1. **Einzelinstanz & Quelle:** Lokaler `Mutex` verhindert Doppelstarts. Quelle (enaio `%i`, laufendes Outlook oder laufendes enaio) wird ermittelt; bei falscher enaio-Einrichtung (`%f`/`%p` statt `%i`) oder aktivem „New Outlook“ (`olk.exe`) erscheint ein gezielter Hinweis.
2. **Prüfung je Eintrag:** Ordner, Register und Nicht-Mail-Elemente (Termine/Besprechungen) sowie Mails mit fachlicher Löschmarkierung (`DeleteFlagField`) oder enaio-Löschvormerkung werden übersprungen.
3. **Konvertierung & Stil-Bereinigung (`MailStyleCleaner`):**
   - Datum in lokale Zeit (`ToLocalTime()`), bei `.msg` Fallback `SentOn ?? ReceivedOn` sowie `BodyRtf`-Fallback.
   - Betreff von führenden Antwort-/Weiterleitungspräfixen (`AW:`, `WG:`, `Re:`, `Fwd:`, `Antw:`, `Wtr:`) befreien.
   - Zitierte Antwort-/Weiterleitungsverläufe (`-----Ursprüngliche Nachricht-----`, Antwort-Headerblöcke `Von: … Gesendet: …`, `Am … schrieb …:`, `>`-Zitate), Bild-Platzhalter (`[cid:…]`), M365-SafeLinks, Teams-Besprechungsblöcke und mehrfache Leerzeilen entfernen.
4. **Ablage & Auswahl für meinGPT:**
   - Chronologische Sortierung (neueste zuerst).
   - Alle lesbaren Mails (mit nicht-leerem Inhalt) werden in `Alle_Mails\` gespeichert.
   - Für `Auswahl_meinGPT\` werden automatisch die zielführenden Mails ausgewählt:
     1. **Mindestlänge:** mindestens `MinBodyChars` (Standard: `40`) Zeichen eigener Text nach Abzug von Zitatverlauf und Signaturblock (sortiert reine *„Danke“*- / *„z. K.“*-Weiterleitungen aus).
     2. **Keine Duplikate:** keine identischen bereinigten Mailtexte.
     3. **Themen-Vielfalt:** maximal 1 Mail pro identischem bereinigtem Betreff (die aktuellste gehaltvolle Mail eines Threads).
     4. **Mengenbegrenzung & Längen-Mix:** maximal `MaxSelectedMails` (Standard: `40`, `0` = unbegrenzt) Mails, bei Überschreitung ausgewogener Mix aus kurzen, mittleren und längeren Mails (neueste bevorzugt).
   - **Signatur-Deduplizierung:** In `Auswahl_meinGPT\` behält die erste (aktuellste) Mail ihre vollständige Signatur; kehrt derselbe mehrzeilige Firmen-/Adressblock unterhalb der persönlichen Grußformel in den weiteren Mails identisch wieder, wird nur dieser wiederholte Block entfernt (Grußformel + Name bleiben überall erhalten).
5. **Abschluss:** Wurden überhaupt keine Dateien erzeugt, wird der leere Laufordner wieder entfernt. Sonst öffnet sich nach dem Ergebnisdialog automatisch `Auswahl_meinGPT\` (Fallback: `Alle_Mails\`).

```mermaid
flowchart TD
    START["enaio (%i / Auswahl) oder Outlook (classic)"] --> CHK{"Prüfung je Element"}
    CHK -->|"Ordner / Termin / Löschflag"| SKIP["Überspringen & Hinweis"]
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

## 4. Architektur

| Klasse | Aufgabe |
| :--- | :--- |
| `Program` | Start, Single-Instance-Mutex, Fehlerbehandlung, Öffnen des Zielordners, Rückgabecodes |
| `ExportProgressForm`, `ExportSummaryForm` | Fortschrittsfenster (STA-Worker), Quellenwahl und Ergebnisdialog mit Statistik & Hinweisen |
| `ExportRunner` | Zweistufiger Ablauf (Einlesen/Bereinigen -> `Alle_Mails` + Kuratierung nach `Auswahl_meinGPT`), Aufräumen leerer Ordner |
| `IEnaioClient`, `EnaioClient`, `OutlookClient` | COM-Zugriff auf laufenden enaio Client bzw. laufendes klassisches Outlook hinter gemeinsamem Interface |
| `ParameterParser` | `%i`-Datei und Direktübergabe lesen, Erkennung ungültiger Pfadparameter (`%f`/`%p`/`%o`/`%g`) |
| `MailToTextConverter` | Einlesen von `.eml`/`.ima`/`.mim`/`.msg` inkl. Absendername, Lokalzeit und RTF/HTML-zu-Text |
| `MailStyleCleaner` | Betreff-Bereinigung, Zitat-/Artefakt-Entfernung, Signatur-Deduplizierung und Auswahllogik für meinGPT |
| `FileNameBuilder` | Dateinamen `<Absender>_<JJJJMMTT>_<Betreff>.txt` bereinigen, Längenbegrenzung, Kollisionsschutz |
| `ExportConfig`, `LoggingSettings`, `Logger` | Konfiguration (`Emails4KI.json` + `EMAILS4KI_`-Umgebungsvariablen) und Tagesprotokoll |

## 5. Konfiguration und Logging

- Datei `Emails4KI.json` neben der EXE, überschreibbar per Umgebungsvariable (`EMAILS4KI_`).
- Schlüssel: `ExportPath` (`%USERPROFILE%\Downloads\Mail_Export`), `RunFolderPattern` (`'Mailexport'_yyyyMMdd_HHmmss`), `DeleteFlagField` (`zahl1`), `DeleteFlagFieldByType`, `CheckSystemDeleteFlag` (`true`), `MaxFileNameLength` (`140`), `Utf8Bom` (`true`), `StripQuotedHistory` (`true`), `DeduplicateSignatures` (`true`), `MinBodyChars` (`40`), `MaxSelectedMails` (`40`), `AutoOpenExportFolders` (`true`).
- Protokoll: `%LOCALAPPDATA%\Emails4KI\Logs\Emails4KI-yyyy-MM-dd.log` (30 Tage Aufbewahrung).

## 6. Testplan & Pflichtpunkte für Phase 3 (Doku)

- **Offline-Unit-Tests (`tests\Emails4KI.Tests`):** Dateinamensbau mit Absender vorne, Konfiguration (`MaxSelectedMails`, Defaults), Parameter-Parser, `.eml`/`.ima`/`.mim` (`MessagePart` & `MimePart`)/`.msg`-Konvertierung, Zitat- und `AW:/WG:`-Bereinigung, Signatur-Deduplizierung, Kuratierung `Alle_Mails` vs. `Auswahl_meinGPT` (Mindestlänge, Duplikate, Themen-Deduplizierung, Limit `MaxSelectedMails`), Entfernen leerer Laufordner, Abbruch & Cleanup.
- **Live-Test:** Export echter Mails aus Outlook (classic) und enaio; Prüfung von Anzahl, Dateinamen, Textinhalt und Log-Warnungen.
- **Wichtig für Phase 3 (Doku nach Freigabe):** In `Anleitung_Anwender` (HTML/MD/DOCX) und `README.md` die **Kriterien für die Erstellung und Auswahl der Textdateien** (`Alle_Mails` vs. `Auswahl_meinGPT`, Zitat-/Signatur-Bereinigung, Absender im Dateinamen) klar und allgemeinverständlich für Anwender erklären!

## 7. Lehren aus dem Projekt

- COM-Ausgabeparameter bei Late Binding als `null` übergeben (`ref ""` scheitert).
- Im parameterlosen Modus geschlossene Clients (enaio/Outlook) nicht per `Activator.CreateInstance` ungewollt starten, sondern vorher prüfen, ob der Client läuft (der enaio Rich Client läuft als `ax.exe` – Prozessname dynamisch über `HKCR\optimal_AS.Application\CLSID` -> `LocalServer32` ermitteln); COM-Zwischenobjekte (`Explorer`, `Selection`) explizit freigeben.
- Datumsmuster: fester Text in Hochkommas (`'Mailexport'_…`), sonst verschwindet das `t`.
- Dateiendung ist kein Mailkriterium: ältere Mails liegen als `.ima` bzw. `.mim` vor.
- Für Stil-Skills in meinGPT müssen fremde Zitatketten und mehrfach wiederholte Firmensignaturen entfernt werden, während die vollständige Signatur einmalig (in der aktuellsten Mail) und die persönliche Grußformel in jeder Mail erhalten bleiben muss.
