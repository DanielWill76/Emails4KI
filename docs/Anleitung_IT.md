# Emails4KI – IT- und Betriebsanleitung

*Installation, Konfiguration, Architektur und Fehlersuche (v1.2.1)*


## ↗ Überblick

**Emails4KI** (v1.2.1) ist eine .NET-10-WinForms-Anwendung (`Emails4KI.exe`) für den **enaio® Client** und **Outlook (classic)**. Sie liest markierte E-Mails per COM-Automation (Late Binding, dedizierter STA-Thread, Doppelstartschutz per `Mutex`), bereinigt den Text für den meinGPT-Stil-Skill (`MailStyleCleaner`) und schreibt UTF-8-Textdateien in `Alle_Mails\` sowie kuratiert in `Auswahl_meinGPT\`. Formate: `.eml`, `.ima` und `.mim` (OS.5|ECM-Container) über MimeKit, `.msg` (inkl. `BodyRtf`-Fallback) über MsgReader.


## ↗ Installation & Betrieb


### 1. Voraussetzungen

- **.NET 10.0 Windows Desktop Runtime (x64 / 64-Bit)** auf dem Client (der Standard-Build erzeugt einen 64-Bit-AppHost `Emails4KI.exe`).
- Kompatibel mit **32-Bit- und 64-Bit-enaio® Client** (`ax.exe` / `ax64.exe`) sowie **32-Bit- und 64-Bit-Outlook (classic)**, da beide über Out-of-Process-COM (`LocalServer32`) angesprochen werden.
- Für den Aufruf aus enaio®: Einrichtung als Zusatzprogramm mit Parameter `%i`. Falsche Parameter (z. B. `%f`, `%p`) werden erkannt und gemeldet.
- Das neue Outlook (`olk.exe`) besitzt keine COM-Schnittstelle; Emails4KI erkennt es und zeigt einen gezielten Hinweis.

> **Hinweis zu 32-Bit-Umgebungen:** Falls auf Clients ausschließlich die 32-Bit-Runtime (x86) installiert ist, lässt sich das Programm mit `dotnet publish Emails4KI.csproj -c Release -r win-x86 --self-contained false` als 32-Bit-EXE bereitstellen.


### 2. Bereitstellen

- Inhalt von `bin\Release\net10.0-windows` (inkl. `Emails4KI.json` und `docs\`) auf den Client oder eine Freigabe kopieren.
- Im enaio® Client als Zusatzprogramm mit Parameter `%i` eintragen.
- Für den Export aus Outlook (classic) optional eine Verknüpfung auf `Emails4KI.exe` (ohne Parameter) auf Desktop oder Startmenü ablegen.

> **Hinweis:** Konfigurationsänderungen in `Emails4KI.json` greifen beim nächsten Programmstart. Backslashes in JSON-Pfaden müssen verdoppelt werden (`\\`).


### 3. Konfiguration (`Emails4KI.json`)

| Schlüssel | Bedeutung |
|---|---|
| `ExportPath` | Gemeinsamer Basisordner (Standard: %USERPROFILE%\Downloads\Mail_Export) |
| `RunFolderPattern` | Muster des Laufordners (Standard: 'Mailexport'_yyyyMMdd_HHmmss) |
| `DeleteFlagField` | Fachliches enaio-Löschfeld (Standard: zahl1) |
| `DeleteFlagFieldByType` | Abweichendes Löschfeld je Objekttyp-ID, z. B. { "65537": "zahl2" } |
| `CheckSystemDeleteFlag` | enaio-Löschvormerkung prüfen (CheckObjectAccess = 8, Standard: true) |
| `MaxFileNameLength` | Maximale Dateinamenlänge inkl. Endung (Standard: 140, mind. 20) |
| `Utf8Bom` | UTF-8 mit BOM schreiben (Standard: true) |
| `StripQuotedHistory` | Zitierte Verläufe, SafeLinks, Teams-Blöcke & Bild-Platzhalter entfernen (Standard: true) |
| `DeduplicateSignatures` | Wiederholte identische Firmen-/Signaturblöcke ab 2. Mail in Auswahl_meinGPT kürzen (Standard: true) |
| `MinBodyChars` | Mindestlänge des eigenen Mailtexts in Zeichen für Auswahl_meinGPT (Standard: 40) |
| `MaxSelectedMails` | Maximale Anzahl Mails in Auswahl_meinGPT (Standard: 40, 0 = unbegrenzt) |
| `AutoOpenExportFolders` | Vorbelegung: Auswahlordner beim Schließen im Explorer öffnen (Standard: true) |
| `FileLogging.Directory / RetentionDays` | Logordner (%LOCALAPPDATA%\Emails4KI\Logs) und Aufbewahrung in Tagen (Standard: 30) |

> **Umgebungsvariablen:** Alle Schlüssel lassen sich per Umgebungsvariable mit Präfix `EMAILS4KI_` überschreiben, z. B. `EMAILS4KI_FileLogging__Directory` oder `EMAILS4KI_MaxSelectedMails`.


### 4. Protokoll, Rückgabecodes & Fehlersuche

- **Logdatei:** `%LOCALAPPDATA%\Emails4KI\Logs\Emails4KI-JJJJ-MM-TT.log` (Standard: 30 Tage Aufbewahrung).
- **Log-Level:** über `Logging:LogLevel:Default` (Standard: `Information`).
- **Rückgabecodes:** `0` = ok / Benutzerabbruch / bereits laufende Instanz, `1` = Dokumentfehler, `2` = kritischer Fehler oder ungültige `%i`-Konfiguration.
- **Ordner je Lauf:** `Alle_Mails\`, `Auswahl_meinGPT\`, optional `_fehler\`. Der Arbeitsordner `_work\` sowie komplett leere Laufordner werden am Ende immer entfernt.

![Ergebnisdialog nach Abschluss des Exports](screenshots/gui_ergebnis.png)

*Ergebnisdialog nach Abschluss des Exports*


### 5. Build & Tests

```powershell
dotnet build Emails4KI.sln -c Release
dotnet run --project tests\Emails4KI.Tests\Emails4KI.Tests.csproj -c Release
```

Optionaler Live-Test gegen einen laufenden enaio® Client (Objekte markieren, dann ausführen):

```powershell
dotnet run --project tests\Emails4KI.Tests\Emails4KI.Tests.csproj -c Release -- --live
powershell -ExecutionPolicy Bypass -File tests\enaio-com-probe.ps1
```


## ↗ Häufige Fragen (FAQ)


**Wird die 32-Bit- oder die 64-Bit-Version von .NET 10 benötigt?**

Für den Standard-Release-Build wird die **.NET 10.0 Windows Desktop Runtime (x64 / 64-Bit)** benötigt. Sie arbeitet problemlos auch mit 32-Bit-enaio® (`ax.exe`) und 32-Bit-Outlook zusammen.


**Wo finde ich Details zu einem Fehlerlauf?**

Im Tagesprotokoll unter `%LOCALAPPDATA%\Emails4KI\Logs` sowie direkt über die Schaltfläche „Protokoll öffnen“ im Ergebnisdialog. Nicht lesbare Originale liegen im Ordner `_fehler`.


**Wie wird ein anderes Löschfeld je Archiv gesetzt?**

Über `DeleteFlagFieldByType` in der `Emails4KI.json`, z. B. `{ "65537": "zahl2" }`.


**Wie lassen sich die Auswahlkriterien für meinGPT anpassen?**

Über `MinBodyChars` (Standard: 40), `MaxSelectedMails` (Standard: 40, `0` = unbegrenzt), `StripQuotedHistory` und `DeduplicateSignatures`.


**Wo ist der Ablauf grafisch und architektonisch dokumentiert?**

In der `README.md`, den Grafiken `Programmablauf.svg` und `Programmablauf_Uebersicht.svg` sowie im `Projektplan.md`.


---
VolkswagenStiftung · Emails4KI – IT- und Betriebsanleitung · Stand: Dezember 2026