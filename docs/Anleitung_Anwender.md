# Emails4KI – Anwenderanleitung

*E-Mails aus enaio® und Outlook (classic) als bereinigte Stilvorlagen für meinGPT exportieren*


## ↗ Überblick

**Emails4KI** exportiert markierte E-Mails aus dem **enaio® Client** oder aus **Outlook (classic)** als schlanke, bereinigte Textdateien. Die Dateien sind direkt auf den Skill `e-mail-stil-vorlagen` in **meinGPT** zugeschnitten, damit E-Mails im eigenen Schreibstil oder Team-Stil formuliert werden können.


## ↗ Schritt-für-Schritt-Anleitung


### 1. E-Mails markieren

1. Im **enaio® Client** (Trefferliste) oder in **Outlook (classic)** die gewünschten E-Mails markieren – gerne mehrere auf einmal.
2. Möglichst nur echte E-Mails markieren (Ordner, Register, Termine oder Besprechungen werden automatisch übersprungen).

> **Hinweis zu Outlook:** Unterstützt wird das klassische Outlook. Das „neue Outlook“ unterstützt keinen direkten Export – nutzen Sie dafür bitte das klassische Outlook oder exportieren Sie die Mails direkt aus enaio®.


### 2. Emails4KI starten

1. **Aus enaio®:** Zusatzprogramm **Emails4KI** im enaio®-Menü aufrufen.
2. **Aus Outlook (classic) oder ohne Parameter:** `Emails4KI.exe` direkt starten (z. B. per Desktop-Verknüpfung). Sind in enaio® und Outlook gleichzeitig Mails markiert, fragt das Programm nach, welche Quelle exportiert werden soll.
3. Das Fortschrittsfenster zeigt den aktuellen Stand. Über **Abbrechen** lässt sich der Lauf jederzeit stoppen (bereits erzeugte Dateien können auf Wunsch wieder aufgeräumt werden).

![Fortschrittsfenster während der Verarbeitung](screenshots/gui_verarbeitung.png)

*Fortschrittsfenster während der Verarbeitung*


### 3. Ergebnis prüfen

- Der Ergebnisdialog zeigt die Quelle, die Gesamtzahl konvertierter Mails (`Alle_Mails`), die kuratierte Auswahl (`Auswahl_meinGPT`) sowie eventuelle Hinweise.
- Über **Auswahlordner öffnen** oder **Protokoll öffnen** gelangen Sie direkt zu den Dateien bzw. zum Tagesprotokoll.
- Die Option „Auswahlordner beim Schließen automatisch öffnen“ ist bereits angehakt.

> **Hinweis:** In enaio® als gelöscht markierte oder zum Löschen vorgemerkte Mails werden bewusst **übersprungen**. Original-Mails bleiben immer unverändert.

![Ergebnisdialog nach Abschluss des Exports](screenshots/gui_ergebnis.png)

*Ergebnisdialog nach Abschluss des Exports*


### 4. Dateien in meinGPT verwenden

- **Ablageort:** `Downloads\Mail_Export\Mailexport_Datum_Uhrzeit\`
- **Ordner `Auswahl_meinGPT`:** Öffnet sich automatisch und enthält die vorselektierten Textdateien – diese direkt im Skill `e-mail-stil-vorlagen` hochladen.
- **Ordner `Alle_Mails`:** Enthält zum Nachschlagen alle lesbaren E-Mails des Durchlaufs.
- **Dateiname:** `Absender_JJJJMMTT_Betreff.txt` (z. B. `Erika Mustermann_20261201_Einladung zum Workshop.txt`).
- **Inhalt:** Bereinigter Betreff und eigener Mailtext – ohne fremde Empfängeradressen und ohne Anhänge.


## ↗ Wie werden die Textdateien aufbereitet und ausgewählt?

Damit meinGPT Ihren tatsächlichen Schreibstil erkennt und nicht durch fremde Zitate oder doppelte Signaturblöcke verfälscht wird, bereitet Emails4KI jede Mail automatisch auf und stellt im Ordner `Auswahl_meinGPT` eine gezielte Auswahl zusammen:

- **1. Textbereinigung (in allen Dateien):** Antwort-Präfixe (`AW:`, `WG:`, `Re:`, `Fwd:`) werden aus dem Betreff entfernt. Fremde Antwort-/Weiterleitungsverläufe, Bild-Platzhalter, Teams-Besprechungsblöcke und lange Sicherheits-Links werden herausgefiltert.
- **2. Mindestlänge (ab 40 Zeichen):** Sehr kurze Mails mit weniger als 40 Zeichen eigenem Text (z. B. „Danke!“ oder „z. K.“) liefern kaum Stilmerkmale und bleiben nur in `Alle_Mails`.
- **3. Keine Duplikate & Themen-Vielfalt:** Identische Mailtexte werden nur einmal übernommen. Bei mehreren Mails zum selben Betreff wählt Emails4KI die aktuellste gehaltvolle Mail aus.
- **4. Ausgewogene Menge & Signatur-Kürzung:** Maximal 40 Mails in einem Mix aus kurzen, mittleren und längeren Texten (neueste bevorzugt). Die aktuellste Mail behält die komplette Signatur; kehrt derselbe Firmen-/Adressblock danach identisch wieder, wird er gekürzt – Ihre persönliche Grußformel und Ihr Name bleiben überall erhalten.


## ↗ Häufige Fragen (FAQ)


**Es erscheint „Es wurden weder im enaio Client noch im klassischen Outlook Elemente ausgewählt“.**

Bitte zuerst E-Mails in der enaio-Trefferliste oder im klassischen Outlook markieren und das Programm erneut starten. Geschlossene Programme werden von Emails4KI nicht automatisch gestartet.


**Warum liegen in „Auswahl_meinGPT“ weniger Dateien als in „Alle_Mails“?**

Das ist gewollt: Sehr kurze Mails, doppelte Texte, mehrere Mails zum selben Betreff oder Mails oberhalb des Limits (Standard: 40) bleiben in `Alle_Mails` und werden nicht in `Auswahl_meinGPT` übernommen. Die Gründe zeigt der Ergebnisdialog an.


**Was passiert, wenn in enaio® und Outlook gleichzeitig Mails markiert sind?**

Beim direkten Start ohne Parameter fragt Emails4KI in einem kurzen Dialog nach, ob die Markierung aus Outlook (classic) oder aus dem enaio® Client exportiert werden soll.


**Eine Mail fehlt im Ergebnis.**

Sie war vermutlich als gelöscht markiert, in enaio® zum Löschen vorgemerkt, kein Mail-Element (z. B. ein Termin) oder hatte keinen Textinhalt. Details stehen im Ergebnisdialog und im Protokoll.


**Eine Mail konnte nicht umgewandelt werden.**

Das Original wird zur Prüfung in den Unterordner `_fehler` des Laufordners gelegt und im Ergebnisdialog gemeldet. Alle übrigen Mails werden trotzdem normal exportiert.


**Werden Anhänge oder Empfängeradressen exportiert?**

Nein. Die Textdateien enthalten bewusst nur den bereinigten Betreff und Ihren eigenen Mailtext – keine Dateianhänge und keine fremden E-Mail-Adressen.


---
VolkswagenStiftung · Emails4KI – Anwenderanleitung · Stand: Dezember 2026