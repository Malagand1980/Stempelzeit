# Stempelzeit mit Google Sheets (ohne Excel)

Wer kein Excel hat, kann die Zeiten aus der Stempelzeit-App auch in **Google Sheets** (kostenlos, im Browser) übernehmen. Die Tabellen rechnen genauso wie die Excel-Vorlagen: Rundung, Pausen, Überstunden, Urlaub, Feiertage (Baden-Württemberg) und beim Minijob die Minijob-Grenze mit Übertrag in den nächsten Monat.

Du brauchst nur ein Google-Konto und einen PC oder Laptop (für die Einrichtung).

In diesem Ordner liegen:

| Datei | wofür |
|---|---|
| `Hauptjob Zeiterfassung (Google Sheets).xlsx` | leere Hauptjob-Tabelle (Januar 2026 bis Dezember 2027, weitere Monate entstehen beim Import von selbst) |
| `Minijob Zeiterfassung (Google Sheets).xlsx` | leere Minijob-Tabelle (Januar 2026 bis Dezember 2027) |
| `Stempelzeit.gs` | das Import-Skript, gilt für beide Tabellen |

## 1. Tabelle in Google Sheets öffnen

1. Die passende `.xlsx`-Datei herunterladen (Datei anklicken → Download-Knopf).
2. <https://drive.google.com> öffnen → **Neu** → **Datei hochladen** → die `.xlsx` wählen.
3. Die hochgeladene Datei doppelklicken. Sie öffnet sich in Google Sheets.
4. **Wichtig:** Oben **Datei** → **Als Google Tabellen speichern**. Es öffnet sich eine Kopie ohne „.XLSX“-Schild neben dem Namen. Mit dieser Kopie weiterarbeiten (die hochgeladene .xlsx kannst du löschen). Nur in einer echten Google-Tabelle läuft das Skript.
5. Einmal prüfen: **Datei** → **Einstellungen** → **Gebietsschema: Deutschland**. Dann stehen Datum, Komma und € richtig da.

## 2. Import-Skript einbauen (einmalig, ca. 2 Minuten)

1. In der Google-Tabelle oben **Erweiterungen** → **Apps Script**. Ein neuer Tab öffnet sich mit etwas Text (`function myFunction() …`).
2. Diesen Text komplett löschen.
3. Die Datei [`Stempelzeit.gs`](Stempelzeit.gs) öffnen, auf GitHub rechts oben auf **Copy raw file** (zwei Kästchen) klicken und im Apps-Script-Tab einfügen.
4. Oben auf das Disketten-Symbol **Speichern** klicken. Den Apps-Script-Tab kannst du schließen.
5. Die Google-Tabelle neu laden (F5). Nach ein paar Sekunden erscheint oben neben „Hilfe“ das Menü **Zeiten importieren**.

Beim **ersten** Klick auf das Menü fragt Google nach einer Berechtigung:

1. **Weiter** bzw. **Berechtigungen prüfen** → dein Google-Konto wählen.
2. Kommt „Google hat diese App nicht überprüft“: auf **Erweitert** und dann **Zu Unbenanntes Projekt wechseln (unsicher)** klicken. Das ist normal, weil das Skript von dir selbst eingefügt wurde und nicht im Google-Shop liegt.
3. **Zulassen**. Das Skript darf danach nur **diese eine Tabelle** bearbeiten, sonst nichts.
4. Danach das Menü noch einmal anklicken.

## 3. Tabelle einrichten

1. Blatt **Info**: ganz unten deinen Namen und die Firma eintragen.
2. Im ersten Monatsblatt (**Januar 2026**) die gelben Felder oben mit deinen Werten füllen (beim Hauptjob Stundenlohn, Zuschlag, Vertragsstunden, Urlaubszuschlag; beim Minijob Stundenlohn, Minijob-Grenze, Sollstunden). Die folgenden Monate übernehmen sie (grün).

## 4. Zeiten aus der App übernehmen

1. In der App **Nach Excel exportieren** antippen. Es entsteht eine Datei `Hauptjob_….csv` bzw. `Minijob_….csv`.
2. Die Datei an den PC schicken (z. B. per Google Drive, Mail oder USB-Kabel) und speichern.
3. In der Google-Tabelle **Zeiten importieren** → **CSV-Datei importieren …**
4. **Datei auswählen** → die CSV wählen (mehrere auf einmal gehen auch) → **Importieren**.
   Alternativ die CSV mit dem Editor öffnen, alles kopieren und in das Textfeld einfügen.
5. Es erscheint z. B. „5 neue und 0 geänderte Hauptjob-Einträge übernommen.“ Fertig, das Fenster schließen.

Gut zu wissen:

- Doppelt wird nichts eingetragen. Du kannst also immer den kompletten Export importieren; schon vorhandene Einträge werden übersprungen, geänderte Zeiten aktualisiert.
- Fehlt ein Monat (z. B. Januar 2028), legt das Skript das Blatt selbst an und ergänzt die Übersicht.
- Hauptjob-Dateien gehören in die Hauptjob-Tabelle, Minijob-Dateien in die Minijob-Tabelle. Bei einer Verwechslung meldet sich das Skript.
- Auf dem Handy gibt es in der Google-Sheets-App keine Skript-Menüs. Importieren also am PC; anschauen geht danach auch am Handy.

## Für Fortgeschrittene: Kopier-Link zum Weitergeben

Wer die Tabelle an andere weitergeben will, ohne dass die das Skript selbst einfügen müssen:

1. Eine **leere** Google-Tabelle wie oben einrichten (Schritte 1 und 2, keine eigenen Einträge, kein Name).
2. **Teilen** → „Allgemeiner Zugriff“ auf **Jeder, der über den Link verfügt** (Betrachter) → **Link kopieren**.
3. Im Link das Ende `/edit?usp=sharing` durch `/copy` ersetzen.

Wer diesen Link öffnet, bekommt den Knopf **Kopie erstellen** und hat danach eine eigene Tabelle mit dem Skript schon drin. Nur die Berechtigung (siehe oben) muss jeder einmal selbst bestätigen. Die eigenen Einträge der anderen sieht dabei niemand, denn jeder arbeitet in seiner eigenen Kopie.

## Für Bastler

Die Google-Vorlagen sind dieselben wie die Excel-Vorlagen, nur mit Google-Text im Blatt „Info“:

```
python excel/vorlagen/build_vorlage_hauptjob.py "google-sheets/Hauptjob Zeiterfassung (Google Sheets).xlsx" --google
python excel/vorlagen/build_vorlage_minijob.py "google-sheets/Minijob Zeiterfassung (Google Sheets).xlsx" --google
```

Ohne `--google` entstehen unverändert die Excel-Vorlagen.
