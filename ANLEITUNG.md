# Stempelzeit herunterladen und nutzen

> **Am einfachsten ohne Excel:** Die [Fassung zum Weitergeben](https://malagand1980.github.io/Stempelzeit/app/) läuft auf jedem Handy und kann ihre Zeiten in eine eigene Google-Tabelle eintragen ([Anleitung](https://malagand1980.github.io/Stempelzeit/app/hilfe.html)). Diese Seite beschreibt den Weg mit Excel.

Stempelzeit ist eine kleine Web-App fürs Handy: **Kommen** und **Gehen** antippen, die App rundet auf Viertelstunden, zieht die Pause ab und rechnet den Bruttolohn aus. Es gibt einen Hauptjob- und einen Minijob-Bereich, Urlaub, Krankheitstage und einen Export nach Excel.

Alle Einträge bleiben nur auf deinem eigenen Handy (im Browser gespeichert). Es gibt kein Konto und keinen Server.

> **Wichtig:** Die Rundungs- und Pausenregeln sind auf eine bestimmte Firma zugeschnitten (Details in der [README](README.md)). Prüfe, ob sie bei dir passen. Feiertage sind die von Baden-Württemberg.

## 1. App aufs Handy holen

**Am einfachsten über den Link** (wenn er eingerichtet ist):
<https://malagand1980.github.io/Stempelzeit/>

1. Link in Chrome (Android) oder Safari (iPhone) öffnen.
2. Android: Menü ⋮ → **Zum Startbildschirm hinzufügen**. iPhone: Teilen-Knopf → **Zum Home-Bildschirm**.
3. Unten bei den Einstellungen deinen Stundenlohn, Zuschlag und Vertragsstunden eintragen.

**Ohne Link:** Auf GitHub oben rechts **Code → Download ZIP**, entpacken und `index.html` öffnen. Das klappt am PC zuverlässig; auf dem Handy ist der Link besser, weil manche Handys bei geöffneten Dateien die Einträge nicht dauerhaft speichern.

## 2. Leere Excel-Tabellen

Im Ordner [`excel/vorlagen`](excel/vorlagen) liegen zwei leere Tabellen ohne Einträge, Namen oder Firmenlogo:

| Datei | wofür |
|---|---|
| `Hauptjob Zeiterfassung (Vorlage).xlsx` | Monatsblätter Januar 2026 bis Dezember 2027, Urlaub, Überstunden, Feiertage, Jahresübersicht |
| `Minijob Zeiterfassung (Vorlage).xlsx` | Monatsblätter Januar 2026 bis Dezember 2027, Stundenlohn und Minijob-Grenze frei eintragbar, Übertrag in den Folgemonat |

So richtest du sie ein:

1. Die Vorlage(n) herunterladen (Datei anklicken → Download-Knopf) und in einen eigenen Ordner legen, z. B. `Dokumente\Stempelzeit`.
2. Excel öffnen, Blatt **Info**: unten deinen Namen und die Firma eintragen.
3. Im ersten Monatsblatt die gelben Felder oben mit deinen Werten füllen (Stundenlohn usw.). Die folgenden Monate übernehmen sie (grün).
4. **Import-Makro einbauen (einmalig):** `Alt+F11` → Datei → **Datei importieren** → `excel/modHauptjobImport.bas` (bzw. `excel/modMinijobImport.bas` für den Minijob) wählen. Fenster schließen und die Mappe über **Speichern unter** als **Excel-Arbeitsmappe mit Makros (*.xlsm)** speichern.
5. Beim ersten Öffnen der .xlsm auf **Inhalt aktivieren** klicken, damit das Makro laufen darf.

## 3. Zeiten aus der App in Excel übernehmen

1. In der App **Nach Excel exportieren** antippen. Es entsteht eine Datei `Hauptjob_….csv` bzw. `Minijob_….csv`.
2. Die Datei auf den PC bringen (z. B. per Google Drive, Mail oder USB-Kabel) und **in denselben Ordner wie die Excel-Datei** legen (oder in einen Unterordner `Hauptjob` bzw. `Minijob` daneben).
3. Die .xlsm öffnen. Das Makro übernimmt alle Einträge, legt fehlende Monatsblätter selbst an und verschiebt die CSV-Dateien in den Unterordner `importiert`. Doppelt wird nichts eingetragen.

Von Hand starten geht auch: Entwicklertools → Makros → `HauptjobImportieren` bzw. `MinijobImportieren`. Findet das Makro keine Dateien, fragt es nach dem Ordner.

## Kein Excel? Google Sheets geht auch

Im Ordner [`google-sheets`](google-sheets) liegen dieselben Tabellen für Google Sheets (kostenlos im Browser) mit einem Import-Skript statt dem Excel-Makro. Wie man sie einrichtet, steht in der [Anleitung für Google Sheets](google-sheets/ANLEITUNG-GOOGLE-SHEETS.md).

## Für Bastler

Die Vorlagen werden mit Python (openpyxl) erzeugt:

```
python excel/vorlagen/build_vorlage_hauptjob.py "Hauptjob Zeiterfassung (Vorlage).xlsx"
python excel/vorlagen/build_vorlage_minijob.py "Minijob Zeiterfassung (Vorlage).xlsx"
```
