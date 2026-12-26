# Stempelzeit zum Weitergeben

Adresse: <https://malagand1980.github.io/Stempelzeit/app/>. Anleitung für Nutzer: [hilfe.html](hilfe.html).

Eigenständige Fassung der App für andere. Unterschiede zur privaten Fassung (`../index.html`):

- Eigener Speicher (`stempelzeit-app-v1`, `stempelzeit-app-google-v1`). Beide Fassungen liegen auf derselben Adresse, die Schlüssel der privaten Fassung (`marcel-…`) hier nie verwenden.
- Kein Firebase und kein Excel-Knopf. Stattdessen überträgt `google.js` in eine Google-Tabelle im Konto der jeweiligen Person.
- Stundenlohn nicht vorbelegt, eigener Stundenlohn für den Minijob (`set.mw`, leer = wie Hauptjob).
- Einstellbar: Bundesland (`set.land`, Tabelle `LAND`), Rundung (`set.rd`: `v` Viertelstundentakt, `m` minutengenau), Pausen (`set.p6`, `set.p9`), Pausenabzug im Minijob (`set.mp`: 0 nein, 1 zusammen mit dem Hauptjob). Die Feiertage werden ohne Abruf aus dem Internet berechnet. Ändert ein Land seine Feiertage, `LAND` und `feiertage()` anpassen.
- In der Tabelle „Hauptjob“ steht die Pause aus der App in der versteckten Spalte N. Nur Zeilen ohne diesen Wert rundet die Tabelle selbst.
- Feiertage (Mo–Fr) schreibt die App als eigene Zeilen in die Monatsblätter (ID `fJJJJMMTT`, ohne Zeiten und Art, bezahlt wird in H4). Bei jeder Änderung ordnet sie die Zeilen eines Monats nach Datum.
- Die Formeln der Jahresübersicht (Soll, Fehlstunden, Brutto erst ab dem ersten Eintrag) schreibt `uebersichtAb()` in `google.js`, nicht der Generator der Vorlage.
- Beim Öffnen vergleicht `neueFassung()` das Datum der geladenen Seite mit dem auf dem Server und lädt bei Bedarf neu. Unten in der App steht „Fassung vom …“.
- Zellen leert die App über `values:batchClear` oder `updateCells`, nie mit `''`. Google Sheets speichert sonst einen leeren Text, und Formeln melden #VALUE!.

Änderungen an Rundung, Pause oder Lohn in beiden `index.html` und in den Tabellenvorlagen nachziehen.

## Google einmal einrichten (nur der Anbieter)

Ohne Kennung ist die Google-Karte unsichtbar und die App läuft nur auf dem Gerät.

1. <https://console.cloud.google.com/projectcreate>: neues Projekt „Stempelzeit App“ anlegen, nicht das Firebase-Projekt nehmen.
2. [Google Drive API](https://console.cloud.google.com/apis/library/drive.googleapis.com) und [Google Sheets API](https://console.cloud.google.com/apis/library/sheets.googleapis.com) aktivieren.
3. [Google Auth Platform](https://console.cloud.google.com/auth/overview): App-Name „Stempelzeit“, Zielgruppe **Extern**.
4. [Datenzugriff](https://console.cloud.google.com/auth/scopes): nur `https://www.googleapis.com/auth/drive.file` hinzufügen.
5. [Branding](https://console.cloud.google.com/auth/branding): Startseite `https://malagand1980.github.io/Stempelzeit/app/`, Datenschutzerklärung `https://malagand1980.github.io/Stempelzeit/app/datenschutz.html`, autorisierte Domain `malagand1980.github.io`. Ändert sich, was die App mit Google-Daten macht, die Datenschutzseite mit anpassen.
6. [Zielgruppe](https://console.cloud.google.com/auth/audience): **App veröffentlichen**. Im Testmodus könnten sich nur eingetragene Testnutzer anmelden.
7. [Clients](https://console.cloud.google.com/auth/clients): Client erstellen, Typ **Webanwendung**, autorisierte JavaScript-Quelle `https://malagand1980.github.io`. Keine Weiterleitungs-URI.
8. Die Client-ID (`….apps.googleusercontent.com`) in `google.js` bei `GOOGLE_CLIENT_ID` eintragen. Sie ist nicht geheim. Den Clientschlüssel braucht die App nicht, er gehört nicht ins Repository.

`drive.file` gilt bei Google als nicht sensibel ([Quelle](https://developers.google.com/workspace/drive/api/guides/api-specific-auth)).

## Vorlagen

```
python excel/vorlagen/build_vorlage_hauptjob.py app/vorlagen/Hauptjob.xlsx --app
python excel/vorlagen/build_vorlage_minijob.py app/vorlagen/Minijob.xlsx --app
```

## Test

`node app/test/test-app.js` (braucht Playwright). Google ist dabei nachgebaut, die echte Anmeldung wird nicht geprüft.
