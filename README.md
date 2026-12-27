> **Du willst die App selbst nutzen?** Anleitung zum Herunterladen, zu den leeren Excel-Vorlagen und zum Import: [ANLEITUNG.md](ANLEITUNG.md)

# Projekt: Stempelzeit © Marcel Diez

Diese Datei beschreibt den aktuellen Stand der App, damit in diesem Projekt direkt weitergearbeitet werden kann. Der vollständige Quellcode liegt als zweite Datei bei: `stempelzeit.html`.

## Was die App ist

- Web-App zur Arbeitszeiterfassung für Marcels Hauptjob.
- Läuft auf Marcels Android-Handy (Google Pixel) als Icon auf dem Startbildschirm.
- Eine einzelne HTML-Datei, veröffentlicht als Claude-Artifact:
  **https://claude.ai/artifact/MmZ9Ttv5HuiVReDwxFBL2t**
- Das Icon auf dem Handy zeigt auf diesen Link. Änderungen deshalb immer **am selben Artifact** veröffentlichen (Artifact über den Link lesen, ändern, mit derselben URL neu veröffentlichen). Ein neues Artifact mit neuer URL würde auf dem Handy nicht ankommen.
- Daten liegen im `localStorage` des Browsers, Schlüssel `marcel-stempelzeit-v1`. Bei Updates muss das Datenformat kompatibel bleiben, damit Marcels Einträge erhalten bleiben.

## Bedienung

- Große Live-Uhr oben.
- Grüner Knopf **Kommen**, roter Knopf **Gehen**. Pausenknöpfe gibt es bewusst nicht.
- **Einstellungen** (alle änderbar, werden gespeichert):
  - Stundenlohn: 25 €
  - Überstundenzuschlag: 25 %
  - Vertrag: 7,5 Std./Tag
  - Urlaubszuschlag: 30 %
- **Monatsliste** der Einträge:
  - ✎ bearbeitet Datum, Kommen und Gehen (Eintrag wird neu berechnet).
  - ✕ löscht nach Nachfrage in einem eigenen Dialog (kein Browser-`confirm`, das war auf dem Handy blockiert).
  - „+ Eintrag hinzufügen“ für vergessene Stempelungen (Marcel stempelt in der Firma an der Stempeluhr und vergisst es manchmal in der App).
  - „🌴 Urlaub eintragen“ und „🤒 Krank“ mit Von- und Bis-Datum (nur Hauptjob).
- **Monats-Historie:** Pfeile ‹ › blättern durch die Monate. Über der Liste steht der Monatsname mit Monatsbrutto in Klammern, z. B. „September 2026 (1.234,56 €)“. Weiter als der aktuelle Monat geht es nicht.
- **Untere Leiste:** links der Countdown, Mitte „Stunden (Monat)“ im Format Std:Min, rechts „Brutto bisher (Monat)“. Beide Summen gelten für den angezeigten Monat.

## Rundung (15-Minuten-Taktung)

**Kommen:** bis 4 Minuten nach der Viertelstunde abrunden, ab der 5. Minute aufrunden.
- 21:30 → 21:30, 21:34 → 21:30, 21:35 → 21:45, 22:21 → 22:30

**Gehen:** erst ab 4 Minuten vor der nächsten Viertelstunde aufrunden (ab Minute 11), sonst abrunden.
- 21:35 → 21:30, 21:41 → 21:45, 13:56 → 14:00
- Kommen 22:00, Gehen 22:04 / 22:05 / 22:06 → 22:00 (0 Minuten); Gehen 22:11 → 22:15

**Sonstiges:**
- Schichtbeginn ist völlig offen, keine feste Frühestzeit.
- Liegt Gehen vor Kommen, zählt Gehen als nächster Tag (Nachtschicht).

## Pause (nach gerundeter Anwesenheit)

- bis einschließlich 6 Stunden: keine Pause (Kommen 6:00, Gehen 12:00 → 6:00 h)
- über 6 bis 9 Stunden: 30 Minuten (Gehen 12:15 → 5:45 h)
- über 9 Stunden: 45 Minuten

## Lohnberechnung

- Gerechnet wird immer mit den gerundeten Zeiten, nie mit ungeraden Minuten.
- Netto bis 7,5 Stunden: Stundenlohn.
- Netto über 7,5 Stunden: Überstunden mit Zuschlag (25 %).
- Geprüftes Beispiel: 5:15–17:00 → Anwesenheit 11:45, Pause 45 min, netto 11:00 h → 7,5 × 25 € + 3,5 × 31,25 € = **296,88 €**.
- Beispiel: Kommen 5:00 → 8 Stunden um 13:00 (7,5 Pflicht + 30 min Pause), Gehen 14:00 → 1 Überstunde.

## Urlaub

- Jeder Werktag (Montag bis Freitag) im Zeitraum wird ein Urlaubseintrag.
- Vergütung pro Tag: 7,5 Std. × Stundenlohn × (1 + Urlaubszuschlag) = 7,5 × 25 € × 1,30 = **243,75 €**.
- Urlaubstage zählen zum Monatsbrutto und mit den Vertragsstunden zu „Stunden (Monat)“.
- Urlaubseinträge haben kein ✎, nur ✕.
- Gesetzliche Feiertage in Baden-Württemberg (Neujahr, Heilige Drei Könige, Karfreitag, Ostermontag, 1. Mai, Christi Himmelfahrt, Pfingstmontag, Fronleichnam, 3. Oktober, Allerheiligen, 1. und 2. Weihnachtstag) werden beim Eintragen ausgelassen. Bewegliche Feiertage werden aus dem Ostersonntag berechnet.

## Krank

- Jeder Werktag (Montag bis Freitag) im Zeitraum wird ein Krankheitstag. Ausgelassen werden Feiertage und Tage, an denen schon Urlaub oder Arbeit eingetragen ist.
- Vergütung wie ein Feiertag: Vertragsstunden × Stundenlohn, ohne Zuschlag (7,5 × 25 € = **187,50 €**).
- Zählt zum Monatsbrutto und wie Urlaub mit den Vertragsstunden zu „Stunden (Monat)“.
- Gespeichert in `krank: [ { id, date } ]`, im Export Art „Krank“. Das Excel-Makro und das Google-Script rüsten ältere Monatsblätter beim ersten Krankheitstag selbst nach.

## Countdown

- Läuft ab der gerundeten Kommen-Zeit bis zu dem Moment, ab dem die zusätzliche Viertelstunde Pause greift: **9 Std. 11 Min. nach gerundetem Kommen** (Kommen 6:00 → bis 15:11; Gehen um 15:10 zählt noch als 9:00 Anwesenheit).
- Danach zählt er rot mit „+“ hoch.

## Design

- Futuristisch und immer dunkel: Raster-Hintergrund mit Leuchtverläufen in Violett, Cyan und Grün.
- Milchglas-Karten, Schrift Orbitron (Google Fonts) für Titel, Uhr, Knöpfe und Zahlen.
- Kommen leuchtet grün, Gehen rot-pink, Countdown cyan (rot bei Überschreitung), Brutto grün.

## Datenformat (localStorage)

```
{
  open: null | { ts: <Zeitstempel ms beim Kommen> },
  days: [ { id, date:"JJJJ-MM-TT", c:<Kommen-Minuten>, g:<Gehen-Minuten, >1440 = nächster Tag>,
            net:<Netto-Minuten>, pay:<Euro>, u:1 nur bei Urlaub } ],
  set: { wage, ot, ct, vz }
}
```

## Lohnänderung

- Eine Änderung von Stundenlohn, Zuschlägen oder Vertragsstunden gilt ab dem Tag, an dem sie eingetragen wird. Urlaub, Krank, Feiertage und Minijob-Tage davor behalten ihren Verdienst, geplante Tage danach rechnen mit dem neuen Wert.
- Die früheren Werte stehen unter den Einstellungen („Bis 25.12.2026: 25,00 €“) und lassen sich dort löschen.
- Ohne Einträge vor dem heutigen Tag wird nichts festgehalten (Ersteinrichtung).
- Gespeichert in `hist: { "JJJJ-MM-TT": { wage, ot, ct, uz } }`: Werte, die für alle Tage **vor** diesem Datum galten.

## Export-Datei einlesen

- Liest `Hauptjob_*.csv` und `Minijob_*.csv` zurück in die App, z. B. beim Wechsel des Geräts oder Browsers. Vorhandene Einträge bleiben unverändert, doppelt kommt nichts.
- Der Verdienst wird mit den Einstellungen berechnet, die am jeweiligen Tag galten, also vorher den Stundenlohn prüfen.

## Abgleich Handy und PC

- Im Claude-Artifact über dessen Speicher (Fähigkeiten `db` und `user`), privat pro Claude-Konto. Auf GitHub Pages über ein eigenes Firebase-Projekt (siehe unten).
- `localStorage` bleibt der Arbeitsstand, Stempeln geht also auch ohne Netz. Abgeglichen wird pro Eintrag, der zuletzt gemeinsame Stand steht in `marcel-stempelzeit-sync-v1`.
- Beim ersten Abgleich legt die App eine Kopie des bisherigen Stands unter `marcel-stempelzeit-sync-v1-vorher` auf dem Gerät ab.
- Bei neuen Feldern in Einträgen oder Einstellungen `flach()` und `uebernehmen()` mitziehen.

### Über Firebase (GitHub-Pages-Fassung)

- Eigenes Firebase-Projekt mit Google-Anmeldung und Firestore. Regeln: `firestore.rules`, jeder kommt nur an seine eigenen Daten.
- Einrichtung einmal pro Gerät: `https://malagand1980.github.io/Stempelzeit/#firebase=<firebaseConfig-JSON als Base64url>` öffnen, „Verbinden“ und mit Google anmelden. Die Konfiguration liegt nur auf dem Gerät (`marcel-stempelzeit-firebase`), nicht im Repository.
- Firestore: `stempelzeit/<uid>/monate/<JJJJ-MM|status>`, gleicher Aufbau wie im Claude-Artifact.
- Ohne Einrichtungslink bleibt alles nur auf dem Gerät.

## Übertragung in die Google-Tabellen

- `google.js` trägt Hauptjob und Minijob in zwei vorhandene Google-Tabellen ein, zusätzlich zum Excel-Export. Aufbau und Aussehen wie die Excel-Tabellen.
- Einrichtung einmal pro Gerät: `https://malagand1980.github.io/Stempelzeit/#tabelle=<{"h":ID,"m":ID,"mail":Konto} als Base64url>` öffnen, „Weiter“, dann „Mit Google verbinden“. Die Kennungen liegen nur auf dem Gerät (`marcel-stempelzeit-google-v1`), nicht im Repository.
- Übertragen wird nach „Gehen“, nach jeder Änderung, solange der Google-Zugang gilt (eine Stunde), und über den Knopf. Die App vergleicht jedes Mal mit der Tabelle und schreibt nur Unterschiede, Handy und PC dürfen also beide übertragen. Vorher wartet sie auf den Abgleich.
- Zeilen ohne App-ID (von Hand) bleiben stehen. Die Minijob-Tabelle fasst die App erst ab November 2026 an.
- Am Handy öffnet ein Fingertipp nur ein Fenster. Fragt Google nach dem „Gehen“ nach, kommt die Excel-Datei deshalb über „Nach Excel exportieren“.
- Dieselbe Client-ID wie `app/`, aber die Berechtigung `spreadsheets`, weil die App die Tabellen nicht selbst angelegt hat. Google zeigt deshalb beim ersten Mal „Google hat diese App nicht überprüft“.
- Test: `node test/test-google.js`.

## Hinweise für Änderungen

- Gespeicherte Einträge werden bei Regeländerungen **nicht** automatisch neu berechnet. Sie aktualisieren sich erst, wenn man sie mit ✎ neu speichert (Urlaub: löschen und neu eintragen).
- Marcel öffnete die App früher als heruntergeladene Datei (`content://…`). Jetzt nutzt er den Artifact-Link als Startbildschirm-Icon, nur so kommen Updates an.
- Die App kann über „Teilen“ am Artifact an andere weitergegeben werden. Jeder hat dann eigene Daten auf dem eigenen Handy. Die Rundungs- und Pausenregeln sind auf Marcels Firma zugeschnitten.

## Mögliche nächste Schritte

- Export und Import der Einträge als Sicherung.
- Betrag pro Eintrag auf ganze Cent runden.
- Urlaubsstunden optional in „Stunden (Monat)“ mitzählen.
