# Tägliche Routine

Eine kleine Web-App fürs Handy: morgens, mittags und abends je ein Häkchen setzen. Das Datum wechselt um Mitternacht von selbst.

## Auf dem iPhone einrichten

1. Adresse der App in Safari öffnen.
2. Auf „Teilen“ tippen, dann „Zum Home-Bildschirm“.
3. Die App ab jetzt nur über das Symbol öffnen. Safari und die App auf dem Home-Bildschirm speichern getrennt.

## Daten

Die Häkchen liegen nur auf dem Gerät, auf dem sie gesetzt wurden. Nichts davon wird übertragen oder in diesem Repository gespeichert. Wer die App vom Home-Bildschirm löscht, löscht auch die Einträge.

„Excel exportieren“ dient zugleich als Sicherung: Die Datei lässt sich über „Aus Excel-Datei wiederherstellen“ wieder einlesen, auch auf einem neuen Handy. Vorhandene Häkchen bleiben dabei erhalten.

## Technik

Reines HTML, CSS und JavaScript, ohne Build-Schritt. Lokal starten: `python3 -m http.server` und http://localhost:8000 öffnen.

Schrift: Figtree, SIL Open Font License (`fonts/LICENSE-Figtree.txt`).
