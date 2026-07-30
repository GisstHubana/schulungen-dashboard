# SchulungenDashboard v10 WebDAV

Diese Version ist für Posit Connect Cloud gedacht und speichert die gemeinsame Master-Datei optional zentral per WebDAV in der Klinik-Cloud.

## Enthalten

- `app.R` – Shiny-App
- `00_GENERATE_MANIFEST.R` – erzeugt `manifest.json` für Posit Connect Cloud
- `data/` – leerer Ordner; echte Mitarbeiterdaten gehören nicht ins GitHub-Repository

## WebDAV Secret Variables

In Posit Connect Cloud im veröffentlichten Inhalt unter Variables / Secret Variables anlegen:

- `WEBDAV_FILE_URL` – vollständige WebDAV-Datei-URL, z. B. `https://cloud.../remote.php/dav/files/<user>/Schulungen/schulungen_master.xlsx`
- `WEBDAV_USER` – WebDAV-Benutzername
- `WEBDAV_PASSWORD` – WebDAV-Passwort oder bevorzugt App-Passwort/Token

Keine Zugangsdaten in `app.R`, `.Rprofile`, README oder GitHub speichern.

## Initialisierung der gemeinsamen Datei

1. In der Klinik-Cloud einen Ordner z. B. `SchulungenDashboard` anlegen.
2. `WEBDAV_FILE_URL` auf eine Datei in diesem Ordner setzen, z. B. `.../SchulungenDashboard/schulungen_master.xlsx`.
3. App starten.
4. In der App die bisherige Excel-Datei über „Andere Excel-Datei laden“ hochladen.
5. Danach „In Klinik-Cloud speichern“ klicken.
6. Ab dann laden alle Nutzerinnen und Nutzer denselben Stand aus der Klinik-Cloud.

## Gemeinsames Arbeiten

- Die App speichert Änderungen automatisch, solange „Änderungen automatisch in Klinik-Cloud speichern“ aktiv ist.
- Vor dem Speichern prüft sie per ETag, ob jemand anderes die Datei zwischenzeitlich geändert hat.
- Bei Konflikt: erst „Daten aus Klinik-Cloud neu laden“, dann Änderung erneut eintragen.

## Posit Connect Cloud

Für GitHub-basiertes Deployment müssen `app.R` und `manifest.json` im Repository liegen. `manifest.json` kann mit folgendem Befehl erzeugt werden:

```r
source("00_GENERATE_MANIFEST.R")
```
