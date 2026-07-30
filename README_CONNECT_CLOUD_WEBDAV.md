# Kurzanleitung: Posit Connect Cloud + Klinik-Cloud/WebDAV

## 1. Repository vorbereiten

Nur App-Code ins Repository legen:

- app.R
- manifest.json
- README.md
- README_CONNECT_CLOUD_WEBDAV.md
- SchulungenDashboard.Rproj optional

Nicht hochladen:

- echte Excel-Datei mit Mitarbeiterdaten
- Passwörter
- `.env` mit Zugangsdaten

## 2. Manifest erzeugen

In Posit Cloud/RStudio im Projektordner:

```r
source("00_GENERATE_MANIFEST.R")
```

Dann `manifest.json` mit nach GitHub hochladen.

## 3. Posit Connect Cloud Publish

- Posit Connect Cloud öffnen
- Publish → Shiny
- GitHub Repository auswählen
- Branch auswählen
- Primary file: app.R
- Falls gefragt: Secret Variables setzen

## 4. Secret Variables setzen

Im Content unter Variables / Secret Variables:

```text
WEBDAV_FILE_URL = vollständige URL zur Master-XLSX-Datei
WEBDAV_USER = WebDAV-Benutzername
WEBDAV_PASSWORD = Passwort oder App-Passwort/Token
```

Beispiel für WEBDAV_FILE_URL:

```text
https://cloud.example.org/remote.php/dav/files/mein.name/SchulungenDashboard/schulungen_master.xlsx
```

Wichtig: Der Ordner `SchulungenDashboard` muss in der Klinik-Cloud bereits existieren. Die App kann die Datei per PUT anlegen, aber nicht zuverlässig fehlende Ordner erstellen.

## 5. Erste Befüllung

- App öffnen
- bisherige Excel-Datei über „Andere Excel-Datei laden“ importieren
- „In Klinik-Cloud speichern“ klicken
- Danach arbeitet die App mit dieser zentralen Datei

## 6. Falls es nicht klappt

- Prüfen, ob WEBDAV_FILE_URL wirklich auf eine Datei endet, nicht nur auf einen Ordner
- Prüfen, ob Benutzername/Passwort stimmen
- Prüfen, ob der Ordner bereits existiert
- Prüfen, ob der Account Schreibrechte in diesem Ordner hat
- Falls Zwei-Faktor-Login aktiv ist: möglichst App-Passwort/Token nutzen
