# Einmalig in Posit Cloud/RStudio ausführen, nachdem die App-Dateien im Projekt liegen.
# Das erzeugt die für Posit Connect Cloud benötigte manifest.json.

pkgs <- c(
  "shiny", "bslib", "DT", "readxl", "openxlsx",
  "dplyr", "lubridate", "stringr", "httr2", "rsconnect"
)

missing <- pkgs[!vapply(pkgs, requireNamespace, logical(1), quietly = TRUE)]
if (length(missing) > 0) {
  install.packages(missing, repos = "https://cloud.r-project.org")
}

rsconnect::writeManifest(appDir = ".", appPrimaryDoc = "app.R")
message("Fertig: manifest.json wurde erstellt. Diese Datei mit app.R nach GitHub pushen.")
