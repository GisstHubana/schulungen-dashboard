# Schulungsdashboard für RStudio/Shiny
# Start in RStudio nach Erstinstallation: source("00_START_HIER.R") oder danach "Run App" klicken.

# Projektlokale Paketbibliothek zuerst verwenden, falls install_packages.R sie angelegt hat.
project_lib <- file.path(getwd(), "r_libs")
if (dir.exists(project_lib)) {
  .libPaths(unique(c(project_lib, .libPaths())))
}

required_packages <- c(
  "shiny", "bslib", "DT", "readxl", "openxlsx",
  "dplyr", "lubridate", "stringr", "httr2"
)
missing_packages <- required_packages[
  !vapply(required_packages, requireNamespace, logical(1), quietly = TRUE)
]
if (length(missing_packages) > 0) {
  stop(
    "Bitte zuerst fehlende Pakete installieren: install.packages(c(",
    paste(sprintf('"%s"', missing_packages), collapse = ", "),
    "))",
    call. = FALSE
  )
}

library(shiny)
library(bslib)
library(DT)
library(readxl)
library(openxlsx)
library(dplyr)
library(lubridate)
library(stringr)
library(httr2)

options(shiny.maxRequestSize = 30 * 1024^2)
options(encoding = "UTF-8")

# -----------------------------------------------------------------------------
# Optionales WebDAV-Backend für zentrale Klinik-Cloud-Speicherung
# -----------------------------------------------------------------------------
# In Posit Connect Cloud bitte als Secret Variables hinterlegen:
#   WEBDAV_FILE_URL  = vollständige WebDAV-Datei-URL, z. B. .../schulungen_master.xlsx
#   WEBDAV_USER      = WebDAV-Benutzername
#   WEBDAV_PASSWORD  = WebDAV-Passwort oder besser App-Passwort/Token
# Keine echten Zugangsdaten in GitHub oder in app.R speichern.

webdav_config <- function() {
  list(
    url = Sys.getenv("WEBDAV_FILE_URL", unset = ""),
    user = Sys.getenv("WEBDAV_USER", unset = ""),
    password = Sys.getenv("WEBDAV_PASSWORD", unset = "")
  )
}

webdav_enabled <- function() {
  cfg <- webdav_config()
  nzchar(cfg$url) && nzchar(cfg$user) && nzchar(cfg$password)
}

webdav_request <- function(method = "GET") {
  cfg <- webdav_config()
  httr2::request(cfg$url) |>
    httr2::req_auth_basic(cfg$user, cfg$password) |>
    httr2::req_method(method) |>
    httr2::req_user_agent("SchulungenDashboard-Shiny-WebDAV/1.0") |>
    httr2::req_timeout(60)
}

webdav_head <- function() {
  if (!webdav_enabled()) return(list(ok = FALSE, exists = FALSE, etag = NA_character_, message = "WebDAV nicht konfiguriert"))
  tryCatch({
    resp <- webdav_request("HEAD") |>
      httr2::req_error(is_error = function(resp) FALSE) |>
      httr2::req_perform()
    status <- httr2::resp_status(resp)
    if (status == 404) return(list(ok = TRUE, exists = FALSE, etag = NA_character_, message = "Datei existiert noch nicht"))
    if (status >= 200 && status < 300) {
      return(list(ok = TRUE, exists = TRUE, etag = httr2::resp_header(resp, "etag") %||% NA_character_, message = "Datei gefunden"))
    }
    list(ok = FALSE, exists = NA, etag = NA_character_, message = paste("HEAD fehlgeschlagen, HTTP", status))
  }, error = function(e) {
    list(ok = FALSE, exists = NA, etag = NA_character_, message = paste("HEAD fehlgeschlagen:", conditionMessage(e)))
  })
}

webdav_download_excel <- function() {
  if (!webdav_enabled()) return(list(ok = FALSE, data = NULL, etag = NA_character_, message = "WebDAV nicht konfiguriert"))
  tryCatch({
    resp <- webdav_request("GET") |>
      httr2::req_error(is_error = function(resp) FALSE) |>
      httr2::req_perform()
    status <- httr2::resp_status(resp)
    if (status == 404) return(list(ok = FALSE, data = empty_data(), etag = NA_character_, message = "Klinik-Cloud-Datei existiert noch nicht. Bitte Daten laden/importieren und dann speichern."))
    if (!(status >= 200 && status < 300)) return(list(ok = FALSE, data = NULL, etag = NA_character_, message = paste("Download fehlgeschlagen, HTTP", status)))

    tmp <- tempfile(fileext = ".xlsx")
    writeBin(httr2::resp_body_raw(resp), tmp)
    list(
      ok = TRUE,
      data = read_schulungen(tmp),
      etag = httr2::resp_header(resp, "etag") %||% NA_character_,
      message = "Daten aus Klinik-Cloud geladen"
    )
  }, error = function(e) {
    list(ok = FALSE, data = NULL, etag = NA_character_, message = paste("Download fehlgeschlagen:", conditionMessage(e)))
  })
}

webdav_upload_excel <- function(df, as_of_date = Sys.Date(), expected_etag = NA_character_, force = FALSE) {
  if (!webdav_enabled()) return(list(ok = FALSE, etag = NA_character_, message = "WebDAV nicht konfiguriert"))

  if (!force) {
    h <- webdav_head()
    # Konfliktschutz: Wenn die Datei seit dem Laden von jemand anderem geändert wurde,
    # soll nicht still überschrieben werden.
    known <- !is.na(expected_etag) && nzchar(expected_etag)
    changed <- isTRUE(h$exists) && known && !is.na(h$etag) && nzchar(h$etag) && !identical(h$etag, expected_etag)
    if (changed) {
      return(list(
        ok = FALSE,
        etag = h$etag,
        conflict = TRUE,
        message = "Die Klinik-Cloud-Datei wurde zwischenzeitlich von jemand anderem geändert. Bitte zuerst neu laden und die Änderung erneut eintragen."
      ))
    }
  }

  tmp <- tempfile(fileext = ".xlsx")
  export_dashboard_xlsx(df, tmp, as_of_date)

  tryCatch({
    resp <- webdav_request("PUT") |>
      httr2::req_body_file(tmp) |>
      httr2::req_error(is_error = function(resp) FALSE) |>
      httr2::req_perform()
    status <- httr2::resp_status(resp)
    if (!(status >= 200 && status < 300)) {
      return(list(ok = FALSE, etag = NA_character_, message = paste("Upload fehlgeschlagen, HTTP", status, "– existiert der Zielordner in der Klinik-Cloud?")))
    }
    h <- webdav_head()
    list(ok = TRUE, etag = h$etag %||% NA_character_, message = "Änderungen in Klinik-Cloud gespeichert")
  }, error = function(e) {
    list(ok = FALSE, etag = NA_character_, message = paste("Upload fehlgeschlagen:", conditionMessage(e)))
  })
}

COLS <- c(
  "Name",
  "Vorname",
  "Geb.-Datum",
  "Refresher online gültig bis (IBP)",
  "Refresher anwesend",
  "Erklärung",
  "prakt. Transfusion",
  "Tätigkeits-ort",
  "Manuell gültig",
  "Dennoch gültig weil",
  "Schulung ungültig",
  "Summe",
  "Anzahl Mitarbeiter"
)

DATE_COLS <- c(
  "Geb.-Datum",
  "Refresher online gültig bis (IBP)",
  "Refresher anwesend",
  "Erklärung",
  "prakt. Transfusion"
)

REQUIRED_BLANK_MARK_COLS <- c(
  "Name",
  "Vorname",
  "Geb.-Datum",
  "Refresher online gültig bis (IBP)",
  "Refresher anwesend",
  "Erklärung",
  "prakt. Transfusion",
  "Tätigkeits-ort"
)

`%||%` <- function(x, y) {
  if (is.null(x) || length(x) == 0) y else x
}

is_blank <- function(x) {
  is.na(x) | stringr::str_squish(as.character(x)) == ""
}

not_blank <- function(x) {
  !is_blank(x)
}

fmt_date_de <- function(x) {
  x <- as.Date(x)
  out <- rep("", length(x))
  ok <- !is.na(x)
  out[ok] <- format(x[ok], "%d.%m.%Y")
  out
}

date_or_null <- function(x) {
  x <- as.Date(x)
  if (length(x) == 0 || is.na(x)) NULL else x
}

input_date <- function(x) {
  if (is.null(x) || length(x) == 0 || all(is.na(x))) as.Date(NA) else as.Date(x)
}

date_or_na <- function(x) {
  x <- as.Date(x)
  if (length(x) == 0 || is.na(x)) as.Date(NA) else x
}

as_logical_safe <- function(x) {
  if (is.logical(x)) {
    out <- x
    out[is.na(out)] <- FALSE
    return(out)
  }
  s <- stringr::str_to_lower(stringr::str_squish(as.character(x)))
  s[is.na(s)] <- ""
  s %in% c("true", "wahr", "ja", "j", "yes", "y", "x", "1", "gültig", "gueltig")
}

text_or_empty <- function(x) {
  x <- as.character(x)
  if (length(x) == 0 || is.na(x)) "" else x
}

as_date_safe <- function(x) {
  if (inherits(x, "Date")) {
    return(x)
  }
  if (inherits(x, "POSIXct") || inherits(x, "POSIXt")) {
    return(as.Date(x))
  }
  if (is.numeric(x)) {
    out <- rep(as.Date(NA), length(x))
    ok <- !is.na(x)
    out[ok] <- as.Date(x[ok], origin = "1899-12-30")
    return(out)
  }

  s <- stringr::str_squish(as.character(x))
  s[s %in% c("", "-", "NA", "N/A", "n/a", "PSY", "NEU")] <- NA_character_

  out <- suppressWarnings(lubridate::dmy(s))
  idx <- is.na(out) & !is.na(s)
  out[idx] <- suppressWarnings(lubridate::ymd(s[idx]))
  idx <- is.na(out) & !is.na(s)
  out[idx] <- suppressWarnings(lubridate::mdy(s[idx]))

  idx <- is.na(out) & !is.na(s)
  if (any(idx)) {
    serial <- suppressWarnings(as.numeric(s[idx]))
    ok <- !is.na(serial)
    tmp <- rep(as.Date(NA), length(serial))
    tmp[ok] <- as.Date(serial[ok], origin = "1899-12-30")
    out[idx] <- tmp
  }
  out
}

empty_data <- function() {
  x <- as.data.frame(matrix(nrow = 0, ncol = length(COLS)))
  names(x) <- COLS
  for (nm in DATE_COLS) x[[nm]] <- as.Date(x[[nm]])
  x[["Manuell gültig"]] <- logical(0)
  x[["Anzahl Mitarbeiter"]] <- integer(0)
  x
}

ensure_columns <- function(df) {
  names(df) <- stringr::str_squish(names(df))
  for (nm in COLS) {
    if (!nm %in% names(df)) df[[nm]] <- NA
  }
  if ("Manuell gültig" %in% names(df)) {
    df[["Manuell gültig"]] <- as_logical_safe(df[["Manuell gültig"]])
  }
  df <- df[, COLS, drop = FALSE]
  df
}

read_schulungen <- function(path) {
  raw <- suppressMessages(readxl::read_excel(path, sheet = 1, .name_repair = "minimal"))
  raw <- as.data.frame(raw, stringsAsFactors = FALSE)
  raw <- ensure_columns(raw)

  # Summenzeilen am Ende entfernen, echte Mitarbeiterzeilen behalten.
  raw <- raw |>
    dplyr::filter(!(
      is_blank(.data[["Name"]]) &
        is_blank(.data[["Vorname"]]) &
        stringr::str_to_lower(stringr::str_squish(as.character(.data[["Schulung ungültig"]]))) %in% c("summe", "fehlend")
    )) |>
    dplyr::filter(!(
      is_blank(.data[["Name"]]) &
        is_blank(.data[["Vorname"]]) &
        is_blank(.data[["Geb.-Datum"]]) &
        is_blank(.data[["Refresher online gültig bis (IBP)"]]) &
        is_blank(.data[["Refresher anwesend"]]) &
        is_blank(.data[["Erklärung"]]) &
        is_blank(.data[["prakt. Transfusion"]]) &
        is_blank(.data[["Tätigkeits-ort"]])
    ))

  for (nm in DATE_COLS) {
    raw[[nm]] <- as_date_safe(raw[[nm]])
  }
  raw[["Name"]] <- as.character(raw[["Name"]])
  raw[["Vorname"]] <- as.character(raw[["Vorname"]])
  raw[["Tätigkeits-ort"]] <- stringr::str_squish(as.character(raw[["Tätigkeits-ort"]]))
  raw[["Manuell gültig"]] <- as_logical_safe(raw[["Manuell gültig"]])
  raw[["Dennoch gültig weil"]] <- as.character(raw[["Dennoch gültig weil"]])
  raw[["Anzahl Mitarbeiter"]] <- 1L
  raw
}

calculate_status <- function(df, as_of_date = Sys.Date()) {
  df <- ensure_columns(df)
  as_of_date <- as.Date(as_of_date)
  cutoff_12m <- as_of_date %m-% months(12)

  for (nm in DATE_COLS) {
    df[[nm]] <- as_date_safe(df[[nm]])
  }

  online_until <- df[["Refresher online gültig bis (IBP)"]]
  refresher_present <- df[["Refresher anwesend"]]
  erklaerung <- df[["Erklärung"]]
  praktische_transfusion <- df[["prakt. Transfusion"]]
  location <- stringr::str_squish(as.character(df[["Tätigkeits-ort"]]))
  location_upper <- stringr::str_to_upper(location)
  manual_valid <- as_logical_safe(df[["Manuell gültig"]])

  # UKR/PSY bleiben wie in der Vorlage ausgenommen. Sobald ein Eintrag z. B. auf NEU
  # geändert wird, greift die vollständige Schulungslogik sofort wieder.
  exempt_location <- location_upper %in% c("UKR", "PSY")

  # Grundschulung / Grundeinweisung gilt nur als vollständig, wenn beide Pflichtdaten
  # vorhanden sind: Erklärung UND praktische Transfusion.
  basic_complete <- !is.na(erklaerung) & !is.na(praktische_transfusion)
  basic_date <- rep(as.Date(NA), nrow(df))
  basic_date[basic_complete] <- pmax(erklaerung[basic_complete], praktische_transfusion[basic_complete])
  basic_within_12m <- basic_complete & basic_date >= cutoff_12m

  # Nach Ablauf des ersten Jahres muss ein Refresher aktuell sein:
  # online mit gültig-bis-Datum oder vor Ort/Vortrag innerhalb der letzten 12 Monate.
  online_valid <- !is.na(online_until) & online_until >= as_of_date
  present_valid <- !is.na(refresher_present) & refresher_present >= cutoff_12m
  refresher_valid <- online_valid | present_valid

  valid_required <- basic_complete & (basic_within_12m | refresher_valid)
  invalid <- (!manual_valid) & (!exempt_location) & (!valid_required)

  # Eine manuelle Ausnahme zählt nur dann statusentscheidend, wenn die Checkbox
  # "Manuell gültig" gesetzt wurde. Ein alter Begründungstext allein hebelt die
  # Logik nicht aus.
  reason_raw <- stringr::str_squish(as.character(df[["Dennoch gültig weil"]]))
  reason_raw[is.na(reason_raw)] <- ""
  auto_reason <- ifelse(
    basic_within_12m,
    paste0(
      "Grundeinweisung am ", fmt_date_de(basic_date),
      " – gültig bis ", fmt_date_de(basic_date %m+% years(1))
    ),
    ""
  )
  effective_reason <- ifelse(manual_valid, reason_raw, ifelse(not_blank(auto_reason), auto_reason, reason_raw))

  cause <- character(nrow(df))
  cause[manual_valid] <- ifelse(
    not_blank(reason_raw[manual_valid]),
    paste0("gültig durch manuelle Ausnahme: ", reason_raw[manual_valid]),
    "gültig durch manuelle Ausnahme"
  )
  cause[!manual_valid & exempt_location] <- "Tätigkeitsort UKR/PSY: in dieser Logik ausgenommen"

  idx_missing_basic <- !manual_valid & !exempt_location & !basic_complete
  missing_parts <- character(nrow(df))
  missing_parts[idx_missing_basic & is.na(erklaerung) & is.na(praktische_transfusion)] <- "Erklärung und praktische Transfusion fehlen"
  missing_parts[idx_missing_basic & is.na(erklaerung) & !is.na(praktische_transfusion)] <- "Erklärung fehlt"
  missing_parts[idx_missing_basic & !is.na(erklaerung) & is.na(praktische_transfusion)] <- "praktische Transfusion fehlt"
  cause[idx_missing_basic] <- paste0("Grundeinweisung unvollständig: ", missing_parts[idx_missing_basic])

  idx_base_recent <- !manual_valid & !exempt_location & basic_complete & basic_within_12m
  cause[idx_base_recent] <- paste0("gültig: ", auto_reason[idx_base_recent])

  idx_ref_valid <- !manual_valid & !exempt_location & basic_complete & !basic_within_12m & refresher_valid
  cause[idx_ref_valid & online_valid] <- "gültig: Grundschulung vollständig + Online-Refresher aktuell"
  cause[idx_ref_valid & !online_valid & present_valid] <- "gültig: Grundschulung vollständig + Präsenz-Refresher/Vortrag aktuell"

  idx_ref_invalid <- !manual_valid & !exempt_location & basic_complete & !basic_within_12m & !refresher_valid
  cause[idx_ref_invalid] <- "Refresher fehlt/abgelaufen; Grundeinweisung liegt länger als 12 Monate zurück"
  cause[cause == ""] <- "gültig"

  df[["Manuell gültig"]] <- manual_valid
  df[["Dennoch gültig weil"]] <- effective_reason
  df[["Schulung ungültig"]] <- ifelse(invalid, "UNGÜLTIG", "")
  df[["Summe"]] <- as.integer(invalid)
  df[["Anzahl Mitarbeiter"]] <- 1L
  df[["Status"]] <- ifelse(invalid, "Ungültig", "Gültig")
  df[["Ergebnis_Kachel"]] <- ifelse(invalid, "Ungültig", "Gültig")
  df[["Ursache"]] <- cause
  df[["Stichtag"]] <- as_of_date
  df
}

display_table <- function(df) {
  out <- df
  for (nm in DATE_COLS) {
    out[[nm]] <- fmt_date_de(out[[nm]])
  }
  if ("Manuell gültig" %in% names(out)) {
    out[["Manuell gültig"]] <- ifelse(as_logical_safe(out[["Manuell gültig"]]), "Ja", "Nein")
  }
  out |>
    dplyr::select(
      "Name", "Vorname", "Geb.-Datum",
      "Refresher online gültig bis (IBP)", "Refresher anwesend",
      "Erklärung", "prakt. Transfusion", "Tätigkeits-ort", "Manuell gültig",
      "Dennoch gültig weil", "Ergebnis_Kachel", "Schulung ungültig",
      "Summe", "Anzahl Mitarbeiter", "Status", "Ursache"
    )
}

employee_choices <- function(df) {
  if (nrow(df) == 0) return(stats::setNames(character(0), character(0)))
  labels <- paste0(seq_len(nrow(df)), ": ", df[["Name"]], ", ", df[["Vorname"]])
  stats::setNames(as.character(seq_len(nrow(df))), labels)
}

add_or_replace_date <- function(df, row_index, column_name, value) {
  df[[column_name]][row_index] <- as.Date(value)
  df
}

export_dashboard_xlsx <- function(df, file, as_of_date = Sys.Date()) {
  processed <- calculate_status(df, as_of_date)
  export <- processed |>
    dplyr::select(
      "Name", "Vorname", "Geb.-Datum",
      "Refresher online gültig bis (IBP)", "Refresher anwesend",
      "Erklärung", "prakt. Transfusion", "Tätigkeits-ort", "Manuell gültig",
      "Dennoch gültig weil", "Ergebnis_Kachel", "Schulung ungültig",
      "Summe", "Anzahl Mitarbeiter", "Status", "Ursache"
    )

  # Formelspalten zunächst leer schreiben; danach Excel-Formeln einfügen.
  # "Dennoch gültig weil" bleibt bewusst editierbarer Text, damit z. B.
  # Elternzeit als manuelle Begründung erhalten bleibt.
  export[["Manuell gültig"]] <- ifelse(as_logical_safe(export[["Manuell gültig"]]), "Ja", "Nein")
  formula_cols <- c("Ergebnis_Kachel", "Schulung ungültig", "Summe", "Anzahl Mitarbeiter", "Status", "Ursache")
  for (nm in formula_cols) export[[nm]] <- NA

  invalid <- display_table(processed) |>
    dplyr::filter(.data[["Status"]] == "Ungültig") |>
    dplyr::select("Name", "Vorname", "Tätigkeits-ort", "Ursache")

  wb <- openxlsx::createWorkbook()
  openxlsx::addWorksheet(wb, "Schulungen")
  openxlsx::addWorksheet(wb, "Nicht geschult")
  openxlsx::addWorksheet(wb, "Kennzahlen")

  openxlsx::writeDataTable(wb, "Schulungen", export, tableStyle = "TableStyleLight9")
  openxlsx::writeDataTable(wb, "Nicht geschult", invalid, tableStyle = "TableStyleLight11")

  kpi <- data.frame(
    Kennzahl = c("Stichtag", "Mitarbeiter gesamt", "Nicht geschult", "Nicht geschult in %"),
    Wert = c(as.Date(as_of_date), NA, NA, NA)
  )
  openxlsx::writeDataTable(wb, "Kennzahlen", kpi, tableStyle = "TableStyleLight9")

  header_style <- openxlsx::createStyle(textDecoration = "bold", fgFill = "#1F4E78", fontColour = "#FFFFFF")
  invalid_row_style <- openxlsx::createStyle(bgFill = "#FCE4D6")
  invalid_kachel_style <- openxlsx::createStyle(fgFill = "#F4CCCC", fontColour = "#9C0006", textDecoration = "bold")
  blank_style <- openxlsx::createStyle(fgFill = "#FFF2CC", fontColour = "#7F6000")
  green_style <- openxlsx::createStyle(fgFill = "#D9EAD3", fontColour = "#274E13")
  date_style <- openxlsx::createStyle(numFmt = "DD.MM.YYYY")
  percent_style <- openxlsx::createStyle(numFmt = "0.0%")
  wrap_style <- openxlsx::createStyle(wrapText = TRUE, valign = "top")

  for (sheet in c("Schulungen", "Nicht geschult", "Kennzahlen")) {
    openxlsx::freezePane(wb, sheet, firstRow = TRUE)
    openxlsx::setColWidths(wb, sheet, cols = 1:30, widths = "auto")
    openxlsx::addStyle(wb, sheet, header_style, rows = 1, cols = 1:30, gridExpand = TRUE, stack = TRUE)
  }

  # Breiten bewusst begrenzen, damit die exportierte Liste besser lesbar bleibt.
  openxlsx::setColWidths(wb, "Schulungen", cols = 1:2, widths = 16)
  openxlsx::setColWidths(wb, "Schulungen", cols = 3:7, widths = 15)
  openxlsx::setColWidths(wb, "Schulungen", cols = 8, widths = 14)
  openxlsx::setColWidths(wb, "Schulungen", cols = 9, widths = 14)
  openxlsx::setColWidths(wb, "Schulungen", cols = 10, widths = 38)
  openxlsx::setColWidths(wb, "Schulungen", cols = 11:15, widths = 14)
  openxlsx::setColWidths(wb, "Schulungen", cols = 16, widths = 48)
  openxlsx::setRowHeights(wb, "Schulungen", rows = 1:(nrow(export) + 1), heights = 24)
  openxlsx::addStyle(wb, "Schulungen", wrap_style, rows = 1:(nrow(export) + 1), cols = 1:ncol(export), gridExpand = TRUE, stack = TRUE)
  if (nrow(export) > 0) {
    openxlsx::addStyle(wb, "Schulungen", date_style, rows = 2:(nrow(export) + 1), cols = match(DATE_COLS, names(export)), gridExpand = TRUE, stack = TRUE)
  }
  openxlsx::addStyle(wb, "Kennzahlen", date_style, rows = 2, cols = 2, stack = TRUE)
  openxlsx::addStyle(wb, "Kennzahlen", percent_style, rows = 5, cols = 2, stack = TRUE)

  # Kennzahlen im Export bleiben formelgetrieben.
  sum_letter_for_kpi <- openxlsx::int2col(match("Summe", names(export)))
  count_letter_for_kpi <- openxlsx::int2col(match("Anzahl Mitarbeiter", names(export)))
  openxlsx::writeFormula(wb, "Kennzahlen", x = paste0("SUM(Schulungen!", count_letter_for_kpi, ":", count_letter_for_kpi, ")"), startCol = 2, startRow = 3)
  openxlsx::writeFormula(wb, "Kennzahlen", x = paste0("SUM(Schulungen!", sum_letter_for_kpi, ":", sum_letter_for_kpi, ")"), startCol = 2, startRow = 4)
  openxlsx::writeFormula(wb, "Kennzahlen", x = "IF(B3=0,0,B4/B3)", startCol = 2, startRow = 5)

  n <- nrow(export)
  if (n > 0) {
    rows <- 2:(n + 1)
    cols <- seq_along(export)
    online_col <- match("Refresher online gültig bis (IBP)", names(export))
    present_col <- match("Refresher anwesend", names(export))
    erk_col <- match("Erklärung", names(export))
    prakt_col <- match("prakt. Transfusion", names(export))
    location_col <- match("Tätigkeits-ort", names(export))
    manual_col <- match("Manuell gültig", names(export))
    reason_col <- match("Dennoch gültig weil", names(export))
    kachel_col <- match("Ergebnis_Kachel", names(export))
    invalid_col <- match("Schulung ungültig", names(export))
    sum_col <- match("Summe", names(export))
    count_col <- match("Anzahl Mitarbeiter", names(export))
    status_col <- match("Status", names(export))
    cause_col <- match("Ursache", names(export))

    D <- openxlsx::int2col(online_col)
    E <- openxlsx::int2col(present_col)
    F <- openxlsx::int2col(erk_col)
    G <- openxlsx::int2col(prakt_col)
    H <- openxlsx::int2col(location_col)
    I <- openxlsx::int2col(manual_col)
    J <- openxlsx::int2col(reason_col)
    K <- openxlsx::int2col(kachel_col)
    L <- openxlsx::int2col(invalid_col)
    M <- openxlsx::int2col(sum_col)
    N <- openxlsx::int2col(count_col)
    O <- openxlsx::int2col(status_col)

    for (r in rows) {
      manual_valid <- paste0('OR($', I, r, '=TRUE,UPPER(TRIM($', I, r, '&""))="WAHR",UPPER(TRIM($', I, r, '&""))="TRUE",UPPER(TRIM($', I, r, '&""))="JA",UPPER(TRIM($', I, r, '&""))="YES",UPPER(TRIM($', I, r, '&""))="X",$', I, r, '=1)')
      exempt <- paste0('OR(UPPER(TRIM($', H, r, '))="UKR",UPPER(TRIM($', H, r, '))="PSY")')
      basic_complete <- paste0('AND($', F, r, '<>"",$', G, r, '<>"")')
      base_recent <- paste0('AND(', basic_complete, ',MAX($', F, r, ',$', G, r, ')>=EDATE(Kennzahlen!$B$2,-12))')
      refresher_valid <- paste0('OR(AND($', D, r, '<>"",$', D, r, '>=Kennzahlen!$B$2),AND($', E, r, '<>"",$', E, r, '>=EDATE(Kennzahlen!$B$2,-12)))')
      valid <- paste0('OR(', manual_valid, ',', exempt, ',AND(', basic_complete, ',OR(', base_recent, ',', refresher_valid, ')))')

      openxlsx::writeFormula(wb, "Schulungen", x = paste0('IF(', valid, ',"Gültig","Ungültig")'), startCol = status_col, startRow = r)
      openxlsx::writeFormula(wb, "Schulungen", x = paste0('IF($', O, r, '="Ungültig","Ungültig","Gültig")'), startCol = kachel_col, startRow = r)
      openxlsx::writeFormula(wb, "Schulungen", x = paste0('IF($', O, r, '="Ungültig","UNGÜLTIG","")'), startCol = invalid_col, startRow = r)
      openxlsx::writeFormula(wb, "Schulungen", x = paste0('IF($', O, r, '="Ungültig",1,0)'), startCol = sum_col, startRow = r)
      openxlsx::writeFormula(wb, "Schulungen", x = '1', startCol = count_col, startRow = r)
      openxlsx::writeFormula(
        wb, "Schulungen",
        x = paste0(
          'IF(', manual_valid, ',"gültig durch manuelle Ausnahme"&IF($', J, r, '<>"",": "&$', J, r, ',""),',
          'IF(', exempt, ',"Tätigkeitsort UKR/PSY: ausgenommen",',
          'IF(NOT(', basic_complete, '),"Grundeinweisung unvollständig",',
          'IF(', base_recent, ',"gültig: Grundeinweisung innerhalb 12 Monate",',
          'IF(', refresher_valid, ',"gültig: Grundschulung vollständig + aktueller Refresher","Refresher fehlt/abgelaufen; Grundeinweisung > 12 Monate")))))'
        ),
        startCol = cause_col, startRow = r
      )
    }

    # Dropdown für den Einsatzort im Export. Wenn hier z. B. PSY zu NEU geändert wird,
    # springen Status, Summe und Ergebnis-Kachel in Excel automatisch um.
    openxlsx::dataValidation(
      wb, "Schulungen", cols = location_col, rows = rows,
      type = "list", value = '"NEU,NRH,NEU/NRH,UKR,PSY"', allowBlank = TRUE
    )
    openxlsx::dataValidation(
      wb, "Schulungen", cols = manual_col, rows = rows,
      type = "list", value = '"Ja,Nein"', allowBlank = TRUE
    )

    # Ungültige Schulung: lesbare rote Markierung ohne weiße Schrift.
    openxlsx::conditionalFormatting(
      wb, "Schulungen", cols = cols, rows = rows,
      type = "expression",
      rule = paste0("$", O, "2=\"Ungültig\""),
      style = invalid_row_style
    )
    openxlsx::conditionalFormatting(
      wb, "Schulungen", cols = kachel_col, rows = rows,
      type = "expression",
      rule = paste0("$", O, "2=\"Ungültig\""),
      style = invalid_kachel_style
    )

    # Leere Pflichtfelder sanft gelb markieren, damit Text lesbar bleibt.
    for (nm in intersect(REQUIRED_BLANK_MARK_COLS, names(export))) {
      cidx <- match(nm, names(export))
      col_letter <- openxlsx::int2col(cidx)
      openxlsx::conditionalFormatting(
        wb, "Schulungen", cols = cidx, rows = rows,
        type = "expression",
        rule = paste0("LEN(TRIM(", col_letter, "2))=0"),
        style = blank_style
      )
    }

    # Manuelle Ausnahmen dezent blau markieren.
    manual_style <- openxlsx::createStyle(fgFill = "#DDEBF7", fontColour = "#1F4E78")
    manual_letter <- openxlsx::int2col(manual_col)
    openxlsx::conditionalFormatting(
      wb, "Schulungen", cols = manual_col, rows = rows,
      type = "expression",
      rule = paste0('OR(UPPER(TRIM($', manual_letter, '2&""))="JA",UPPER(TRIM($', manual_letter, '2&""))="WAHR",UPPER(TRIM($', manual_letter, '2&""))="TRUE")'),
      style = manual_style
    )

    # Tätigkeitsorte UKR / PSY grün markieren wie in der Vorlage, aber lesbarer.
    loc_letter <- openxlsx::int2col(location_col)
    openxlsx::conditionalFormatting(
      wb, "Schulungen", cols = location_col, rows = rows,
      type = "expression",
      rule = paste0("OR(ISNUMBER(SEARCH(\"UKR\",$", loc_letter, "2)),ISNUMBER(SEARCH(\"PSY\",$", loc_letter, "2)))"),
      style = green_style
    )
  }

  openxlsx::saveWorkbook(wb, file, overwrite = TRUE)
}

default_file <- file.path("data", "Schulungen_dashboard.xlsx")
initial_cloud <- if (webdav_enabled()) webdav_download_excel() else list(ok = FALSE, data = NULL, etag = NA_character_, message = "WebDAV nicht konfiguriert")
initial_data <- if (isTRUE(initial_cloud$ok) && !is.null(initial_cloud$data)) {
  initial_cloud$data
} else if (file.exists(default_file)) {
  read_schulungen(default_file)
} else {
  empty_data()
}
initial_etag <- initial_cloud$etag %||% NA_character_
initial_cloud_message <- initial_cloud$message %||% ""

ui <- navbarPage(
  title = "Schulungsdashboard",
  theme = bslib::bs_theme(version = 5, bootswatch = "flatly"),
  header = tags$head(
    tags$style(HTML("\n      .kpi-card {border-radius: 16px; padding: 18px; background: #f8f9fa; border: 1px solid #e2e8f0; min-height: 115px;}\n      .kpi-title {font-size: 0.9rem; color: #475569; text-transform: uppercase; letter-spacing: .04em;}\n      .kpi-value {font-size: 2.2rem; font-weight: 700; margin-top: 8px;}\n      .kpi-danger {background: #fff1f2; border-color: #fecdd3;}\n      .kpi-good {background: #f0fdf4; border-color: #bbf7d0;}\n      .small-note {color: #64748b; font-size: 0.92rem;}\n      .section-box {border: 1px solid #e2e8f0; border-radius: 14px; padding: 16px; margin-bottom: 16px; background: white;}\n    "))
  ),

  tabPanel(
    "Übersicht",
    br(),
    sidebarLayout(
      sidebarPanel(
        dateInput("as_of_date", "Stichtag für Gültigkeit", value = Sys.Date(), format = "dd.mm.yyyy", language = "de"),
        fileInput("xlsx_upload", "Andere Excel-Datei laden", accept = c(".xlsx")),
        div(class = "section-box",
          strong("Klinik-Cloud / WebDAV"),
          div(class = "small-note", textOutput("cloud_status")),
          br(),
          checkboxInput("autosave_cloud", "Änderungen automatisch in Klinik-Cloud speichern", value = TRUE),
          actionButton("reload_cloud", "Daten aus Klinik-Cloud neu laden", class = "btn-info"),
          actionButton("save_cloud", "In Klinik-Cloud speichern", class = "btn-success")
        ),
        actionButton("add_employee", "Neuen Mitarbeiter anlegen", class = "btn-primary"),
        actionButton("add_training", "Schulungstermin eintragen", class = "btn-secondary"),
        actionButton("edit_employee", "Mitarbeiterdaten / Einsatzort ändern", class = "btn-warning"),
        actionButton("delete_employee", "Mitarbeiter löschen", class = "btn-danger"),
        hr(),
        downloadButton("download_xlsx", "Aktuelle Auswertung als Excel exportieren"),
        width = 3
      ),
      mainPanel(
        fluidRow(
          column(3, div(class = "kpi-card", div(class = "kpi-title", "Mitarbeiter gesamt"), div(class = "kpi-value", textOutput("kpi_total")))),
          column(3, div(class = "kpi-card kpi-danger", div(class = "kpi-title", "Nicht geschult"), div(class = "kpi-value", textOutput("kpi_invalid")))),
          column(3, div(class = "kpi-card kpi-good", div(class = "kpi-title", "Gültig geschult"), div(class = "kpi-value", textOutput("kpi_valid")))),
          column(3, div(class = "kpi-card", div(class = "kpi-title", "Fehlend in %"), div(class = "kpi-value", textOutput("kpi_percent"))))
        ),
        br(),
        div(class = "section-box",
            h4("Statusverteilung"),
            plotOutput("status_plot", height = 260)
        ),
        div(class = "section-box",
            h4("Nicht geschulte Mitarbeiter"),
            DTOutput("invalid_table_short")
        )
      )
    )
  ),

  tabPanel(
    "Daten & Markierungen",
    br(),
    p(class = "small-note", "Leere Pflichtfelder werden hellrot markiert, UKR/PSY grün. Ungültige Schulungen erscheinen als gut lesbare rote Kachel und dezent rote Zeile. Der Einsatzort kann im Dashboard geändert werden; Mitarbeitende, die nicht mehr in der Klinik arbeiten, können aus der aktuellen Liste gelöscht werden. In der WebDAV-Version können Änderungen zentral in der Klinik-Cloud gespeichert werden."),
    DTOutput("schulung_table")
  ),

  tabPanel(
    "Nicht geschulte",
    br(),
    DTOutput("invalid_table")
  ),

  tabPanel(
    "Logik",
    br(),
    div(class = "section-box",
      h4("Abgebildete Excel-Logik"),
      tags$ul(
        tags$li("Tätigkeitsort UKR oder PSY wird wie in der Excel-Formel nicht als ungültig gezählt. Wird der Einsatzort z. B. von PSY auf NEU geändert, greift die volle Prüfpflicht sofort."),
        tags$li("Die Grundeinweisung ist nur vollständig, wenn Erklärung UND praktische Transfusion eingetragen sind."),
        tags$li("Neue Mitarbeitende sind nach vollständiger Grundeinweisung automatisch für 12 Monate gültig."),
        tags$li("Nach Ablauf dieser 12 Monate ist zusätzlich ein aktueller Refresher erforderlich: online gültig bis mindestens Stichtag oder Präsenz/Vortrag innerhalb der letzten 12 Monate."),
        tags$li("Wenn Grundschulung und/oder Refresher nicht vollständig bzw. nicht aktuell sind, wird die Schulung als ungültig ausgegeben."),
        tags$li("Über die Option 'Manuell gültig' kann eine bewusste Ausnahme gesetzt werden, z. B. Elternzeit. Ein bloßer Hinweistext ohne gesetzte Option macht den Status nicht automatisch gültig."),
        tags$li("Mitarbeitende, die nicht mehr in der Klinik arbeiten, können über 'Mitarbeiter löschen' aus der aktuellen Dashboard-Liste entfernt werden. Der Excel-Export enthält sie danach nicht mehr."),
        tags$li("Die exportierte Excel-Datei enthält wieder Formeln. Wenn dort Einsatzort oder manuelle Ausnahme geändert werden, berechnen Status, Summe, Kachel und Kennzahlen neu.")
      )
    )
  )
)

server <- function(input, output, session) {
  rv <- reactiveValues(data = initial_data, cloud_etag = initial_etag, dirty = FALSE, cloud_message = initial_cloud_message)


  save_to_cloud <- function(force = FALSE, quiet = FALSE) {
    res <- webdav_upload_excel(rv$data, input$as_of_date %||% Sys.Date(), rv$cloud_etag, force = force)
    rv$cloud_message <- res$message
    if (isTRUE(res$ok)) {
      rv$cloud_etag <- res$etag %||% NA_character_
      rv$dirty <- FALSE
      if (!quiet) showNotification(res$message, type = "message")
      return(TRUE)
    }
    if (isTRUE(res$conflict)) {
      showNotification(res$message, type = "error", duration = 12)
    } else if (!quiet) {
      showNotification(res$message, type = "error", duration = 10)
    }
    FALSE
  }

  mark_changed <- function(message = "Änderung gespeichert.") {
    rv$dirty <- TRUE
    if (isTRUE(input$autosave_cloud) && webdav_enabled()) {
      ok <- save_to_cloud(quiet = TRUE)
      if (ok) {
        showNotification(paste0(message, " In Klinik-Cloud gespeichert."), type = "message")
      } else {
        showNotification(paste0(message, " Noch NICHT in Klinik-Cloud gespeichert."), type = "warning", duration = 10)
      }
    } else {
      showNotification(paste0(message, " Noch nicht in Klinik-Cloud gespeichert."), type = "warning")
    }
  }

  output$cloud_status <- renderText({
    if (!webdav_enabled()) {
      return("Nicht konfiguriert. Für Posit Connect Cloud bitte WEBDAV_FILE_URL, WEBDAV_USER und WEBDAV_PASSWORD als Secret Variables setzen.")
    }
    status <- if (isTRUE(rv$dirty)) "ungespeicherte Änderungen" else "synchron"
    paste0("Konfiguriert – ", status, if (nzchar(rv$cloud_message %||% "")) paste0(". ", rv$cloud_message) else "")
  })

  observeEvent(input$reload_cloud, {
    if (!webdav_enabled()) {
      showNotification("WebDAV ist noch nicht konfiguriert.", type = "warning")
      return()
    }
    res <- webdav_download_excel()
    rv$cloud_message <- res$message
    if (isTRUE(res$ok) && !is.null(res$data)) {
      rv$data <- res$data
      rv$cloud_etag <- res$etag %||% NA_character_
      rv$dirty <- FALSE
      showNotification(res$message, type = "message")
    } else {
      showNotification(res$message, type = "error", duration = 10)
    }
  })

  observeEvent(input$save_cloud, {
    save_to_cloud(force = FALSE)
  })

  observeEvent(input$xlsx_upload, {
    req(input$xlsx_upload$datapath)
    rv$data <- read_schulungen(input$xlsx_upload$datapath)
    rv$dirty <- TRUE
    showNotification("Excel-Datei geladen. Zum gemeinsamen Arbeiten bitte anschließend in die Klinik-Cloud speichern.", type = "message")
  })

  processed <- reactive({
    calculate_status(rv$data, input$as_of_date %||% Sys.Date())
  })

  display_data <- reactive({
    display_table(processed())
  })

  output$kpi_total <- renderText({
    nrow(processed())
  })

  output$kpi_invalid <- renderText({
    sum(processed()[["Summe"]], na.rm = TRUE)
  })

  output$kpi_valid <- renderText({
    nrow(processed()) - sum(processed()[["Summe"]], na.rm = TRUE)
  })

  output$kpi_percent <- renderText({
    p <- mean(processed()[["Summe"]], na.rm = TRUE)
    if (is.nan(p)) p <- 0
    paste0(round(100 * p, 1), " %")
  })

  output$status_plot <- renderPlot({
    d <- processed()
    counts <- table(factor(d[["Status"]], levels = c("Gültig", "Ungültig")))
    barplot(counts, ylab = "Anzahl", main = "Schulungsstatus", col = c("#D9EAD3", "#F4CCCC"))
  })

  output$schulung_table <- renderDT({
    tab <- display_data()
    datatable(
      tab,
      rownames = FALSE,
      filter = "top",
      escape = FALSE,
      options = list(pageLength = 25, scrollX = TRUE, autoWidth = TRUE)
    ) |>
      formatStyle(
        "Status", target = "row",
        backgroundColor = styleEqual("Ungültig", "#FDE2E2")
      ) |>
      formatStyle(
        "Ergebnis_Kachel",
        backgroundColor = styleEqual(c("Ungültig", "Gültig"), c("#F4CCCC", "#D9EAD3")),
        color = styleEqual(c("Ungültig", "Gültig"), c("#9C0006", "#274E13")),
        fontWeight = "bold"
      ) |>
      formatStyle(
        "Tätigkeits-ort",
        backgroundColor = styleEqual(c("UKR", "PSY"), c("#C6E0B4", "#C6E0B4"))
      ) |>
      formatStyle(
        "Manuell gültig",
        backgroundColor = styleEqual("Ja", "#DDEBF7"),
        color = styleEqual("Ja", "#1F4E78"),
        fontWeight = styleEqual("Ja", "bold")
      ) |>
      formatStyle(
        intersect(REQUIRED_BLANK_MARK_COLS, names(tab)),
        backgroundColor = styleEqual("", "#FFCCCC")
      )
  })

  invalid_data <- reactive({
    display_data() |>
      dplyr::filter(.data[["Status"]] == "Ungültig") |>
      dplyr::select("Name", "Vorname", "Tätigkeits-ort", "Ursache")
  })

  output$invalid_table <- renderDT({
    datatable(invalid_data(), rownames = FALSE, filter = "top", options = list(pageLength = 25, scrollX = TRUE))
  })

  output$invalid_table_short <- renderDT({
    datatable(invalid_data(), rownames = FALSE, options = list(pageLength = 10, dom = "tip", scrollX = TRUE))
  })

  observeEvent(input$add_employee, {
    showModal(modalDialog(
      title = "Neuen Mitarbeiter anlegen",
      fluidRow(
        column(6, textInput("new_name", "Name", placeholder = "z. B. A1")),
        column(6, textInput("new_firstname", "Vorname", placeholder = "z. B. A4"))
      ),
      fluidRow(
        column(6, dateInput("new_birth", "Geburtsdatum", value = NA, format = "dd.mm.yyyy", language = "de")),
        column(6, selectInput("new_location", "Tätigkeitsort", choices = c("NEU", "NRH", "NEU/NRH", "UKR", "PSY"), selected = "NEU"))
      ),
      checkboxInput("new_base_done", "Grundeinweisung vollständig erfolgt", value = TRUE),
      dateInput("new_base_date", "Datum der Grundeinweisung", value = Sys.Date(), format = "dd.mm.yyyy", language = "de"),
      checkboxInput("new_manual_valid", "Dennoch gültig durch manuelle Ausnahme", value = FALSE),
      textInput("new_reason", "Begründung der Ausnahme / Hinweis", placeholder = "optional, z. B. Elternzeit"),
      footer = tagList(
        modalButton("Abbrechen"),
        actionButton("confirm_employee", "Speichern", class = "btn-primary")
      ),
      easyClose = TRUE
    ))
  })

  observeEvent(input$confirm_employee, {
    req(input$new_name)
    new_row <- empty_data()
    new_row[1, ] <- NA
    new_row[["Name"]][1] <- input$new_name
    new_row[["Vorname"]][1] <- input$new_firstname %||% ""
    new_row[["Geb.-Datum"]][1] <- input_date(input$new_birth)
    new_row[["Tätigkeits-ort"]][1] <- input$new_location
    new_row[["Manuell gültig"]][1] <- isTRUE(input$new_manual_valid)
    new_row[["Dennoch gültig weil"]][1] <- input$new_reason %||% ""
    new_row[["Anzahl Mitarbeiter"]][1] <- 1L

    if (isTRUE(input$new_base_done)) {
      base_date <- input_date(input$new_base_date)
      new_row[["Erklärung"]][1] <- base_date
      new_row[["prakt. Transfusion"]][1] <- base_date
    }

    rv$data <- dplyr::bind_rows(rv$data, new_row)
    removeModal()
    mark_changed("Mitarbeiter angelegt.")
  })

  observeEvent(input$edit_employee, {
    choices <- employee_choices(rv$data)
    if (length(choices) == 0) {
      showNotification("Es gibt noch keine Mitarbeiter in der Tabelle.", type = "warning")
      return()
    }

    df <- rv$data
    idx <- 1L
    current_location <- stringr::str_squish(as.character(df[["Tätigkeits-ort"]][idx]))
    if (is_blank(current_location)) current_location <- "NEU"
    common_locations <- c("NEU", "NRH", "NEU/NRH", "UKR", "PSY")
    location_choices <- unique(c(common_locations, current_location))

    showModal(modalDialog(
      title = "Mitarbeiterdaten / Einsatzort ändern",
      fluidRow(
        column(6, selectInput("edit_employee_row", "Mitarbeiter", choices = choices, selected = "1")),
        column(6, selectizeInput(
          "edit_location", "Tätigkeitsort",
          choices = location_choices, selected = current_location,
          options = list(create = TRUE, placeholder = "z. B. NEU, NRH, UKR, PSY")
        ))
      ),
      fluidRow(
        column(6, textInput("edit_name", "Name", value = text_or_empty(df[["Name"]][idx]))),
        column(6, textInput("edit_firstname", "Vorname", value = text_or_empty(df[["Vorname"]][idx])))
      ),
      fluidRow(
        column(6, dateInput("edit_birth", "Geburtsdatum", value = date_or_na(df[["Geb.-Datum"]][idx]), format = "dd.mm.yyyy", language = "de")),
        column(6, checkboxInput("edit_manual_valid", "Dennoch gültig durch manuelle Ausnahme", value = isTRUE(as_logical_safe(df[["Manuell gültig"]][idx]))))
      ),
      fluidRow(
        column(6, dateInput("edit_online", "Online-Refresher gültig bis", value = date_or_na(df[["Refresher online gültig bis (IBP)"]][idx]), format = "dd.mm.yyyy", language = "de")),
        column(6, dateInput("edit_present", "Präsenz-Refresher / Vortrag", value = date_or_na(df[["Refresher anwesend"]][idx]), format = "dd.mm.yyyy", language = "de"))
      ),
      fluidRow(
        column(6, dateInput("edit_erk", "Erklärung", value = date_or_na(df[["Erklärung"]][idx]), format = "dd.mm.yyyy", language = "de")),
        column(6, dateInput("edit_prakt", "prakt. Transfusion", value = date_or_na(df[["prakt. Transfusion"]][idx]), format = "dd.mm.yyyy", language = "de"))
      ),
      textInput("edit_reason", "Begründung / Hinweis", value = text_or_empty(df[["Dennoch gültig weil"]][idx]), placeholder = "z. B. Elternzeit"),
      p(class = "small-note", "Für NEU/NRH gilt: Erklärung und praktische Transfusion müssen vorhanden sein. Nach 12 Monaten wird zusätzlich ein aktueller Refresher benötigt. Die manuelle Ausnahme setzt den Status bewusst auf gültig."),
      footer = tagList(
        modalButton("Abbrechen"),
        actionButton("confirm_employee_edit", "Änderungen speichern", class = "btn-primary")
      ),
      easyClose = TRUE,
      size = "l"
    ))
  })

  observeEvent(input$edit_employee_row, {
    req(input$edit_employee_row)
    idx <- as.integer(input$edit_employee_row)
    df <- rv$data
    req(idx >= 1, idx <= nrow(df))

    current_location <- stringr::str_squish(as.character(df[["Tätigkeits-ort"]][idx]))
    if (is_blank(current_location)) current_location <- "NEU"
    common_locations <- c("NEU", "NRH", "NEU/NRH", "UKR", "PSY")
    location_choices <- unique(c(common_locations, current_location))

    updateTextInput(session, "edit_name", value = text_or_empty(df[["Name"]][idx]))
    updateTextInput(session, "edit_firstname", value = text_or_empty(df[["Vorname"]][idx]))
    updateDateInput(session, "edit_birth", value = date_or_na(df[["Geb.-Datum"]][idx]))
    updateSelectizeInput(session, "edit_location", choices = location_choices, selected = current_location, server = FALSE)
    updateDateInput(session, "edit_online", value = date_or_na(df[["Refresher online gültig bis (IBP)"]][idx]))
    updateDateInput(session, "edit_present", value = date_or_na(df[["Refresher anwesend"]][idx]))
    updateDateInput(session, "edit_erk", value = date_or_na(df[["Erklärung"]][idx]))
    updateDateInput(session, "edit_prakt", value = date_or_na(df[["prakt. Transfusion"]][idx]))
    updateCheckboxInput(session, "edit_manual_valid", value = isTRUE(as_logical_safe(df[["Manuell gültig"]][idx])))
    updateTextInput(session, "edit_reason", value = text_or_empty(df[["Dennoch gültig weil"]][idx]))
  }, ignoreInit = TRUE)

  observeEvent(input$confirm_employee_edit, {
    req(input$edit_employee_row)
    idx <- as.integer(input$edit_employee_row)
    df <- rv$data
    req(idx >= 1, idx <= nrow(df))

    df[["Name"]][idx] <- input$edit_name %||% ""
    df[["Vorname"]][idx] <- input$edit_firstname %||% ""
    df[["Geb.-Datum"]][idx] <- input_date(input$edit_birth)
    df[["Tätigkeits-ort"]][idx] <- input$edit_location %||% ""
    df[["Manuell gültig"]][idx] <- isTRUE(input$edit_manual_valid)
    df[["Refresher online gültig bis (IBP)"]][idx] <- input_date(input$edit_online)
    df[["Refresher anwesend"]][idx] <- input_date(input$edit_present)
    df[["Erklärung"]][idx] <- input_date(input$edit_erk)
    df[["prakt. Transfusion"]][idx] <- input_date(input$edit_prakt)
    df[["Dennoch gültig weil"]][idx] <- input$edit_reason %||% ""

    rv$data <- df
    removeModal()
    mark_changed("Mitarbeiterdaten aktualisiert. Der Schulungsstatus wurde neu berechnet.")
  })

  observeEvent(input$delete_employee, {
    choices <- employee_choices(rv$data)
    if (length(choices) == 0) {
      showNotification("Es gibt keine Mitarbeiter, die gelöscht werden können.", type = "warning")
      return()
    }

    showModal(modalDialog(
      title = "Mitarbeiter löschen",
      p("Wähle den Mitarbeiter aus, der nicht mehr in deiner Klinik arbeitet und aus der aktuellen Dashboard-Liste entfernt werden soll."),
      selectInput("delete_employee_row", "Mitarbeiter", choices = choices),
      checkboxInput("delete_confirm", "Ja, diesen Mitarbeiter wirklich aus der aktuellen Liste löschen", value = FALSE),
      p(class = "small-note", "Hinweis: Das Löschen betrifft die aktuell geladene Dashboard-Tabelle. Die ursprüngliche Excel-Datei bleibt unverändert, bis du eine neue Auswertung exportierst und diese weiterverwendest."),
      footer = tagList(
        modalButton("Abbrechen"),
        actionButton("confirm_employee_delete", "Mitarbeiter löschen", class = "btn-danger")
      ),
      easyClose = TRUE
    ))
  })

  observeEvent(input$delete_employee_row, {
    req(input$delete_employee_row)
    updateCheckboxInput(session, "delete_confirm", value = FALSE)
  }, ignoreInit = TRUE)

  observeEvent(input$confirm_employee_delete, {
    req(input$delete_employee_row)
    if (!isTRUE(input$delete_confirm)) {
      showNotification("Bitte die Löschung zuerst mit dem Häkchen bestätigen.", type = "warning")
      return()
    }

    idx <- as.integer(input$delete_employee_row)
    df <- rv$data
    req(idx >= 1, idx <= nrow(df))

    deleted_label <- paste0(text_or_empty(df[["Name"]][idx]), ", ", text_or_empty(df[["Vorname"]][idx]))
    rv$data <- df[-idx, , drop = FALSE]
    removeModal()
    mark_changed(paste0("Mitarbeiter gelöscht: ", deleted_label))
  })

  observeEvent(input$add_training, {
    choices <- employee_choices(rv$data)
    if (length(choices) == 0) {
      showNotification("Es gibt noch keine Mitarbeiter in der Tabelle.", type = "warning")
      return()
    }
    showModal(modalDialog(
      title = "Schulungstermin eintragen",
      selectInput("train_employee", "Mitarbeiter", choices = choices),
      selectInput(
        "train_type", "Art des Eintrags",
        choices = c(
          "Grundeinweisung komplett" = "base_complete",
          "Online-Refresher: Teilnahmedatum, gültig bis +1 Jahr" = "online_plus_year",
          "Online-Refresher: gültig-bis-Datum direkt" = "online_valid_until",
          "Präsenz-Refresher / Vortrag" = "present_refresher",
          "Erklärung" = "erklaerung",
          "Praktische Transfusion" = "praktisch",
          "Manuelle Ausnahme: dennoch gültig setzen" = "manual_valid_on",
          "Manuelle Ausnahme entfernen" = "manual_valid_off",
          "Nur Begründung / Hinweis ändern" = "manual_reason"
        )
      ),
      dateInput("train_date", "Datum", value = Sys.Date(), format = "dd.mm.yyyy", language = "de"),
      textInput("train_reason", "Text für manuelle Begründung", placeholder = "nur bei manueller Begründung nötig"),
      footer = tagList(
        modalButton("Abbrechen"),
        actionButton("confirm_training", "Eintragen", class = "btn-primary")
      ),
      easyClose = TRUE
    ))
  })

  observeEvent(input$confirm_training, {
    req(input$train_employee, input$train_type)
    idx <- as.integer(input$train_employee)
    dt <- input_date(input$train_date)
    df <- rv$data

    if (input$train_type == "base_complete") {
      df <- add_or_replace_date(df, idx, "Erklärung", dt)
      df <- add_or_replace_date(df, idx, "prakt. Transfusion", dt)
    } else if (input$train_type == "online_plus_year") {
      df <- add_or_replace_date(df, idx, "Refresher online gültig bis (IBP)", dt %m+% years(1))
    } else if (input$train_type == "online_valid_until") {
      df <- add_or_replace_date(df, idx, "Refresher online gültig bis (IBP)", dt)
    } else if (input$train_type == "present_refresher") {
      df <- add_or_replace_date(df, idx, "Refresher anwesend", dt)
    } else if (input$train_type == "erklaerung") {
      df <- add_or_replace_date(df, idx, "Erklärung", dt)
    } else if (input$train_type == "praktisch") {
      df <- add_or_replace_date(df, idx, "prakt. Transfusion", dt)
    } else if (input$train_type == "manual_valid_on") {
      df[["Manuell gültig"]][idx] <- TRUE
      df[["Dennoch gültig weil"]][idx] <- input$train_reason %||% ""
    } else if (input$train_type == "manual_valid_off") {
      df[["Manuell gültig"]][idx] <- FALSE
      if (not_blank(input$train_reason %||% "")) {
        df[["Dennoch gültig weil"]][idx] <- input$train_reason %||% ""
      }
    } else if (input$train_type == "manual_reason") {
      df[["Dennoch gültig weil"]][idx] <- input$train_reason %||% ""
    }

    rv$data <- df
    removeModal()
    mark_changed("Schulungseintrag gespeichert.")
  })

  output$download_xlsx <- downloadHandler(
    filename = function() {
      paste0("Schulungen_Auswertung_", format(Sys.Date(), "%Y-%m-%d"), ".xlsx")
    },
    content = function(file) {
      export_dashboard_xlsx(rv$data, file, input$as_of_date %||% Sys.Date())
    }
  )
}

shinyApp(ui, server)
