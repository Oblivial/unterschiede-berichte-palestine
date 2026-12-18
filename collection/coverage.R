# =============================================================================
# coverage.R – Abdeckungsbericht für die Nexis-Uni-Rohdaten
# =============================================================================
#
# ZWECK
# -----
# Liest alle heruntergeladenen Nexis-Uni-Exporte und die Suchbegriffsliste
# ein und gibt einen groben Bericht aus, wie gut die Rohdaten unsere
# Forschungsfrage abdecken:
#
#   "Welche Unterschiede finden sich zwischen der gegenwärtigen deutschen und
#    englischen Palästina-Berichterstattung (und welche Rolle spielte dabei
#    der 7. Oktober 2023)?"   (Exposé)
#
# Anhand des Berichts entscheiden wir von Hand, ob weitere Suchen in Nexis Uni
# nötig sind (neue Begriffe, fehlende Zeitungen, Lücken im Zeitraum) oder ob
# die Abdeckung reicht und corpus.R laufen kann.
#
# Dieses Skript enthält außerdem die Einlese-Funktionen (Schritte 2–4), die
# corpus.R mitbenutzt. corpus.R lädt dann nur die Funktionen, der Bericht
# (Schritte 5–6) läuft dabei nicht.
#
# Ausführen im RStudio-Projekt (Arbeitsverzeichnis = Projektordner), z. B.
# mit "Source".
#
#
# EINGABEN (unten unter EINSTELLUNGEN)
# ------------------------------------
# - ROHDATEN_ORDNER: lokaler Ordner mit den Exporten aus dem Google Drive
#   (Drive-Ordner im Browser herunterladen und entpacken):
#   "00_ablage/rohdaten" – liegt in 00_ablage/ und ist damit durch
#   .gitignore geschützt. Die Volltexte sind urheberrechtlich geschützt und
#   dürfen NICHT ins öffentliche Repo. Unterordner werden mitgelesen.
# - SUCHBEGRIFFE_DATEI: Liste der Suchbegriffe, die wir in Nexis verwenden
#   (collection/suchbegriffe.txt, ein Begriff pro Zeile). Darf ins Repo,
#   Suchbegriffe sind nicht geschützt.
# - ZEITUNGEN_DATEI: unser Sample (collection/zeitungen.csv). Je Zeile eine
#   überregionale Zeitung mit Land und einem regulären Ausdruck ("muster"),
#   der auf die Quellennamen in Nexis passt (Groß-/Kleinschreibung egal).
#   Ein Muster deckt auch Online-/Sonntagsausgaben ab, wenn gewünscht.
#   Welche Nexis-Quellen noch keinem Muster zugeordnet sind, steht im Bericht
#   (artikel_je_zeitung.csv, Spalte im_sample).
#
#
# VORAUSSETZUNGEN AN DIE EXPORTE
# ------------------------------
# - Format: Microsoft Word (.DOCX).
#   PDF und RTF kann LexisNexisTools bei Nexis Uni nicht lesen (getestet).
# - Eine Datei gehört zu genau einer Suche. Nexis exportiert nur ~100 Artikel
#   pro Datei, eine Suche darf also auf mehrere Dateien verteilt sein.
# - Der Suchbegriff wird aus dem Deckblatt der Datei gelesen
#   ("Search Terms: ..."): Das Deckblatt weiß, was wirklich gesucht wurde.
#   LexisNexisTools verwirft das Deckblatt, deshalb lesen wir diese Zeile
#   selbst aus (Schritt 2).
# - Herkunftsland der Zeitung (UK / DE) steht am Anfang des Dateinamens:
#   "UK_..." bzw. "DE_..." (Rest des Namens ist frei, z. B. UK_gaza_2.DOCX).
#
#
# ABLAUF
# ------
# 1. Pakete laden (renv): LexisNexisTools, dplyr, stringr, ggplot2,
#    quanteda und quanteda.textstats für Schritt 6.
#
# 2. Je DOCX-Datei den Suchbegriff aus dem Deckblatt und das Land aus dem
#    Dateinamen lesen.
#
# 3. Alle DOCX-Dateien mit LexisNexisTools einlesen:
#      lnt_read(ROHDATEN_ORDNER,
#               file_type = "docx",
#               end_keyword = "End of Document$|Ende des Dokuments$",
#               remove_classification = FALSE,
#               convert_date = FALSE)
#    Warum diese Argumente:
#    - end_keyword: Bei deutscher Nexis-Oberfläche enden Artikel mit
#      "Ende des Dokuments", das Paket kennt nur "End of Document"
#      (bekanntes, offenes Problem: github.com/JBGruber/LexisNexisTools/issues/31).
#    - remove_classification = FALSE: sonst gehen Geographic, Subject,
#      Language usw. verloren.
#    - convert_date = FALSE: Die automatische Datumsumwandlung scheitert,
#      sobald deutsche und englische Artikel gemischt sind (im Test fehlte bei
#      26 von 125 Artikeln das Datum). Datum stattdessen selbst umwandeln
#      (datum_umwandeln()): englisch "December 7, 2026" / deutsch
#      "7. Dezember 2026". Die Schreibweise der deutschen Exporte war beim
#      Schreiben noch nicht geprüft: Artikel ohne erkennbares Datum stehen im
#      Bericht (auffaelligkeiten.csv), dann ggf. datum_umwandeln() anpassen.
#
# 4. Aus dem Classification-Block am Ende jedes Artikels die Felder
#    "Language:", "Geographic:" und "Subject:" als eigene Spalten auslesen
#    (Text bis zum Zeilenende, Prozentangaben vorerst mitnehmen).
#
# 5. Bericht ausgeben als CSV/Grafiken nach collection/coverage:
#    - Artikel gesamt und je Datei/Suchbegriff
#    - Überschneidung: wie viele Artikel von mehreren Suchbegriffen gefunden
#      wurden (gleicher Artikel = gleiche Zeitung + Datum + Überschrift)
#    - Artikel je Land (UK / DE) und je Zeitung
#    - Artikel je Jahr bzw. Monat, getrennt nach Land; dazu vor/nach dem
#      07.10.2023 (zentral für die Forschungsfrage)
#    - Artikel je Sprache (Erwartung: nur Deutsch und Englisch)
#    - Auffälligkeiten: Artikel ohne erkennbares Datum, außerhalb von
#      2020-01-01 bis 2026-12-31, aus nicht überregionalen Quellen,
#      Nicht-Artikel wie Börsenberichte ("Market Pulse", "Market Daily")
#    - Histogramm coverage/datespread.png mit Verteilung nach Datum (x)  +
#      anteil von UK/DE als teil vom Balken im Histogramm (y)
#    Zählungen nach Land, Zeitung, Monat und Sprache zählen jeden Artikel
#    nur einmal (Dubletten über Suchbegriffe hinweg zusammengefasst).
#
# 6. Begriffsfindung (Exposé: "R-Skript, um weitere für das Thema relevante
#    Suchbegriffe zu entdecken") über Kookkurrenz:
#    - je Sprache (Englisch, Deutsch) die Wörter im Umfeld (±FENSTER Wörter)
#      der bisherigen Suchbegriffe mit dem restlichen Text vergleichen
#      (Keyness, Chi²). Wörter, die im Umfeld der Suchbegriffe deutlich
#      häufiger vorkommen als sonst, sind Kandidaten für neue Suchbegriffe.
#      Dazu häufige Mehrwortausdrücke aus diesem Umfeld.
#    - Ausgabe als suchvorschlaege.txt; wir entscheiden von Hand, welche Begriffe
#      in die Suchbegriffsliste kommen und neu in Nexis gesucht werden
#
#
# AUSGABE
# -------
# collection/coverage/ (darf ins Repo: nur Zählungen und Überschriften,
# keine Volltexte)
#
# =============================================================================


# --- EINSTELLUNGEN -----------------------------------------------------------

ROHDATEN_ORDNER    <- "00_ablage/rohdaten"
SUCHBEGRIFFE_DATEI <- "collection/suchbegriffe.txt"
ZEITUNGEN_DATEI    <- "collection/zeitungen.csv"
AUSGABE_ORDNER     <- "collection/coverage"

STICHTAG <- as.Date("2023-10-07")        # 7. Oktober 2023
UNTERSUCHUNGSZEITRAUM <- as.Date(c("2020-01-01", "2026-12-31"))  # Exposé

# Überschriften, die auf Nicht-Artikel hinweisen (regulärer Ausdruck,
# Groß-/Kleinschreibung egal). Bei Bedarf ergänzen.
NICHT_ARTIKEL_MUSTER <- "market pulse|market daily|top movers|end of day \\(eod\\)"

# Begriffsfindung (Schritt 6)
FENSTER        <- 10   # Wörter links und rechts der Suchbegriffe
MIN_HAEUFIGKEIT <- 5   # Wörter/Ausdrücke, die seltener vorkommen, ignorieren
ANZAHL_VORSCHLAEGE <- 50


# --- 0. PROJEKTORDNER UND RENV -----------------------------------------------
# Alle Pfade sind relativ zum Projektordner, und die Pakete müssen aus der
# renv-Bibliothek des Projekts kommen (Versionen laut renv.lock).
# Normalerweise startet RStudio renv beim Öffnen des Projekts über .Rprofile.
# Wurde das Skript anders gestartet, wird renv hier nachgeladen. Über
# .Rprofile statt renv/activate.R, damit die Bibliothek außerhalb von OneDrive
# liegt. corpus.R lädt dieses Skript zuerst und ist damit ebenfalls abgesichert.

if (!file.exists("unterschiede-berichte-palestine.Rproj")) {
  stop("Arbeitsverzeichnis ist nicht der Projektordner. ",
       "Bitte das RStudio-Projekt öffnen (oder setwd() auf den Projektordner).")
}
if (!identical(normalizePath(Sys.getenv("RENV_PROJECT"), "/", mustWork = FALSE),
               normalizePath(getwd(), "/"))) {
  message("renv ist nicht aktiv, wird jetzt für das Projekt geladen ...")
  source(".Rprofile")
}


# --- 1. PAKETE ---------------------------------------------------------------

suppressPackageStartupMessages({
  library(LexisNexisTools)
  library(dplyr)
  library(stringr)
  library(ggplot2)
  library(quanteda)
  library(quanteda.textstats)
})


# --- FUNKTIONEN (werden auch von corpus.R benutzt) ---------------------------

# Prüft, ob wir im Projektordner arbeiten (alle Pfade sind relativ dazu).
projektordner_pruefen <- function() {
  if (!file.exists("unterschiede-berichte-palestine.Rproj")) {
    stop("Arbeitsverzeichnis ist nicht der Projektordner. ",
         "Bitte das RStudio-Projekt öffnen (oder setwd() auf den Projektordner).")
  }
}

# Schritt 2a: Land aus dem Dateinamen ("UK_..." / "DE_...").
land_aus_dateiname <- function(dateiname) {
  land <- str_match(toupper(basename(dateiname)), "^(UK|DE)[_ -]")[, 2]
  if (any(is.na(land))) {
    warning("Kein Land (UK_/DE_) im Dateinamen: ",
            paste(basename(dateiname[is.na(land)]), collapse = ", "),
            call. = FALSE)
  }
  land
}

# Schritt 2b: Suchbegriff aus dem Deckblatt ("Search Terms: ...").
# Liest den Text der DOCX direkt (eine DOCX ist ein ZIP mit word/document.xml).
deckblatt_lesen <- function(datei) {
  xml <- xml2::read_xml(unz(datei, "word/document.xml"))
  absaetze <- xml2::xml_text(xml2::xml_find_all(xml, "//w:p", xml2::xml_ns(xml)))
  # Nur die ersten Absätze gehören zum Deckblatt
  absaetze <- str_squish(head(absaetze, 60))
  zeile <- absaetze[str_detect(absaetze, "^(Search Terms|Suchbegriffe):")][1]
  if (is.na(zeile)) {
    warning("Kein 'Search Terms:' im Deckblatt von ", basename(datei), call. = FALSE)
    return(NA_character_)
  }
  str_squish(str_remove(zeile, "^[^:]+:"))
}

# Schritt 3: Datum selbst umwandeln.
# Englisch "December 7, 2026 Monday", deutsch "7. Dezember 2026 Montag".
# Monate werden über die ersten drei Buchstaben erkannt (deckt auch
# Abkürzungen wie "Sept." oder "Jänner" ab).
MONATE <- c(jan = 1, jän = 1, feb = 2, mar = 3, mär = 3, mae = 3, apr = 4,
            may = 5, mai = 5, jun = 6, jul = 7, aug = 8, sep = 9, oct = 10,
            okt = 10, nov = 11, dec = 12, dez = 12)

datum_umwandeln <- function(x) {
  monat_nr <- function(name) unname(MONATE[str_sub(str_to_lower(name), 1, 3)])
  ergebnis <- rep(as.Date(NA), length(x))

  en <- str_match(x, "([A-Za-z]+)\\.? (\\d{1,2}), (\\d{4})")
  ok <- !is.na(en[, 1]) & !is.na(monat_nr(en[, 2]))
  ergebnis[ok] <- as.Date(sprintf("%s-%02d-%02d", en[ok, 4],
                                  monat_nr(en[ok, 2]), as.integer(en[ok, 3])))

  de <- str_match(x, "(\\d{1,2})\\. ?([[:alpha:]]+)\\.? (\\d{4})")
  ok <- is.na(ergebnis) & !is.na(de[, 1]) & !is.na(monat_nr(de[, 3]))
  ergebnis[ok] <- as.Date(sprintf("%s-%02d-%02d", de[ok, 4],
                                  monat_nr(de[ok, 3]), as.integer(de[ok, 2])))

  iso <- str_match(x, "\\d{4}-\\d{2}-\\d{2}")[, 1]
  ok <- is.na(ergebnis) & !is.na(iso)
  ergebnis[ok] <- as.Date(iso[ok])
  ergebnis
}

# Schritt 4: Classification-Block (ab der Zeile "Classification" bis zum Ende).
CLASSIFICATION_MUSTER <- "(?s)\\n\\s*(Classification|Klassifikation|Klassifizierung)\\s*\\n.*$"

classification_feld <- function(text, feld) {
  block <- str_extract(text, CLASSIFICATION_MUSTER)
  str_squish(str_match(block, paste0("(?m)^\\s*(", feld, "):\\s*(.*)$"))[, 3])
}

# Schritt 5 in corpus.R / Schritt 6 hier: Block aus dem Text entfernen.
# Erst aufrufen, NACHDEM die Felder ausgelesen sind.
classification_entfernen <- function(text) {
  str_trim(str_remove(text, CLASSIFICATION_MUSTER))
}

# "ENGLISH" -> "en", "GERMAN"/"DEUTSCH" -> "de", sonst Originalwert klein.
sprache_vereinheitlichen <- function(x) {
  x <- str_to_lower(str_squish(x))
  case_when(str_detect(x, "^(english|englisch)") ~ "en",
            str_detect(x, "^(german|deutsch)") ~ "de",
            TRUE ~ x)
}

# Schritte 2–4 zusammen: eine Zeile pro Artikel und Datei.
# Ein Artikel, der in mehreren Dateien steht, kommt hier mehrfach vor.
rohdaten_einlesen <- function(ordner) {
  dateien <- list.files(ordner, recursive = TRUE, full.names = TRUE)
  ist_docx <- str_detect(dateien, regex("\\.docx$", ignore_case = TRUE)) &
    !str_starts(basename(dateien), fixed("~$"))   # Word-Sperrdateien
  if (any(!ist_docx)) {
    message("Ignoriert (kein DOCX): ",
            paste(basename(dateien[!ist_docx]), collapse = ", "))
  }
  dateien <- dateien[ist_docx]
  if (length(dateien) == 0) stop("Keine DOCX-Dateien in ", ordner)
  if (anyDuplicated(basename(dateien))) {
    stop("Dateinamen doppelt (auch in Unterordnern nicht erlaubt): ",
         paste(unique(basename(dateien)[duplicated(basename(dateien))]),
               collapse = ", "))
  }

  # Schritt 2
  dateiinfo <- tibble(
    quelldatei  = basename(dateien),
    land        = land_aus_dateiname(dateien),
    suchbegriff = vapply(dateien, deckblatt_lesen, character(1), USE.NAMES = FALSE)
  )

  # Schritt 3
  ln <- lnt_read(dateien,
                 file_type = "docx",
                 end_keyword = "End of Document$|Ende des Dokuments$",
                 remove_classification = FALSE,
                 convert_date = FALSE,
                 verbose = FALSE)

  artikel <- ln@meta %>%
    inner_join(ln@articles, by = "ID") %>%
    transmute(
      lnt_id       = ID,
      quelldatei   = basename(Source_File),
      quelle       = str_squish(Newspaper),   # Quellenname laut Nexis
      datum_roh    = Date,
      datum        = datum_umwandeln(Date),
      ueberschrift = str_squish(Headline),
      autor        = str_squish(str_remove(Author, "^(By|Von) ")),
      rubrik       = str_squish(Section),
      laenge       = as.integer(str_remove_all(str_extract(Length, "\\d[\\d.,]*"), "[.,]")),
      text         = Article
    ) %>%
    left_join(dateiinfo, by = "quelldatei")

  # Schritt 4
  artikel %>%
    mutate(
      sprache_roh = classification_feld(text, "Language|Sprache"),
      sprache     = sprache_vereinheitlichen(sprache_roh),
      geographic  = classification_feld(text, "Geographic|Geografisch|Geographisch"),
      subject     = classification_feld(text, "Subject|Thema|Themen")
    ) %>%
    relocate(text, .after = last_col())
}

suchbegriffe_lesen <- function(datei) {
  if (!file.exists(datei)) {
    warning("Suchbegriffsliste fehlt: ", datei, call. = FALSE)
    return(character(0))
  }
  zeilen <- str_squish(readLines(datei, encoding = "UTF-8", warn = FALSE))
  zeilen[zeilen != "" & !str_starts(zeilen, "#")]
}

zeitungen_lesen <- function(datei) {
  read.csv(datei, encoding = "UTF-8", stringsAsFactors = FALSE)
}

# Nexis-Quellenname -> Zeitung aus unserem Sample (NA = nicht im Sample).
zeitung_zuordnen <- function(quelle, zeitungen) {
  treffer <- vapply(zeitungen$muster,
                    function(m) str_detect(quelle, regex(m, ignore_case = TRUE)),
                    logical(length(quelle)))
  treffer <- matrix(treffer, nrow = length(quelle))
  treffer[is.na(treffer)] <- FALSE
  mehrfach <- unique(quelle[rowSums(treffer) > 1])
  if (length(mehrfach)) {
    warning("Quelle passt auf mehrere Zeitungen in zeitungen.csv (erste gilt): ",
            paste(mehrfach, collapse = ", "), call. = FALSE)
  }
  erste <- apply(treffer, 1, function(z) if (any(z)) which(z)[1] else NA_integer_)
  zeitungen$zeitung[erste]
}

# Nicht-Artikel: Überschrift passt auf NICHT_ARTIKEL_MUSTER oder der Text ist
# im Wesentlichen eine Tabelle (mind. 20 Zeilen, über die Hälfte davon mit
# höchstens 3 Wörtern – so sehen die Börsenberichte aus).
ist_tabelle <- function(text) {
  vapply(str_split(text, "\n"), function(zeilen) {
    zeilen <- str_squish(zeilen)
    zeilen <- zeilen[zeilen != ""]
    length(zeilen) >= 20 && mean(str_count(zeilen, "\\S+") <= 3) > 0.5
  }, logical(1))
}

ist_nicht_artikel <- function(ueberschrift, text, muster = NICHT_ARTIKEL_MUSTER) {
  str_detect(coalesce(ueberschrift, ""), regex(muster, ignore_case = TRUE)) |
    ist_tabelle(classification_entfernen(text))
}

# Gleicher Artikel = gleiche Zeitung + Datum + Überschrift.
# Vergleich ohne Groß-/Kleinschreibung, Satzzeichen und Leerzeichen.
vereinfachen <- function(x) {
  str_squish(str_replace_all(str_to_lower(coalesce(x, "")), "[^[:alnum:]]+", " "))
}

artikel_schluessel <- function(zeitung, datum, ueberschrift) {
  paste(vereinfachen(zeitung), format(datum), vereinfachen(ueberschrift), sep = " | ")
}

# Nexis-Suchanfrage -> einzelne Wörter/Phrasen als quanteda-Muster.
# "gaza OR "west bank"" -> c("gaza", "west bank"); Nexis-Platzhalter:
# ! (beliebige Endung) -> *, * (ein Zeichen) -> ?
begriffe_zerlegen <- function(anfragen) {
  teile <- unlist(lapply(anfragen[!is.na(anfragen)], function(a) {
    phrasen <- str_match_all(a, "\"([^\"]+)\"")[[1]][, 2]
    rest <- str_remove_all(a, "\"[^\"]+\"")
    rest <- str_remove_all(rest, regex("\\b[a-z]+\\d*\\(", ignore_case = TRUE))  # hlead( atleast3(
    rest <- str_remove_all(rest, regex("\\b(and not|and|or|not|w/\\w+|pre/\\w+|near/\\w+)\\b",
                                       ignore_case = TRUE))
    rest <- str_remove_all(rest, "[()]")
    c(phrasen, str_split(str_squish(rest), " ")[[1]])
  }))
  teile <- str_to_lower(str_squish(teile))
  teile <- str_replace_all(teile, fixed("*"), "?")
  teile <- str_replace_all(teile, fixed("!"), "*")
  unique(teile[nchar(teile) >= 2])
}

# Schritt 6: Kookkurrenz-Vorschläge für eine Sprache.
suchvorschlaege <- function(texte, muster, sprache, fenster = FENSTER,
                            min_haeufigkeit = MIN_HAEUFIGKEIT,
                            anzahl = ANZAHL_VORSCHLAEGE) {
  toks <- tokens(texte, remove_punct = TRUE, remove_numbers = TRUE,
                 remove_symbols = TRUE, remove_url = TRUE) %>%
    tokens_tolower() %>%
    tokens_remove(stopwords(sprache), padding = TRUE) %>%
    tokens_select("*", min_nchar = 3, padding = TRUE)
  muster <- phrase(muster)

  # Umfeld der Suchbegriffe (ohne die Begriffe selbst) vs. übriger Text
  innen  <- tokens_keep(toks, muster, window = fenster, padding = TRUE) %>%
    tokens_remove(muster, padding = TRUE)
  aussen <- tokens_remove(toks, muster, window = fenster, padding = TRUE)

  d_innen  <- dfm(innen)
  d_aussen <- dfm(aussen)
  docnames(d_aussen) <- paste0("aussen_", docnames(d_aussen))
  d <- dfm_remove(rbind(d_innen, d_aussen), "")
  d <- dfm_trim(d, min_termfreq = min_haeufigkeit)

  woerter <- NULL
  if (nfeat(d) > 0 && sum(d[seq_len(ndoc(d_innen)), ]) > 0) {
    woerter <- textstat_keyness(d, target = seq_len(ndoc(d)) <= ndoc(d_innen)) %>%
      as.data.frame() %>%
      filter(chi2 > 0) %>%
      transmute(begriff = feature, chi2 = round(chi2, 1),
                im_umfeld = n_target, sonst = n_reference) %>%
      head(anzahl)
  }

  ausdruecke <- textstat_collocations(innen, size = 2:3, min_count = min_haeufigkeit)
  if (nrow(ausdruecke) > 0) {
    ausdruecke <- ausdruecke %>%
      as.data.frame() %>%
      filter(z > 3) %>%
      arrange(desc(count)) %>%
      transmute(begriff = collocation, anzahl = count, z = round(z, 1)) %>%
      head(anzahl)
  } else {
    ausdruecke <- NULL
  }
  list(woerter = woerter, ausdruecke = ausdruecke)
}


# --- BERICHT -----------------------------------------------------------------
# Läuft nicht, wenn corpus.R dieses Skript nur für die Funktionen lädt.

if (!isTRUE(get0("NUR_FUNKTIONEN_LADEN", envir = environment(), inherits = FALSE))) {

  projektordner_pruefen()
  dir.create(AUSGABE_ORDNER, showWarnings = FALSE, recursive = TRUE)
  csv_schreiben <- function(daten, name) {
    write.csv(daten, file.path(AUSGABE_ORDNER, name), row.names = FALSE,
              fileEncoding = "UTF-8", na = "")
  }

  # Schritte 2–4
  artikel   <- rohdaten_einlesen(ROHDATEN_ORDNER)
  begriffe  <- suchbegriffe_lesen(SUCHBEGRIFFE_DATEI)
  zeitungen <- zeitungen_lesen(ZEITUNGEN_DATEI)

  artikel <- artikel %>%
    mutate(
      zeitung      = zeitung_zuordnen(quelle, zeitungen),
      land_liste   = zeitungen$land[match(zeitung, zeitungen$zeitung)],
      schluessel   = artikel_schluessel(coalesce(zeitung, quelle),
                                        coalesce(format(datum), datum_roh),
                                        ueberschrift),
      nicht_artikel = ist_nicht_artikel(ueberschrift, text)
    )

  # Jeder Artikel nur einmal (für Zählungen nach Land, Zeitung, Zeit, Sprache)
  eindeutig <- artikel %>%
    group_by(schluessel) %>%
    mutate(n_suchbegriffe = n_distinct(suchbegriff),
           alle_suchbegriffe = paste(sort(unique(suchbegriff)), collapse = " | ")) %>%
    slice(1) %>%
    ungroup()

  # --- 5a. Artikel je Datei und je Suchbegriff
  je_datei <- artikel %>%
    group_by(quelldatei, land, suchbegriff) %>%
    summarise(artikel = n(),
              ohne_datum = sum(is.na(datum)),
              erstes_datum = suppressWarnings(min(datum, na.rm = TRUE)),
              letztes_datum = suppressWarnings(max(datum, na.rm = TRUE)),
              .groups = "drop")
  csv_schreiben(je_datei, "artikel_je_datei.csv")

  je_suchbegriff <- artikel %>%
    group_by(suchbegriff, land) %>%
    summarise(dateien = n_distinct(quelldatei),
              artikel = n(),
              artikel_eindeutig = n_distinct(schluessel),
              .groups = "drop") %>%
    left_join(eindeutig %>%
                filter(n_suchbegriffe == 1) %>%
                count(suchbegriff = alle_suchbegriffe, land, name = "nur_dieser_begriff"),
              by = c("suchbegriff", "land")) %>%
    mutate(nur_dieser_begriff = coalesce(nur_dieser_begriff, 0L),
           in_suchbegriffsliste = suchbegriff %in% begriffe)
  csv_schreiben(je_suchbegriff, "artikel_je_suchbegriff.csv")

  fehlende_begriffe <- setdiff(begriffe, artikel$suchbegriff)

  # --- 5b. Überschneidung zwischen Suchbegriffen
  ueberschneidung_verteilung <- eindeutig %>%
    count(gefunden_von_n_suchbegriffen = n_suchbegriffe, name = "artikel")
  csv_schreiben(ueberschneidung_verteilung, "ueberschneidung_verteilung.csv")

  paare <- artikel %>%
    distinct(schluessel, suchbegriff) %>%
    inner_join(., ., by = "schluessel", relationship = "many-to-many") %>%
    count(suchbegriff.x, suchbegriff.y, name = "gemeinsame_artikel")
  ueberschneidung_matrix <- xtabs(gemeinsame_artikel ~ suchbegriff.x + suchbegriff.y,
                                  data = paare)
  write.csv(as.data.frame.matrix(ueberschneidung_matrix),
            file.path(AUSGABE_ORDNER, "ueberschneidung_matrix.csv"),
            fileEncoding = "UTF-8")

  # --- 5c. Artikel je Land und je Zeitung
  je_land <- eindeutig %>% count(land, name = "artikel")
  csv_schreiben(je_land, "artikel_je_land.csv")

  je_zeitung <- eindeutig %>%
    count(land, quelle, im_sample = coalesce(zeitung, "NEIN"), name = "artikel") %>%
    arrange(land, im_sample == "NEIN", desc(artikel))
  csv_schreiben(je_zeitung, "artikel_je_zeitung.csv")

  sample_ohne_artikel <- setdiff(zeitungen$zeitung, eindeutig$zeitung)

  # --- 5d. Zeitliche Verteilung
  mit_datum <- eindeutig %>% filter(!is.na(datum))
  je_monat <- mit_datum %>%
    count(monat = format(datum, "%Y-%m"), land, name = "artikel")
  csv_schreiben(je_monat, "artikel_je_monat.csv")

  je_jahr <- mit_datum %>%
    count(jahr = format(datum, "%Y"), land, name = "artikel")
  csv_schreiben(je_jahr, "artikel_je_jahr.csv")

  # Zeitraum ±1 Jahr um den Stichtag (= Zeitraum von corpus.R)
  korpus_von <- seq(STICHTAG, by = "-1 year", length.out = 2)[2]
  korpus_bis <- seq(STICHTAG, by = "1 year", length.out = 2)[2] - 1
  vor_nach <- mit_datum %>%
    mutate(zeitraum = if_else(datum < STICHTAG, "vor 7. Okt.", "ab 7. Okt.")) %>%
    group_by(land, zeitraum) %>%
    summarise(artikel_gesamt = n(),
              artikel_pm_1_jahr = sum(datum >= korpus_von & datum <= korpus_bis),
              .groups = "drop") %>%
    arrange(land, desc(zeitraum))
  csv_schreiben(vor_nach, "vor_nach_7_oktober.csv")

  # --- 5e. Sprache
  je_sprache <- eindeutig %>% count(land, sprache, name = "artikel")
  csv_schreiben(je_sprache, "artikel_je_sprache.csv")

  # --- 5f. Auffälligkeiten (eine Zeile pro Artikel und Grund)
  auffaellig <- bind_rows(
    eindeutig %>% filter(is.na(datum)) %>% mutate(grund = "kein erkennbares Datum"),
    eindeutig %>% filter(datum < UNTERSUCHUNGSZEITRAUM[1] | datum > UNTERSUCHUNGSZEITRAUM[2]) %>%
      mutate(grund = "außerhalb 2020-01-01 bis 2026-12-31"),
    eindeutig %>% filter(is.na(zeitung)) %>% mutate(grund = "Quelle nicht im Sample (zeitungen.csv)"),
    artikel %>% filter(!is.na(land_liste), land != land_liste) %>%
      distinct(schluessel, quelldatei, .keep_all = TRUE) %>%
      mutate(grund = "Land im Dateinamen passt nicht zu zeitungen.csv"),
    eindeutig %>% filter(nicht_artikel) %>% mutate(grund = "Nicht-Artikel (Börsenbericht/Tabelle)"),
    eindeutig %>% filter(is.na(sprache) | !sprache %in% c("de", "en")) %>%
      mutate(grund = "Sprache nicht Deutsch/Englisch")
  ) %>%
    select(grund, land, quelle, datum_roh, ueberschrift, quelldatei) %>%
    arrange(grund, land, quelle)
  csv_schreiben(auffaellig, "auffaelligkeiten.csv")

  # --- 5g. Histogramm: Artikel je Monat, Anteil UK/DE im Balken
  if (nrow(mit_datum) > 0) {
    grafik <- mit_datum %>%
      mutate(monat = as.Date(format(datum, "%Y-%m-01"))) %>%
      ggplot(aes(monat, fill = land)) +
      geom_bar(width = 25, colour = "white", linewidth = 0.4) +
      geom_vline(xintercept = STICHTAG, linetype = "dashed", colour = "#666666") +
      annotate("text", x = STICHTAG, y = Inf, label = " 7. Okt. 2023",
               hjust = 0, vjust = 1.5, colour = "#666666", size = 3.5) +
      scale_fill_manual(values = c(UK = "#257de0", DE = "#f47230"),
                        na.value = "#9c9c9c") +
      scale_x_date(date_labels = "%Y", date_breaks = "1 year") +
      expand_limits(x = UNTERSUCHUNGSZEITRAUM) +   # Lücken im Zeitraum sichtbar
      labs(x = NULL, y = "Artikel je Monat", fill = "Land",
           title = "Verteilung der Artikel über die Zeit",
           subtitle = "jeder Artikel einmal gezählt, auch wenn mehrere Suchbegriffe ihn fanden") +
      theme_minimal(base_size = 12) +
      theme(panel.grid.minor = element_blank(),
            panel.grid.major.x = element_blank(),
            legend.position = "top", legend.justification = "left")
    ggsave(file.path(AUSGABE_ORDNER, "datespread.png"), grafik,
           width = 10, height = 5, dpi = 150, bg = "white")
  }

  # --- 6. Begriffsfindung über Kookkurrenz
  muster <- begriffe_zerlegen(c(begriffe, unique(artikel$suchbegriff)))
  vorschlag_text <- c(
    "Suchvorschläge aus Kookkurrenz",
    paste0("Erstellt: ", format(Sys.time(), "%Y-%m-%d %H:%M")),
    paste0("Wörter im Umfeld (±", FENSTER, " Wörter) dieser Suchbegriffe ",
           "im Vergleich zum übrigen Text:"),
    paste0("  ", paste(muster, collapse = ", ")),
    "",
    "chi2: wie stark das Wort im Umfeld der Suchbegriffe überrepräsentiert ist.",
    "im_umfeld / sonst: Häufigkeit im Umfeld bzw. im übrigen Text.",
    "Wir entscheiden von Hand, was in collection/suchbegriffe.txt kommt."
  )
  tabelle_als_text <- function(t) {
    if (is.null(t) || nrow(t) == 0) return("(nichts gefunden)")
    capture.output(print(t, row.names = FALSE))
  }
  sprachen <- c(en = "Englisch", de = "Deutsch")
  for (kuerzel in names(sprachen)) {
    texte <- classification_entfernen(
      eindeutig$text[eindeutig$sprache %in% kuerzel & !eindeutig$nicht_artikel])
    vorschlag_text <- c(vorschlag_text, "",
                        paste0("== ", sprachen[kuerzel], " (", length(texte), " Artikel) =="))
    if (length(texte) == 0 || length(muster) == 0) {
      vorschlag_text <- c(vorschlag_text, "(keine Artikel oder keine Suchbegriffe)")
      next
    }
    v <- suchvorschlaege(texte, muster, kuerzel)
    vorschlag_text <- c(vorschlag_text,
                        "", "Einzelwörter:", tabelle_als_text(v$woerter),
                        "", "Mehrwortausdrücke:", tabelle_als_text(v$ausdruecke))
  }
  writeLines(vorschlag_text, file.path(AUSGABE_ORDNER, "suchvorschlaege.txt"),
             useBytes = TRUE)

  # --- Kurzbericht in der Konsole
  cat("\n================ ABDECKUNGSBERICHT ================\n")
  cat("Dateien:", n_distinct(artikel$quelldatei),
      "| Artikel (mit Mehrfachfunden):", nrow(artikel),
      "| eindeutige Artikel:", nrow(eindeutig), "\n\n")
  cat("Je Suchbegriff:\n"); print(as.data.frame(je_suchbegriff), row.names = FALSE)
  if (length(fehlende_begriffe)) {
    cat("\nSuchbegriffe aus der Liste OHNE Exportdatei:\n  ",
        paste(fehlende_begriffe, collapse = "\n   "), "\n")
  }
  cat("\nVon wie vielen Suchbegriffen gefunden:\n")
  print(as.data.frame(ueberschneidung_verteilung), row.names = FALSE)
  cat("\nJe Land:\n"); print(as.data.frame(je_land), row.names = FALSE)
  cat("\nVor/nach dem 7. Oktober 2023:\n"); print(as.data.frame(vor_nach), row.names = FALSE)
  cat("\nJe Sprache:\n"); print(as.data.frame(je_sprache), row.names = FALSE)
  if (length(sample_ohne_artikel)) {
    cat("\nZeitungen aus dem Sample OHNE Artikel:\n  ",
        paste(sample_ohne_artikel, collapse = ", "), "\n")
  }
  cat("\nAuffälligkeiten:\n"); print(table(auffaellig$grund))
  cat("\nAlle Tabellen, datespread.png und suchvorschlaege.txt in", AUSGABE_ORDNER, "\n")
}
