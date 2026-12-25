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
# - SUCHBEGRIFFE_DATEI: Liste der Suchbegriffe
# - ZEITUNGEN_DATEI: unser Sample (collection/zeitungen.csv).
#
#
# VORAUSSETZUNGEN AN DIE EXPORTE
# ------------------------------
# - Format: Microsoft Word (.DOCX).
#   PDF und RTF kann LexisNexisTools bei Nexis Uni nicht lesen (getestet).
# - Eine Datei gehört zu genau einer Suche. Nexis exportiert nur ~100 Artikel
#   pro Datei, eine Suche darf also auf mehrere Dateien verteilt sein.
# - Die Suchanfrage wird aus dem Deckblatt der Datei gelesen
#   ("Search Terms: ..."): Das Deckblatt weiß, was wirklich gesucht wurde.
#   LexisNexisTools verwirft das Deckblatt, deshalb lesen wir diese Zeile
#   selbst aus (Schritt 2).
# - Herkunftsland der Zeitung (UK / DE) steht im Dateinamen: "UK" bzw. "DE" in
#   Großbuchstaben, an beliebiger Stelle (z. B. UK_gaza_2.DOCX, gaza_DE.docx).
#
#
# ABLAUF
# ------
# 1. Pakete laden (renv): u.a. LexisNexisTools, dplyr, stringr, ggplot2,
#    quanteda und quanteda.textstats für Schritt 6.
#
# 2. Je DOCX-Datei die Suchanfrage aus dem Deckblatt und das Land aus dem
#    Dateinamen lesen.
#
# 3. Alle DOCX-Dateien mit LexisNexisTools einlesen
#
# 4. Bericht über die Abdeckung der Grundgesamtheit nach collection/coverage.
#
# 5. Begriffsfindung über Kookkurrenz:
#    - je Sprache (UK-Dateien Englisch, DE-Dateien Deutsch) die Wörter im
#      Umfeld der bisherigen Suchbegriffe mit dem
#      restlichen Text vergleichen (Keyness, Chi²). Wörter, die im Umfeld
#      der Suchbegriffe deutlich häufiger vorkommen als sonst, sind
#      Kandidaten für neue Suchbegriffe.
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

# FALSE: ganzer Bericht (Skript direkt ausgeführt). TRUE: nur Funktionen und
# Einstellungen, kein Bericht. Ergibt sich von selbst: TRUE, sobald das Skript
# in eine eigene Umgebung geladen wird, wie corpus.R es macht.
NUR_FUNKTIONEN_LADEN <- !identical(environment(), globalenv())

ROHDATEN_ORDNER    <- "00_ablage/rohdaten"
SUCHBEGRIFFE_DATEI <- "collection/suchbegriffe.txt"
ZEITUNGEN_DATEI    <- "collection/zeitungen.csv"
AUSGABE_ORDNER     <- "collection/coverage"

STICHTAG <- as.Date("2023-10-07")        # 7. Oktober 2023
UNTERSUCHUNGSZEITRAUM <- as.Date(c("2020-01-01", "2026-12-31"))  # Exposé

# Zeitraum des Korpus: 1 Jahr vor bis 1 Jahr nach dem Stichtag (wie corpus.R)
KORPUS_VON <- seq(STICHTAG, by = "-2 year", length.out = 2)[2]       # 2022-10-07
KORPUS_BIS <- seq(STICHTAG, by = "2 year",  length.out = 2)[2] - 1   # 2024-10-06

# Zellen für die späteren Stichproben (gleich viele Artikel je Zelle und
# Zeitung): Zeiträume dieser Länge, vom Stichtag aus nach vorn und hinten
# gezählt. Zelle +1 beginnt am 07.10.2023, Zelle -1 endet am 06.10.2023.
# Erlaubt ist alles, was seq() versteht, z. B. "1 month", "2 months",
# "30 days", "2 weeks". Die Grafiken zählen in diesen Zellen.
ZELLE_LAENGE <- "1 month"

# So viele Artikel sollen später je Zeitung und Zelle gezogen werden
STICHPROBE_N <- 30

# Überschriften, die auf Nicht-Artikel hinweisen (regulärer Ausdruck,
# Groß-/Kleinschreibung egal). Bei Bedarf ergänzen.
NICHT_ARTIKEL_MUSTER <- "market pulse|market daily|top movers|end of day \\(eod\\)"

# Dubletten (gilt auch für corpus.R): Texte derselben Zeitung mit denselben
# ersten Wörtern zählen als ein Artikel. Kleiner = es fällt mehr weg, aber auch
# Liveblogs, die jeden Tag mit demselben Satz beginnen.
TEXTANFANG_WOERTER <- 20

# Begriffsfindung (Schritt 6)
FENSTER        <- 10   # Wörter links und rechts der Suchbegriffe
MIN_HAEUFIGKEIT <- 5   # Wörter/Ausdrücke, die seltener vorkommen, ignorieren
MAX_VORSCHLAEGE <- 50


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
# Bringt die Projektbibliothek auf den Stand von renv.lock

renv::status()
renv::restore(prompt = FALSE)

# Einzeln ausgeschrieben (keine Schleife), damit renv erkennt, welche Pakete
# das Projekt braucht. Sonst entfernt renv::snapshot() sie aus renv.lock.
suppressPackageStartupMessages({
  library(LexisNexisTools)
  library(dplyr)
  library(stringr)
  library(ggplot2)
  library(quanteda)
  library(quanteda.textstats)
})


# --- FUNKTIONEN (werden auch von corpus.R benutzt) ---------------------------

laender_aus_dateinamen <- function(dateinamen) {
  namen <- basename(dateinamen)
  laender <- case_when(
    str_detect(namen, "UK") ~ "UK",
    str_detect(namen, "DE") ~ "DE",
    .default = NA_character_
  )
  if (any(is.na(laender))) {
    warning("Kein Land (UK/DE in Großbuchstaben) im Dateinamen: ",
            paste(namen[is.na(laender)], collapse = ", "),
            call. = FALSE)
  }
  return(laender)
}

# lnt_read() verwirft das Deckblatt, deshalb lesen wir es selbst. Eine DOCX
# ist ein ZIP, der Text steht in word/document.xml.
suchanfrage_aus_deckblatt <- function(datei) {
  xml <- xml2::read_xml(unz(datei, "word/document.xml"))
  absaetze <- xml2::xml_text(xml2::xml_find_all(xml, "//w:p", xml2::xml_ns(xml)))
  absaetze <- str_squish(absaetze)
  zeile <- absaetze[str_detect(absaetze, "^(Search Terms|Suchbegriffe):")][1]
  if (is.na(zeile)) {
    warning("Kein 'Search Terms:' in ", basename(datei), call. = FALSE)
    return(NA_character_)
  }
  suchanfrage <- str_remove(zeile, "^[^:]+:\\s*")
  # Klein geschrieben, genau wie in suchanfragen_lesen(): Groß-/Kleinschreibung
  # spielt bei Suchanfragen keine Rolle, aber Vergleiche mit suchbegriffe.txt
  # (und alle Zählungen) funktionieren nur, wenn beide Quellen gleich aussehen.
  return(str_to_lower(suchanfrage))
}

rohdaten_einlesen <- function(ordner) {
  dateien <- list.files(ordner, recursive = TRUE, full.names = TRUE)
  ist_docx <- str_detect(dateien, regex("\\.docx$", ignore_case = TRUE)) &
    !str_starts(basename(dateien), fixed("~$"))   # Word-Sperrdateien
  dateien <- dateien[ist_docx]
  if (length(dateien) == 0) stop("Keine DOCX-Dateien in ", ordner)

  dateiinfo <- tibble(
    quelldatei  = basename(dateien),
    land        = laender_aus_dateinamen(dateien),
    suchanfrage = vapply(dateien, suchanfrage_aus_deckblatt, character(1), USE.NAMES = FALSE)
  )

  ln <- lnt_read(dateien,
                 file_type = "docx",
                 end_keyword = "End of Document$|Ende des Dokuments$",
                 remove_classification = TRUE,
                 convert_date = FALSE,
                 verbose = FALSE)

  artikel <- ln@meta %>%
    inner_join(ln@articles, by = "ID") %>%
    transmute(
      lnt_id       = ID,
      quelldatei   = basename(Source_File),
      quelle       = str_squish(Newspaper),   # Quellenname laut Nexis
      datum_roh    = Date,
      ueberschrift = str_squish(Headline),
      autor        = str_squish(str_remove(Author, "^(By|Von) ")),
      rubrik       = str_squish(Section),
      wortzahl     = as.integer(str_remove_all(str_extract(Length, "\\d[\\d.,]*"), "[.,]")),
      text         = str_trim(Article)
    ) %>%
    left_join(dateiinfo, by = "quelldatei") %>%
    mutate(
      sprache = unname(c(UK = "en", DE = "de")[land]),
      # stringi (ICU) statt as.Date(): Monatsnamen mit as.Date() hängen von der
      # Sprache des Betriebssystems ab, nicht von der des Exports.
      datum   = case_when(
        sprache == "de" ~ as.Date(stringi::stri_datetime_parse(
          datum_roh, "EEEE d. MMMM y", locale = "de", tz = "UTC")),
        sprache == "en" ~ as.Date(stringi::stri_datetime_parse(
          datum_roh, "MMMM d, y", locale = "en", tz = "UTC"))
      )
    ) %>%
    relocate(datum, .after = datum_roh) %>%
    relocate(text, .after = last_col())
  return(artikel)
}

# Die suchbegriffe.txt sprich diese funktion dient zu validierung und sortierung,
# die eigentliche zuordnung kommt aus der Artikeldatei selbst
suchanfragen_lesen <- function(pfad) {
  # "UTF-8-BOM": liest UTF-8 mit und ohne BOM (z. B. vom Windows-Editor)
  datei <- file(pfad, encoding = "UTF-8-BOM")
  on.exit(close(datei))
  zeilen <- str_squish(readLines(datei, warn = FALSE))
  suchanfragen <- zeilen[zeilen != "" & !str_starts(zeilen, "#")]
  # Klein geschrieben, genau wie in suchanfrage_aus_deckblatt(): Gaza OR "West
  # Bank" und gaza or "west bank" sind dieselbe Anfrage. Alle Zählungen,
  # Vergleiche, Grafiken und der Korpus sehen nur diese Form.
  return(unique(str_to_lower(suchanfragen)))
}

# CSV-Format für deutsches Excel: Semikolon als Trennzeichen, Komma als
# Dezimalzeichen (einlesen mit read.csv2) und UTF-8 mit BOM, sonst zeigt
# Excel Umlaute falsch an. Gilt für alle CSVs des Projekts.
# kopf: optionale Tabelle mit Erklärungen, die über den Daten steht.
csv_speichern <- function(daten, pfad, kopf = NULL) {
  if (!is.null(kopf)) {
    data.table::fwrite(kopf, pfad, sep = ";", dec = ",", na = "", col.names = FALSE,
                       bom = TRUE, encoding = "UTF-8")
  }
  data.table::fwrite(daten, pfad, sep = ";", dec = ",", na = "", col.names = TRUE,
                     append = !is.null(kopf), bom = is.null(kopf), encoding = "UTF-8")
}

zeitungen_aus_quellen <- function(quellen, zeitungen) {
  return(str_extract(str_to_lower(quellen), str_flatten(zeitungen$teilname, "|")))
}

# Farben für die Grafiken. Jede Zeitung bzw. Suchanfrage bekommt eine
# Abwandlung der Farbe ihres Landes (UK blau, DE orange). Wird bei jedem Lauf
# neu berechnet, Neues bekommt also automatisch eine Farbe.
LAENDER_FARBEN <- c(UK = "#257de0", DE = "#f47230")
ANDERE_FARBE   <- "#9c9c9c"   # Quellen außerhalb des Samples
RASTER_FARBEN <- c("#5b3a94", "#d4d4d4", "#f6f6f6")   # reicht, reicht nicht, keine Artikel

# Helle und dunkle Töne wechseln sich in der Reihenfolge ab, damit Nachbarn
# (Teile eines Balkens, Einträge der Legende) gut zu unterscheiden sind.
# max_helligkeit: für dünne Linien niedriger setzen, sonst sind die hellsten
# Töne auf Weiß kaum zu sehen.
farbtoene <- function(basis, n, max_helligkeit = 85) {
  if (n <= 1) return(rep(basis, n))
  luv <- grDevices::convertColor(t(grDevices::col2rgb(basis)) / 255,
                                 from = "sRGB", to = "Luv")
  helligkeit <- luv[1]
  buntheit   <- sqrt(luv[2]^2 + luv[3]^2)
  farbton    <- (atan2(luv[3], luv[2]) * 180 / pi) %% 360
  stufen <- seq(max(helligkeit - 25, 25), min(helligkeit + 25, max_helligkeit),
                length.out = n)
  # abwechselnd aus der dunklen und der hellen Hälfte: 1, k+1, 2, k+2, ...
  k <- ceiling(n / 2)
  abwechselnd <- as.vector(rbind(seq_len(k), k + seq_len(k)))
  abwechselnd <- abwechselnd[abwechselnd <= n]
  return(grDevices::hcl(h = farbton + seq(-10, 10, length.out = n),
                        c = buntheit, l = stufen[abwechselnd], fixup = TRUE))
}

# Geht der Zeitraum nicht glatt auf, ist die äußerste Zelle kürzer
# (vollstaendig = FALSE).
zellen_bilden <- function(von = KORPUS_VON, bis = KORPUS_BIS,
                          laenge = ZELLE_LAENGE, stichtag = STICHTAG) {
  naechste <- function(d, richtung = "") seq(d, by = paste0(richtung, laenge), length.out = 2)[2]
  # ab dem Stichtag nach vorn
  beginn_nach <- seq(stichtag, bis, by = laenge)
  ende_nach   <- c(beginn_nach[-1], naechste(tail(beginn_nach, 1))) - 1
  # vor dem Stichtag nach hinten (Grenzen absteigend)
  grenzen  <- seq(stichtag, von, by = paste0("-", laenge))
  ende_vor   <- grenzen - 1
  beginn_vor <- c(grenzen[-1], naechste(tail(grenzen, 1), "-"))
  if (tail(grenzen, 1) == von) {            # Zeitraum geht glatt auf
    ende_vor <- head(ende_vor, -1); beginn_vor <- head(beginn_vor, -1)
  }
  return(
    tibble(zelle  = c(-seq_along(beginn_vor), seq_along(beginn_nach)),
           beginn = c(beginn_vor, beginn_nach),
           ende   = c(ende_vor, ende_nach)) %>%
      mutate(vollstaendig = beginn >= von & ende <= bis,
             beginn = pmax(beginn, von), ende = pmin(ende, bis)) %>%
      arrange(zelle)
  )
}

# Die Einheit steht im Achsentitel (zellen_einheit()), deshalb nur die Nummer.
# "*" = verkürzte Zelle am Rand.
zellen_beschriftung <- function(zellen) {
  return(paste0(if_else(zellen$zelle > 0, "+", "-"), abs(zellen$zelle),
                if_else(zellen$vollstaendig, "", "*")))
}

zellen_einheit <- function(laenge = ZELLE_LAENGE) {
  teile <- str_match(str_to_lower(str_squish(laenge)), "^(\\d*) ?([a-z]+?)s?$")
  anzahl  <- if (is.na(teile[1]) || teile[2] == "") 1 else as.integer(teile[2])
  einheit <- c(day = "Tage", week = "Wochen", month = "Monate",
               quarter = "Quartale", year = "Jahre")[teile[3]]
  if (is.na(einheit)) return(paste("Zeiträume à", laenge))
  return(if (anzahl == 1) einheit else paste("Zeiträume à", anzahl, einheit))
}

zeitung_farben <- function(zeitungen) {
  farben <- unlist(lapply(names(LAENDER_FARBEN), function(land) {
    namen <- zeitungen$teilname[zeitungen$land == land]
    return(setNames(farbtoene(LAENDER_FARBEN[[land]], length(namen)), namen))
  }))
  return(c(farben, "andere Quelle" = ANDERE_FARBE))
}

# Börsenberichte bestehen aus vielen sehr kurzen Zeilen.
ist_tabelle <- function(text) {
  return(vapply(str_split(text, "\n"), function(zeilen) {
    zeilen <- str_squish(zeilen)
    zeilen <- zeilen[zeilen != ""]
    return(length(zeilen) >= 20 && mean(str_count(zeilen, "\\S+") <= 3) > 0.5)
  }, logical(1)))
}

ist_nicht_artikel <- function(ueberschrift, text, muster = NICHT_ARTIKEL_MUSTER) {
  return(str_detect(coalesce(ueberschrift, ""), regex(muster, ignore_case = TRUE)) |
           ist_tabelle(text))
}

vereinfachen <- function(x) {
  return(str_squish(str_replace_all(str_to_lower(coalesce(x, "")), "[^[:alnum:]]+", " ")))
}

# Gleicher Artikel = gleiche Zeitung + Datum + Überschrift. Verglichen wird
# ohne Groß-/Kleinschreibung, Satzzeichen und Leerzeichen.
artikel_schluessel <- function(zeitung, datum, ueberschrift) {
  return(paste(vereinfachen(zeitung), format(datum), vereinfachen(ueberschrift), sep = " | "))
}

# Grober Dublettenfilter: Gleich ist, was in derselben Zeitung am selben Tag
# dieselbe Überschrift hat oder (an beliebigen Tagen) denselben Textanfang, z. B.
# Online- und Printfassung oder eine Meldung, die am Folgetag noch einmal kommt.
# Alle Fassungen bekommen den Schlüssel der frühesten, am selben Tag der längsten.
# Sie steht danach oben, distinct(schluessel) behält also genau diese.
dubletten_schluessel <- function(daten, woerter = TEXTANFANG_WOERTER) {
  return(
    daten %>%
      arrange(datum, desc(nchar(text))) %>%
      mutate(schluessel = artikel_schluessel(coalesce(zeitung, quelle),
                                             coalesce(format(datum), datum_roh), ueberschrift),
             anfang = word(vereinfachen(str_sub(text, 1, 1000)), 1, woerter),
             # Text kürzer als der verlangte Anfang: nur Überschrift und Tag zählen
             anfang = if_else(is.na(anfang), schluessel, paste(coalesce(zeitung, quelle), anfang))) %>%
      mutate(anfang = first(anfang), .by = schluessel) %>%
      mutate(schluessel = first(schluessel), .by = anfang) %>%
      select(-anfang)
  )
}

# quanteda kennt die Nexis-Platzhalter nicht und braucht eigene:
# ! (beliebige Endung) -> *, * (ein Zeichen) -> ?
# Aus '"west bank" or gaza' wird c("west bank", "gaza").
begriffe_zerlegen <- function(anfragen) {
  teile <- unlist(lapply(anfragen[!is.na(anfragen)], function(a) {
    phrasen <- str_match_all(a, "\"([^\"]+)\"")[[1]][, 2]
    rest <- str_remove_all(a, "\"[^\"]+\"")
    rest <- str_remove_all(rest, regex("\\b[a-z]+\\d*\\(", ignore_case = TRUE))  # hlead( atleast3(
    rest <- str_remove_all(rest, regex("\\b(and not|and|or|not|w/\\w+|pre/\\w+|near/\\w+)\\b",
                                       ignore_case = TRUE))
    rest <- str_remove_all(rest, "[()]")
    return(c(phrasen, str_split(str_squish(rest), " ")[[1]]))
  }))
  teile <- str_to_lower(str_squish(teile))
  # Reihenfolge wichtig: sonst würde das neue * gleich wieder zu ?
  teile <- str_replace_all(teile, fixed("*"), "?")
  teile <- str_replace_all(teile, fixed("!"), "*")
  return(unique(teile[nchar(teile) >= 2]))
}

# Welche Wörter stehen auffällig oft in der Nähe unserer Suchbegriffe?
suchvorschlaege <- function(texte, muster, sprache, fenster = FENSTER,
                            min_haeufigkeit = MIN_HAEUFIGKEIT,
                            max_vorschlaege = MAX_VORSCHLAEGE) {
  # padding = TRUE lässt für entfernte Wörter eine Lücke stehen, damit das
  # Fenster die Abstände im Originaltext misst
  toks <- tokens(texte, remove_punct = TRUE, remove_numbers = TRUE,
                 remove_symbols = TRUE, remove_url = TRUE) %>%
    tokens_tolower() %>%
    tokens_remove(stopwords(sprache), padding = TRUE) %>%
    tokens_select("*", min_nchar = 3, padding = TRUE)
  muster <- phrase(muster)

  # Umfeld der Begriffe (ohne die Begriffe selbst) vs. übriger Text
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
    # Chi²-Test je Wort: Umfeld (target) gegen übrigen Text
    woerter <- textstat_keyness(d, target = seq_len(ndoc(d)) <= ndoc(d_innen)) %>%
      as.data.frame() %>%
      filter(chi2 > 0) %>%
      transmute(begriff = feature, chi2 = round(chi2, 1),
                im_umfeld = n_target, sonst = n_reference) %>%
      head(max_vorschlaege)
  }

  # Folgen aus 2-3 Wörtern, die öfter zusammenstehen als zufällig zu erwarten
  ausdruecke <- textstat_collocations(innen, size = 2:3, min_count = min_haeufigkeit)
  if (nrow(ausdruecke) > 0) {
    ausdruecke <- ausdruecke %>%
      as.data.frame() %>%
      # z > 3: strenger als die üblichen 1,96, da sehr viele Ausdrücke getestet werden
      filter(z > 3) %>%
      arrange(desc(count)) %>%
      transmute(begriff = collocation, haeufigkeit = count, z = round(z, 1)) %>%
      head(max_vorschlaege)
  } else {
    ausdruecke <- NULL
  }
  return(list(woerter = woerter, ausdruecke = ausdruecke))
}


# --- BERICHT -----------------------------------------------------------------
# Läuft nicht, wenn dieses Skript nur für die Funktionen geladen wird (z.B. von corpus.R).
if (!NUR_FUNKTIONEN_LADEN) {

  dir.create(AUSGABE_ORDNER, showWarnings = FALSE, recursive = TRUE)
  bericht_speichern <- function(daten, name, kopf = NULL) {
    csv_speichern(daten, file.path(AUSGABE_ORDNER, name), kopf)
  }

  artikel   <- rohdaten_einlesen(ROHDATEN_ORDNER)
  anfragen  <- suchanfragen_lesen(SUCHBEGRIFFE_DATEI)
  zeitungen <- read.csv2(ZEITUNGEN_DATEI, fileEncoding = "UTF-8-BOM")

  artikel <- artikel %>%
    mutate(
      zeitung      = zeitungen_aus_quellen(quelle, zeitungen),
      land_laut_liste = zeitungen$land[match(zeitung, zeitungen$teilname)],
      nicht_artikel = ist_nicht_artikel(ueberschrift, text)
    ) %>%
    dubletten_schluessel()

  # Jeder Artikel nur einmal (für Zählungen nach Land, Zeitung, Zeit)
  ohne_dubletten <- artikel %>% distinct(schluessel, .keep_all = TRUE)
  mit_datum <- ohne_dubletten %>% filter(!is.na(datum))

  # --- 5. Auffälligkeiten: eine Zeile pro Artikel und Grund (-> auffaelligkeiten.csv)
  auffaellig <- bind_rows(
    ohne_dubletten %>% filter(is.na(datum)) %>% mutate(grund = "kein erkennbares Datum"),
    ohne_dubletten %>% filter(datum < UNTERSUCHUNGSZEITRAUM[1] | datum > UNTERSUCHUNGSZEITRAUM[2]) %>%
      mutate(grund = "außerhalb 2020-01-01 bis 2026-12-31"),
    ohne_dubletten %>% filter(is.na(zeitung)) %>% mutate(grund = "Quelle nicht im Sample (zeitungen.csv)"),
    artikel %>% filter(!is.na(land_laut_liste), land != land_laut_liste) %>%
      distinct(schluessel, quelldatei, .keep_all = TRUE) %>%
      mutate(grund = "Land im Dateinamen passt nicht zu zeitungen.csv"),
    ohne_dubletten %>% filter(nicht_artikel) %>% mutate(grund = "Nicht-Artikel (Börsenbericht/Tabelle)")
  ) %>%
    select(grund, land, quelle, datum_roh, ueberschrift, quelldatei) %>%
    arrange(grund, land, quelle)

  bericht_speichern(auffaellig, "auffaelligkeiten.csv")

  # --- 5a. Übersicht: Zeitungen nach Zeit (uebersicht.csv)
  # Eine Zeile je Zelle und Zeitung aus dem Sample, auch ohne Artikel (0).
  # Oben in der Datei stehen die Erklärungen der Spalten, darunter die Daten.
  zellen <- zellen_bilden()
  je_zelle_und_zeitung <- mit_datum %>%
    filter(!is.na(zeitung)) %>%
    inner_join(zellen, join_by(between(datum, beginn, ende))) %>%
    group_by(zelle, zeitung) %>%
    summarise(artikel = n(), woerter = mean(wortzahl, na.rm = TRUE), .groups = "drop")
  zeitungen_nach_zeit <- zellen %>%
    mutate(zeitraum = paste0("(", zellen_beschriftung(zellen), ") ", format(beginn, "%d.%m.%Y"),
                             "–", format(ende, "%d.%m.%Y"))) %>%
    cross_join(zeitungen %>% select(zeitung = teilname)) %>%
    left_join(je_zelle_und_zeitung, by = c("zelle", "zeitung")) %>%
    mutate(artikel = coalesce(artikel, 0L))
  uebersicht <- zeitungen_nach_zeit %>%
    group_by(zelle) %>%
    mutate(anteil = if (sum(artikel) > 0) artikel / sum(artikel) * 100 else NA_real_,
           zeitraum = if_else(row_number() == 1, zeitraum, NA)) %>%   # nur einmal je Zelle
    ungroup() %>%
    transmute(zeitraum, zeitung, artikel, anteil = round(anteil, 1),
              verhaeltnis = round(artikel / STICHPROBE_N * 100), woerter = round(woerter))
  names(uebersicht) <- c("Zeitraum", "Zeitung", "Artikel", "Anteil (%)",
                         paste0("Verhältnis zu ", STICHPROBE_N, " (%)"),
                         "Wörter je Artikel")
  erklaerungen <- tibble(
    spalte = c(names(uebersicht), NA),
    erklaerung = c(
      paste0(zellen_einheit(), " vor (-) bzw. ab (+) dem ", format(STICHTAG, "%d.%m.%Y"),
             "; gilt für alle Zeilen bis zum nächsten Zeitraum"),
      "Zeitungen aus collection/zeitungen.csv",
      "Bisher geladene Artikel der Zeitung in diesem Zeitraum, jeder nur einmal gezählt (ohne Dubletten)",
      "Anteil der Zeitung an allen Artikeln dieses Zeitraums",
      paste0("Artikel ÷ ", STICHPROBE_N, " × 100. Ab 100 % reicht es für eine Stichprobe von ",
             STICHPROBE_N, " Artikeln"),
      paste("Durchschnittliche Wortzahl der Artikel. Auffällig hohe Werte deuten auf",
            "sehr lange Texte wie Liveblogs hin"),
      NA)   # Leerzeile vor den Daten
  )
  bericht_speichern(uebersicht, "uebersicht.csv", kopf = erklaerungen)

  # --- 5b./5c. Grafiken in Zellen um den Stichtag (siehe ZELLE_LAENGE)
  # Nur der Korpus-Zeitraum (KORPUS_VON bis KORPUS_BIS), denn nur dort wird
  # später gezogen.
  # Bei vielen Zellen nur jede k-te beschriften (±1 immer), damit nichts überlappt
  jede_kte <- ceiling(nrow(zellen) / 24)
  zeitraum_text <- paste0("Korpus-Zeitraum ", format(KORPUS_VON, "%d.%m.%Y"), "–",
                          format(KORPUS_BIS, "%d.%m.%Y"))
  # skalen = NULL: UK und DE in einem Feld; sonst je Land ein Feld untereinander
  zellen_achse <- function(skalen = NULL) {
    return(list(
      geom_vline(xintercept = sum(zellen$zelle < 0) + 0.5,
                 linetype = "dashed", colour = "#666666"),
      scale_x_discrete(labels = function(b) setNames(zellen_beschriftung(zellen), zellen$zelle)[b],
                       breaks = as.character(zellen$zelle[(abs(zellen$zelle) - 1) %% jede_kte == 0]),
                       drop = FALSE),
      if (!is.null(skalen)) facet_wrap(~ land, ncol = 1, scales = skalen, drop = FALSE),
      theme_minimal(base_size = 12),
      theme(panel.grid.minor = element_blank(),
            panel.grid.major.x = element_blank(),
            axis.text.x = element_text(size = 9),
            strip.text = element_text(face = "bold", hjust = 0),
            legend.position = "right")
    ))
  }
  zellen_text <- paste0(
    zellen_einheit(), " ab dem ", format(STICHTAG, "%d.%m.%Y"), " (gestrichelt)",
    if (!all(zellen$vollstaendig)) "; * = verkürzter Zeitraum am Rand" else "")
  in_zellen <- function(daten) {
    return(
      daten %>%
        # Artikel außerhalb des Korpus-Zeitraums fallen hier heraus
        inner_join(zellen, join_by(between(datum, beginn, ende))) %>%
        filter(land %in% names(LAENDER_FARBEN)) %>%
        mutate(zelle = factor(zelle, levels = zellen$zelle),
               land  = factor(land, levels = names(LAENDER_FARBEN)))
    )
  }

  # Zwei Grafiken mit gleicher x-Achse untereinander, Flächen auf gleicher Breite.
  # pdf(NULL): ggplotGrob() braucht ein offenes Grafikgerät und würde sonst
  # mit Rscript eine Rplots.pdf anlegen.
  untereinander <- function(oben, unten, hoehen) {
    vorher <- grDevices::dev.cur()
    grDevices::pdf(NULL)
    on.exit({
      grDevices::dev.off()
      if (vorher > 1) grDevices::dev.set(vorher)   # zurück zum Plots-Fenster
    })
    beide <- rbind(ggplotGrob(oben), ggplotGrob(unten), size = "max")
    flaechen <- beide$layout$t[beide$layout$name == "panel"]
    beide$heights[flaechen] <- grid::unit(hoehen, "null")
    return(beide)
  }

  # Grafik als PNG speichern und zusätzlich in RStudio unter "Plots" anzeigen.
  # Nur interaktiv: mit Rscript entstünde sonst eine überflüssige Rplots.pdf.
  # Klappt das Anzeigen nicht (z. B. Plots-Fenster zu klein), läuft der Bericht
  # still weiter; die PNG ist dann schon gespeichert.
  grafik_ausgeben <- function(grafik, name, hoehe) {
    ggsave(file.path(AUSGABE_ORDNER, name), grafik,
           width = 12, height = hoehe, dpi = 150, bg = "white")
    if (interactive()) {
      suppressWarnings(try({
        if (is_ggplot(grafik)) print(grafik)
        else { grid::grid.newpage(); grid::grid.draw(grafik) }
      }, silent = TRUE))
    }
    return(invisible(NULL))
  }

  # 5b. Histogramm: Artikel je Zelle, Anteil der Zeitungen im Balken
  # (UK-Zeitungen in Blautönen, DE-Zeitungen in Orangetönen, siehe
  # zeitung_farben()). UK und DE im selben Balken, die Farben trennen sie.
  # Darunter ein Raster: Reichen die Artikel je Zeitung für STICHPROBE_N?
  balken <- in_zellen(mit_datum)
  if (nrow(balken) > 0) {
    farben <- zeitung_farben(zeitungen)
    histogramm <- balken %>%
      mutate(zeitung = factor(coalesce(zeitung, "andere Quelle"), levels = names(farben))) %>%
      ggplot(aes(zelle, fill = zeitung)) +
      geom_bar(width = 0.85, colour = "white", linewidth = 0.3) +
      scale_fill_manual(values = farben, drop = TRUE) +
      zellen_achse() +
      theme(axis.text.x = element_blank()) +   # steht unter dem Raster
      labs(x = NULL, y = "Artikel je Zeitraum", fill = "Zeitung",
           title = paste0("Artikel je Zeitraum und Zeitung (", zeitraum_text, ")"),
           subtitle = paste("Jeder Artikel einmal gezählt, auch wenn mehrere",
                            "Suchanfragen ihn fanden; grau = Quelle nicht im Sample"))

    stufen <- c(paste("reicht (ab", STICHPROBE_N, "Artikeln)"), "reicht noch nicht", "keine Artikel")
    raster <- zeitungen_nach_zeit %>%
      mutate(zelle   = factor(zelle, levels = zellen$zelle),
             zeitung = factor(zeitung, levels = rev(zeitungen$teilname)),
             stufe   = factor(case_when(artikel >= STICHPROBE_N ~ stufen[1],
                                        artikel > 0 ~ stufen[2],
                                        TRUE ~ stufen[3]), levels = stufen)) %>%
      ggplot(aes(zelle, zeitung, fill = stufe)) +
      geom_tile(colour = "white", linewidth = 0.6, show.legend = TRUE) +
      geom_text(aes(label = if_else(artikel > 0, as.character(artikel), ""),
                    colour = stufe), size = 2.3, show.legend = FALSE) +
      scale_fill_manual(values = setNames(RASTER_FARBEN, stufen), drop = FALSE) +
      scale_colour_manual(values = setNames(c("white", "#222222", "#222222"), stufen),
                          guide = "none") +
      zellen_achse() +
      theme(panel.grid = element_blank()) +
      labs(x = zellen_text, y = NULL, fill = paste("Stichprobe von", STICHPROBE_N),
           subtitle = "Artikel je Zeitung und Zeitraum")
    grafik <- untereinander(histogramm, raster, hoehen = c(2.2, 1))
    grafik_ausgeben(grafik, "zeitungen_zeit.png", hoehe = 7.5)
  }

  # 5c. Liniengrafik: Funde je Suchanfrage und Zelle, UK und DE getrennt.
  # Ein Artikel zählt bei JEDER Suchanfrage, die ihn fand. Deshalb Linien
  # statt gestapelter Balken: Die Werte addieren sich nicht zur Artikelzahl.
  funde <- artikel %>%
    filter(!is.na(datum)) %>%
    distinct(schluessel, suchanfrage, .keep_all = TRUE) %>%
    mutate(suchanfrage = coalesce(suchanfrage, "(kein Deckblatt)"),
           linie = paste0(land, ": ", suchanfrage)) %>%
    in_zellen()
  if (nrow(funde) > 0) {
    # Reihenfolge je Land wie in suchbegriffe.txt, Unbekanntes alphabetisch dahinter
    farben <- unlist(lapply(names(LAENDER_FARBEN), function(l) {
      vorhanden <- unique(funde$suchanfrage[funde$land == l])
      a <- c(intersect(anfragen, vorhanden), sort(setdiff(vorhanden, anfragen)))
      return(setNames(farbtoene(LAENDER_FARBEN[[l]], length(a), max_helligkeit = 72),
                      if (length(a)) paste0(l, ": ", a) else character(0)))
    }))
    # Zellen ohne Fund als 0, damit die Linie dort auf null fällt
    verlauf <- funde %>%
      mutate(linie = factor(linie, levels = names(farben))) %>%
      count(land, linie, zelle, .drop = FALSE) %>%
      filter(str_starts(as.character(linie), paste0(land, ":")))   # nur Linien des eigenen Landes
    grafik <- ggplot(verlauf, aes(zelle, n, colour = linie, group = linie)) +
      geom_line(linewidth = 0.7) +
      scale_colour_manual(values = farben, breaks = names(farben)) +
      zellen_achse(skalen = "free_y") +
      labs(x = zellen_text, y = "Funde je Zeitraum", colour = "Suchanfrage",
           title = paste0("Funde je Suchanfrage und Zeitraum (", zeitraum_text, ")"),
           subtitle = paste("Ein Artikel zählt bei jeder Suchanfrage, die ihn fand.",
                            "Die y-Achse hat je Land eine eigene Skala."))
    grafik_ausgeben(grafik, "suchanfragen_zeit.png", hoehe = 7)
  }

  # --- 6. Begriffsfindung über Kookkurrenz
  muster <- begriffe_zerlegen(c(anfragen, unique(artikel$suchanfrage)))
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
    return(capture.output(print(t, row.names = FALSE)))
  }
  sprachen <- c(en = "Englisch", de = "Deutsch")
  for (kuerzel in names(sprachen)) {
    texte <- ohne_dubletten$text[ohne_dubletten$sprache %in% kuerzel &
                                   !ohne_dubletten$nicht_artikel]
    vorschlag_text <- c(vorschlag_text, "",
                        paste0("== ", sprachen[kuerzel], " (", length(texte), " Artikel) =="))
    if (length(texte) == 0 || length(muster) == 0) {
      vorschlag_text <- c(vorschlag_text, "(keine Artikel oder keine Suchanfragen)")
      next
    }
    v <- suchvorschlaege(texte, muster, kuerzel)
    vorschlag_text <- c(vorschlag_text,
                        "", "Einzelwörter:", tabelle_als_text(v$woerter),
                        "", "Mehrwortausdrücke:", tabelle_als_text(v$ausdruecke))
  }
  writeLines(vorschlag_text, file.path(AUSGABE_ORDNER, "suchvorschlaege.txt"),
             useBytes = TRUE)

  # --- Auffälligkeiten in der Konsole
  je_grund <- auffaellig %>% count(grund, sort = TRUE)
  fehlende_anfragen   <- setdiff(anfragen, artikel$suchanfrage)
  sample_ohne_artikel <- setdiff(zeitungen$teilname, ohne_dubletten$zeitung)
  hinweise <- c(
    sprintf("%s: %d Artikel (siehe auffaelligkeiten.csv)", je_grund$grund, je_grund$n),
    if (length(fehlende_anfragen))
      paste("Suchanfragen ohne Datei:", paste(fehlende_anfragen, collapse = "; ")),
    if (length(sample_ohne_artikel))
      paste("Zeitungen ohne Artikel:", paste(sample_ohne_artikel, collapse = ", "))
  )
  cat("\nAuffälligkeiten:\n")
  cat(paste0("  ", if (length(hinweise)) hinweise else "keine", "\n"), sep = "")
}
