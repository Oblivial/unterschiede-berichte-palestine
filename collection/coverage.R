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
#   (collection/suchbegriffe.txt, eine vollständige Nexis-Suchanfrage pro
#   Zeile, im Code "Suchanfrage"). Darf ins Repo, Suchbegriffe sind nicht
#   geschützt.
# - ZEITUNGEN_DATEI: unser Sample (collection/zeitungen.csv). Je Zeile eine
#   überregionale Zeitung mit Land und einem regulären Ausdruck ("muster"),
#   der auf die Quellennamen in Nexis passt (Groß-/Kleinschreibung egal).
#   Ein Muster deckt auch Online-/Sonntagsausgaben ab, wenn gewünscht.
#   Format wie alle CSVs im Projekt: für deutsches Excel (Semikolon, UTF-8
#   mit BOM). In Excel speichern als "CSV UTF-8 (durch Trennzeichen getrennt)".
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
# - Die Suchanfrage wird aus dem Deckblatt der Datei gelesen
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
# 2. Je DOCX-Datei die Suchanfrage aus dem Deckblatt und das Land aus dem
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
#    - remove_classification = FALSE: Den Classification-Block schneiden
#      wir selbst ab (Schritt 4), unser Muster kennt auch die deutschen
#      Bezeichnungen.
#    - convert_date = FALSE: Die automatische Datumsumwandlung scheitert,
#      sobald deutsche und englische Artikel gemischt sind (im Test fehlte bei
#      26 von 125 Artikeln das Datum). Datum stattdessen selbst umwandeln
#      (datum_umwandeln()): englisch "December 7, 2026" / deutsch
#      "7. Dezember 2026". Die Schreibweise der deutschen Exporte war beim
#      Schreiben noch nicht geprüft: Artikel ohne erkennbares Datum stehen im
#      Bericht (auffaelligkeiten.csv), dann ggf. datum_umwandeln() anpassen.
#
# 4. Den Classification-Block am Ende jedes Artikels aus dem Text entfernen
#    und NICHT auswerten: Nexis erklärt nirgends, wie Language, Geographic,
#    Subject usw. zustande kommen, damit sind sie für uns unbrauchbar. Im Text
#    würden die Schlagwörter (z. B. "GENOCIDE (89%)") sonst als Wörter des
#    Artikels zählen.
#    Die Sprache folgt aus dem Land im Dateinamen: UK = Englisch ("en"),
#    DE = Deutsch ("de").
#
# 5. Bericht nach collection/coverage. Alle Zählungen stehen in EINER Datei,
#    uebersicht.csv (eine Zeile je Zahl: bereich, merkmal, UK, DE, gesamt;
#    in Excel nach "bereich" filtern). Daneben nur auffaelligkeiten.csv
#    (die einzelnen auffälligen Artikel zum Nachprüfen) und die Grafik.
#    Inhalt der Übersicht:
#    - Artikel gesamt und je Datei/Suchanfrage
#    - Überschneidung: wie viele Artikel von mehreren Suchanfragen gefunden
#      wurden (gleicher Artikel = gleiche Zeitung + Datum + Überschrift)
#    - Artikel je Land (UK / DE) und je Zeitung
#    - Artikel je Jahr bzw. Monat, getrennt nach Land; dazu vor/nach dem
#      07.10.2023 (zentral für die Forschungsfrage)
#    - Auffälligkeiten: Artikel ohne erkennbares Datum, außerhalb von
#      2020-01-01 bis 2026-12-31, aus nicht überregionalen Quellen,
#      Nicht-Artikel wie Börsenberichte ("Market Pulse", "Market Daily")
#    - Beide Grafiken zählen in ZELLEN statt Kalendermonaten: Zeiträume der
#      Länge ZELLE_LAENGE (Einstellung, z. B. "1 month" oder "30 days"), vom
#      07.10.2023 aus gezählt (Zelle +1 = 07.10.–06.11.2023, Zelle -1 =
#      07.09.–06.10.2023), nur im Korpus-Zeitraum ±1 Jahr. Grund: Später
#      ziehen wir Stichproben mit gleich vielen Artikeln je Zelle und Zeitung,
#      die Grafiken zeigen, wie gut die Zellen gefüllt sind.
#    - Histogramm coverage/datespread.png: Artikel je Zelle (x), Anteil der
#      Zeitungen als Teil vom Balken (y), UK und DE im selben Balken. Farben
#      je Zeitung sind Abwandlungen der Länderfarbe (UK blau, DE orange),
#      siehe zeitung_farben()
#    - Liniengrafik coverage/suchanfragen_zeit.png: Funde je Suchanfrage und
#      Zelle, UK und DE untereinander, Farben ebenso aus der Länderfarbe.
#      Ein Artikel zählt hier bei jeder Suchanfrage, die ihn fand.
#    Jeder Artikel zählt einmal (Dubletten über Suchanfragen hinweg
#    zusammengefasst); Ausnahme: Zählung je Datei.
#
# 6. Begriffsfindung (Exposé: "R-Skript, um weitere für das Thema relevante
#    Suchbegriffe zu entdecken") über Kookkurrenz:
#    - je Sprache (UK-Dateien Englisch, DE-Dateien Deutsch) die Wörter im
#      Umfeld (±FENSTER Wörter) der bisherigen Suchbegriffe mit dem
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

# Überschriften, die auf Nicht-Artikel hinweisen (regulärer Ausdruck,
# Groß-/Kleinschreibung egal). Bei Bedarf ergänzen.
NICHT_ARTIKEL_MUSTER <- "market pulse|market daily|top movers|end of day \\(eod\\)"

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
# Bringt die Projektbibliothek auf den Stand von renv.lock: installiert
# fehlende Pakete (z. B. nach dem Klonen oder auf einem neuen Rechner) und
# passt Versionen an, wenn jemand renv.lock aktualisiert hat. Ist alles
# aktuell, passiert nichts. Neue Pakete kommen so ins Projekt:
# renv::install("paket"), dann renv::snapshot() und renv.lock committen.

renv::restore(prompt = FALSE)

pakete <- c("LexisNexisTools", "dplyr", "stringr", "ggplot2",
            "quanteda", "quanteda.textstats")
fehlend <- pakete[!vapply(pakete, requireNamespace, logical(1), quietly = TRUE)]
if (length(fehlend) > 0) {
  stop("Diese Pakete fehlen auch nach renv::restore(): ",
       paste(fehlend, collapse = ", "),
       "\nStehen sie in renv.lock? Sonst: renv::install() und renv::snapshot().",
       call. = FALSE)
}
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

# Schritt 2b: Suchanfrage aus dem Deckblatt ("Search Terms: ...").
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
  suchanfrage_vereinheitlichen(str_remove(zeile, "^[^:]+:"))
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

# Schritt 4: Classification-Block (ab der Zeile "Classification" bis zum
# Ende) aus dem Text entfernen. Der Inhalt wird nicht ausgewertet.
CLASSIFICATION_MUSTER <- "(?s)\\n\\s*(Classification|Klassifikation|Klassifizierung)\\s*\\n.*$"

classification_entfernen <- function(text) {
  str_trim(str_remove(text, CLASSIFICATION_MUSTER))
}

# Sprache aus dem Land (Dateiname): UK -> "en", DE -> "de".
sprache_aus_land <- function(land) {
  unname(c(UK = "en", DE = "de")[land])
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
    suchanfrage = vapply(dateien, deckblatt_lesen, character(1), USE.NAMES = FALSE)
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
      wortzahl     = as.integer(str_remove_all(str_extract(Length, "\\d[\\d.,]*"), "[.,]")),
      text         = classification_entfernen(Article)   # Schritt 4
    ) %>%
    left_join(dateiinfo, by = "quelldatei") %>%
    mutate(sprache = sprache_aus_land(land)) %>%
    relocate(text, .after = last_col())
}

# Groß-/Kleinschreibung spielt bei Suchanfragen keine Rolle. Deshalb werden
# Suchanfragen aus Deckblatt und suchbegriffe.txt gleich beim Einlesen klein
# geschrieben und Leerzeichen vereinheitlicht:
# Gaza OR "West Bank" und gaza or "west bank" sind dieselbe Anfrage.
# Alle Zählungen, Vergleiche, Grafiken und der Korpus sehen nur diese Form.
suchanfrage_vereinheitlichen <- function(x) {
  str_to_lower(str_squish(x))
}

suchanfragen_lesen <- function(datei) {
  if (!file.exists(datei)) {
    warning("Suchbegriffsliste fehlt: ", datei, call. = FALSE)
    return(character(0))
  }
  # "UTF-8-BOM": liest UTF-8 mit und ohne BOM (z. B. vom Windows-Editor)
  verbindung <- file(datei, encoding = "UTF-8-BOM")
  on.exit(close(verbindung))
  zeilen <- str_squish(readLines(verbindung, warn = FALSE))
  unique(suchanfrage_vereinheitlichen(zeilen[zeilen != "" & !str_starts(zeilen, "#")]))
}

# CSV-Format für deutsches Excel: Semikolon als Trennzeichen, Komma als
# Dezimalzeichen (write.csv2/read.csv2) und UTF-8 mit BOM, sonst zeigt
# Excel Umlaute falsch an. Gilt für alle CSVs des Projekts.
csv_speichern <- function(daten, pfad) {
  verbindung <- file(pfad, open = "w", encoding = "UTF-8")
  on.exit(close(verbindung))
  writeLines("\ufeff", verbindung, sep = "")   # BOM: "diese Datei ist UTF-8"
  write.csv2(daten, verbindung, row.names = FALSE, na = "")
}

# zeitungen.csv wird in Excel bearbeitet. Dort speichern als
# "CSV UTF-8 (durch Trennzeichen getrennt)", sonst gehen Umlaute kaputt.
zeitungen_lesen <- function(datei) {
  zeitungen <- read.csv2(datei, fileEncoding = "UTF-8-BOM", stringsAsFactors = FALSE)
  if (!all(c("zeitung", "land", "muster") %in% names(zeitungen))) {
    stop(datei, " braucht die Spalten zeitung;land;muster, getrennt durch ",
         "Semikolon. Gefunden: ", paste(names(zeitungen), collapse = ", "),
         call. = FALSE)
  }
  if (!all(validUTF8(unlist(zeitungen)))) {
    stop(datei, " ist nicht UTF-8. In Excel speichern als ",
         "\"CSV UTF-8 (durch Trennzeichen getrennt)\".", call. = FALSE)
  }
  zeitungen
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

# Farben für die Grafiken. Jede Zeitung bzw. Suchanfrage bekommt eine
# Abwandlung der Farbe ihres Landes (UK blau, DE orange). Wird bei jedem Lauf
# neu berechnet, Neues bekommt also automatisch eine Farbe.
LAENDER_FARBEN <- c(UK = "#257de0", DE = "#f47230")
ANDERE_FARBE   <- "#9c9c9c"   # Quellen außerhalb des Samples

# n Abwandlungen einer Farbe im HCL-Farbraum: Helligkeit ±25 und Farbton ±10
# Grad um die Ausgangsfarbe, Buntheit bleibt. Helle und dunkle Töne wechseln
# sich in der Reihenfolge ab, damit Nachbarn (Teile eines Balkens, Einträge
# der Legende) gut zu unterscheiden sind. max_helligkeit: für dünne Linien
# niedriger setzen, sonst sind die hellsten Töne auf Weiß kaum zu sehen.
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
  grDevices::hcl(h = farbton + seq(-10, 10, length.out = n),
                 c = buntheit, l = stufen[abwechselnd], fixup = TRUE)
}

# Zellen um den Stichtag (siehe ZELLE_LAENGE): eine Zeile je Zelle mit
# Nummer (-k ... -1, +1 ... +m, keine 0), Beginn und Ende. Geht der Zeitraum
# nicht glatt auf, ist die äußerste Zelle kürzer (vollstaendig = FALSE).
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
  tibble(zelle  = c(-seq_along(beginn_vor), seq_along(beginn_nach)),
         beginn = c(beginn_vor, beginn_nach),
         ende   = c(ende_vor, ende_nach)) %>%
    mutate(vollstaendig = beginn >= von & ende <= bis,
           beginn = pmax(beginn, von), ende = pmin(ende, bis)) %>%
    arrange(zelle)
}

# Zellennummer für jedes Datum (NA außerhalb des Zeitraums).
zelle_zuordnen <- function(datum, zellen) {
  i <- findInterval(as.numeric(datum), as.numeric(zellen$beginn))
  i[i == 0] <- NA
  ifelse(!is.na(i) & datum <= zellen$ende[i], zellen$zelle[i], NA_integer_)
}

# Achsenbeschriftung: nur die Nummer ("+1", "-1"); "*" = verkürzte Zelle
# am Rand. Die Einheit steht im Achsentitel (zellen_einheit()).
zellen_beschriftung <- function(zellen) {
  paste0(if_else(zellen$zelle > 0, "+", "-"), abs(zellen$zelle),
         if_else(zellen$vollstaendig, "", "*"))
}

# Einheit einer Zelle auf Deutsch, aus ZELLE_LAENGE: "1 month" -> "Monate",
# "2 months" -> "Zellen à 2 Monate", "30 days" -> "Zellen à 30 Tage".
zellen_einheit <- function(laenge = ZELLE_LAENGE) {
  teile <- str_match(str_to_lower(str_squish(laenge)), "^(\\d*) ?([a-z]+?)s?$")
  anzahl  <- if (is.na(teile[1]) || teile[2] == "") 1 else as.integer(teile[2])
  einheit <- c(day = "Tage", week = "Wochen", month = "Monate",
               quarter = "Quartale", year = "Jahre")[teile[3]]
  if (is.na(einheit)) return(paste("Zellen à", laenge))
  if (anzahl == 1) einheit else paste("Zellen à", anzahl, einheit)
}

# Benannter Vektor Zeitung -> Farbe, dazu "andere Quelle" in Grau.
zeitung_farben <- function(zeitungen) {
  farben <- unlist(lapply(names(LAENDER_FARBEN), function(land) {
    namen <- zeitungen$zeitung[zeitungen$land == land]
    setNames(farbtoene(LAENDER_FARBEN[[land]], length(namen)), namen)
  }))
  c(farben, "andere Quelle" = ANDERE_FARBE)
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
    ist_tabelle(text)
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
                            max_vorschlaege = MAX_VORSCHLAEGE) {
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
    woerter <- textstat_keyness(d, target = seq_len(ndoc(d)) <= ndoc(d_innen)) %>%
      as.data.frame() %>%
      filter(chi2 > 0) %>%
      transmute(begriff = feature, chi2 = round(chi2, 1),
                im_umfeld = n_target, sonst = n_reference) %>%
      head(max_vorschlaege)
  }

  ausdruecke <- textstat_collocations(innen, size = 2:3, min_count = min_haeufigkeit)
  if (nrow(ausdruecke) > 0) {
    ausdruecke <- ausdruecke %>%
      as.data.frame() %>%
      filter(z > 3) %>%
      arrange(desc(count)) %>%
      transmute(begriff = collocation, haeufigkeit = count, z = round(z, 1)) %>%
      head(max_vorschlaege)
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
  bericht_speichern <- function(daten, name) {
    csv_speichern(daten, file.path(AUSGABE_ORDNER, name))
  }

  # Schritte 2–4
  artikel   <- rohdaten_einlesen(ROHDATEN_ORDNER)
  anfragen  <- suchanfragen_lesen(SUCHBEGRIFFE_DATEI)
  zeitungen <- zeitungen_lesen(ZEITUNGEN_DATEI)

  artikel <- artikel %>%
    mutate(
      zeitung      = zeitung_zuordnen(quelle, zeitungen),
      land_laut_liste = zeitungen$land[match(zeitung, zeitungen$zeitung)],
      schluessel   = artikel_schluessel(coalesce(zeitung, quelle),
                                        coalesce(format(datum), datum_roh),
                                        ueberschrift),
      nicht_artikel = ist_nicht_artikel(ueberschrift, text)
    )

  # Jeder Artikel nur einmal (für Zählungen nach Land, Zeitung, Zeit)
  ohne_dubletten <- artikel %>%
    group_by(schluessel) %>%
    mutate(n_anfragen = n_distinct(suchanfrage),
           alle_anfragen = paste(sort(unique(suchanfrage)), collapse = " | ")) %>%
    slice(1) %>%
    ungroup()

  # --- 5. Übersicht: alle Zählungen in EINER Tabelle (uebersicht.csv)
  # Eine Zeile je Zahl. Spalten: bereich (wonach gezählt), merkmal (welcher
  # Wert), Anzahl Artikel in UK, DE und gesamt. In Excel nach "bereich" filtern.
  # Jeder Artikel zählt einmal, auch wenn mehrere Suchanfragen ihn fanden.
  # Ausnahmen: "Gesamt / Artikel inkl. Mehrfachfunde" und bereich "Datei".

  # Zählt Artikel je Merkmal und Land. Reihenfolge: nach Merkmal (alphabetisch
  # bzw. Reihenfolge eines Faktors) oder nach Anzahl absteigend.
  zaehlen <- function(daten, bereich, merkmal, nach_anzahl = FALSE) {
    tabelle <- daten %>%
      mutate(merkmal = {{ merkmal }}) %>%
      group_by(merkmal, .drop = FALSE) %>%   # Faktor-Stufen ohne Artikel: Zeile mit 0
      summarise(UK = sum(land %in% "UK"), DE = sum(land %in% "DE"),
                gesamt = n(), .groups = "drop") %>%
      mutate(merkmal = as.character(merkmal))
    if (nach_anzahl) tabelle <- arrange(tabelle, desc(gesamt), merkmal)
    mutate(tabelle, bereich = bereich, .before = 1)
  }
  # Merkmale ohne einen einzigen Artikel als Zeile mit 0
  nullzeilen <- function(bereich, merkmale) {
    tibble(bereich = rep(bereich, length(merkmale)), merkmal = merkmale,
           UK = 0L, DE = 0L, gesamt = 0L)
  }

  mit_datum <- ohne_dubletten %>% filter(!is.na(datum))
  vor_nach  <- function(datum) {
    factor(if_else(datum < STICHTAG, "vor 7.10.2023", "ab 7.10.2023"),
           levels = c("vor 7.10.2023", "ab 7.10.2023"))
  }

  # Auffälligkeiten: eine Zeile pro Artikel und Grund (-> auffaelligkeiten.csv)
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

  # Paare von Suchanfragen, die denselben Artikel gefunden haben
  anfrage_je_artikel <- artikel %>% distinct(schluessel, suchanfrage)
  paare <- anfrage_je_artikel %>%
    inner_join(anfrage_je_artikel, by = "schluessel", relationship = "many-to-many") %>%
    filter(suchanfrage.x < suchanfrage.y) %>%
    left_join(ohne_dubletten %>% select(schluessel, land), by = "schluessel")

  fehlende_anfragen   <- setdiff(anfragen, artikel$suchanfrage)
  sample_ohne_artikel <- setdiff(zeitungen$zeitung, ohne_dubletten$zeitung)

  uebersicht <- bind_rows(
    zaehlen(artikel %>% distinct(quelldatei, land), "Gesamt", "Dateien"),
    zaehlen(artikel, "Gesamt", "Artikel inkl. Mehrfachfunde"),
    zaehlen(ohne_dubletten, "Gesamt", "Artikel ohne Dubletten"),
    zaehlen(mit_datum, "Vor/nach 7.10.2023 (alle)", vor_nach(datum)),
    zaehlen(mit_datum %>% filter(datum >= KORPUS_VON, datum <= KORPUS_BIS),
            "Vor/nach 7.10.2023 (±1 Jahr wie Korpus)", vor_nach(datum)),
    zaehlen(artikel %>% distinct(schluessel, suchanfrage, .keep_all = TRUE),
            "Suchanfrage", suchanfrage, nach_anzahl = TRUE),
    nullzeilen("Suchanfrage", paste(fehlende_anfragen, "(keine Datei)")),
    zaehlen(ohne_dubletten %>% filter(n_anfragen == 1),
            "Suchanfrage (nur hier gefunden)", alle_anfragen, nach_anzahl = TRUE),
    zaehlen(ohne_dubletten, "Überschneidung",
            paste("von", n_anfragen, "Suchanfrage(n) gefunden")),
    zaehlen(paare, "Überschneidung (Paare)",
            paste(suchanfrage.x, "&", suchanfrage.y), nach_anzahl = TRUE),
    zaehlen(ohne_dubletten %>% filter(!is.na(zeitung)), "Zeitung (Sample)", zeitung,
            nach_anzahl = TRUE),
    nullzeilen("Zeitung (Sample)", sample_ohne_artikel),
    zaehlen(ohne_dubletten %>% filter(is.na(zeitung)), "Quelle nicht im Sample", quelle,
            nach_anzahl = TRUE),
    zaehlen(mit_datum, "Jahr", format(datum, "%Y")),
    zaehlen(mit_datum, "Monat", format(datum, "%Y-%m")),
    zaehlen(auffaellig, "Auffälligkeit", grund, nach_anzahl = TRUE),
    zaehlen(artikel, "Datei", quelldatei)
  )
  bericht_speichern(uebersicht, "uebersicht.csv")
  bericht_speichern(auffaellig, "auffaelligkeiten.csv")

  # --- 5b./5c. Grafiken in Zellen um den Stichtag (siehe ZELLE_LAENGE)
  # Nur der Korpus-Zeitraum (KORPUS_VON bis KORPUS_BIS), denn nur dort wird
  # später gezogen.
  # Die Zählung nach Kalendermonaten über 2020–2026 steht in uebersicht.csv.
  zellen <- zellen_bilden()
  # Bei vielen Zellen nur jede k-te beschriften (±1 immer), damit nichts überlappt
  jede_kte <- ceiling(nrow(zellen) / 24)
  zeitraum_text <- paste0("Korpus-Zeitraum ", format(KORPUS_VON, "%d.%m.%Y"), "–",
                          format(KORPUS_BIS, "%d.%m.%Y"))
  # skalen = NULL: UK und DE in einem Feld; sonst je Land ein Feld untereinander
  zellen_achse <- function(skalen = NULL) {
    list(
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
    )
  }
  zellen_text <- paste0(
    zellen_einheit(), " ab dem ", format(STICHTAG, "%d.%m.%Y"), " (gestrichelt)",
    if (!all(zellen$vollstaendig)) "; * = verkürzte Zelle am Rand des Zeitraums" else "")
  in_zellen <- function(daten) {
    daten %>%
      mutate(zelle = zelle_zuordnen(datum, zellen)) %>%
      filter(!is.na(zelle), land %in% names(LAENDER_FARBEN)) %>%
      mutate(zelle = factor(zelle, levels = zellen$zelle),
             land  = factor(land, levels = names(LAENDER_FARBEN)))
  }

  # 5b. Histogramm: Artikel je Zelle, Anteil der Zeitungen im Balken
  # (UK-Zeitungen in Blautönen, DE-Zeitungen in Orangetönen, siehe
  # zeitung_farben()). UK und DE im selben Balken, die Farben trennen sie.
  balken <- in_zellen(mit_datum)
  if (nrow(balken) > 0) {
    farben <- zeitung_farben(zeitungen)
    grafik <- balken %>%
      mutate(zeitung = factor(coalesce(zeitung, "andere Quelle"), levels = names(farben))) %>%
      ggplot(aes(zelle, fill = zeitung)) +
      geom_bar(width = 0.85, colour = "white", linewidth = 0.3) +
      scale_fill_manual(values = farben, drop = TRUE) +
      zellen_achse() +
      labs(x = zellen_text, y = "Artikel je Zelle", fill = "Zeitung",
           title = paste0("Artikel je Zelle und Zeitung (", zeitraum_text, ")"),
           subtitle = paste("Jeder Artikel einmal gezählt, auch wenn mehrere",
                            "Suchanfragen ihn fanden; grau = Quelle nicht im Sample"))
    ggsave(file.path(AUSGABE_ORDNER, "datespread.png"), grafik,
           width = 12, height = 5.5, dpi = 150, bg = "white")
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
      setNames(farbtoene(LAENDER_FARBEN[[l]], length(a), max_helligkeit = 72),
               if (length(a)) paste0(l, ": ", a) else character(0))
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
      labs(x = zellen_text, y = "Funde je Zelle", colour = "Suchanfrage",
           title = paste0("Funde je Suchanfrage und Zelle (", zeitraum_text, ")"),
           subtitle = paste("Ein Artikel zählt bei jeder Suchanfrage, die ihn fand.",
                            "Die y-Achse hat je Land eine eigene Skala."))
    ggsave(file.path(AUSGABE_ORDNER, "suchanfragen_zeit.png"), grafik,
           width = 12, height = 7, dpi = 150, bg = "white")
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
    capture.output(print(t, row.names = FALSE))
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

  # --- Kurzbericht in der Konsole (Auszug aus uebersicht.csv)
  cat("\n================ ABDECKUNGSBERICHT ================\n")
  for (b in c("Gesamt", "Vor/nach 7.10.2023 (alle)", "Vor/nach 7.10.2023 (±1 Jahr wie Korpus)",
              "Suchanfrage", "Überschneidung", "Auffälligkeit")) {
    cat("\n", b, ":\n", sep = "")
    teil <- uebersicht[uebersicht$bereich == b, -1]
    if (nrow(teil) == 0) cat("  (keine Artikel)\n")
    else print(as.data.frame(teil), row.names = FALSE)
  }
  if (length(sample_ohne_artikel)) {
    cat("\nZeitungen aus dem Sample OHNE Artikel:\n  ",
        paste(sample_ohne_artikel, collapse = ", "), "\n")
  }
  cat("\nVollständig in", file.path(AUSGABE_ORDNER, "uebersicht.csv"),
      "\nDazu auffaelligkeiten.csv, datespread.png, suchanfragen_zeit.png",
      "und suchvorschlaege.txt\n")
}
