# =============================================================================
# corpus.R – Korpus aus den Nexis-Uni-Rohdaten bauen
# =============================================================================
#
# ZWECK
# -----
# Baut aus allen Nexis-Uni-Exporten einen bereinigten Korpus und speichert ihn
# als .rds-Datei. Alle späteren Analysen (Wörterbuch, Vergleich UK/DE,
# vor/nach dem 07.10.2023) arbeiten nur noch mit dieser Datei.
#
# Wird ausgeführt, wenn coverage.R eine zufriedenstellende Abdeckung zeigt.
# Das Skript hat KEINEN Zustand: Es baut den Korpus bei jedem Lauf komplett
# neu aus den Rohdaten (dauert bei ca. 2500 Artikeln etwa zwei Minuten).
#
# Ausführen im RStudio-Projekt (Arbeitsverzeichnis = Projektordner), z. B.
# mit "Source".
#
#
# EINGABEN (unten unter EINSTELLUNGEN)
# ------------------------------------
# - ROHDATEN_ORDNER: wie in coverage.R ("00_ablage/rohdaten", lokaler
#   Download des Drive-Ordners)
# - SUCHBEGRIFFE_DATEI: wie in coverage.R (nur zur Kontrolle im Protokoll)
# - ZEITUNGEN_DATEI: collection/zeitungen.csv (unser Sample, siehe coverage.R)
# - AUSGABE_DATEI: Pfad der .rds, "00_ablage/korpus.rds".
#   NICHT in collection/ speichern: Der Korpus enthält Volltexte und darf
#   nicht ins öffentliche Repo. 00_ablage/ ist durch .gitignore geschützt.
#   Hochladen auf Google Drive machen wir von Hand.
#
#
# ABLAUF
# ------
# Schritte 1–4 wie in coverage.R (Suchanfrage aus Deckblatt, Land aus
# Dateiname, lnt_read mit denselben Argumenten, Datum selbst umwandeln,
# Classification-Block aus dem Text entfernen, ohne ihn auszuwerten; Sprache
# aus dem Land: UK = Englisch, DE = Deutsch). Der Code steht in coverage.R
# und wird hier aufgerufen (rohdaten_einlesen()).
#
# 5. (entfällt: Classification-Block ist schon beim Einlesen entfernt)
#
# 6. Filtern (Begründung jeweils im Code):
#    - Artikel ohne Datum: nicht stillschweigend löschen, Anzahl ausgeben
#    - Zeitraum 1 Jahr vor bis 1 Jahr nach dem 7. Oktober 2023
#    - nur Zeitungen aus unserem Sample (überregional, UK und DE)
#    - Nicht-Artikel entfernen, z. B. Börsenberichte ("Market Pulse",
#      "Market Daily") und andere reine Tabellen
#
# 7. Dubletten entfernen:
#    - Derselbe Artikel kommt in mehreren Suchen vor (Überschneidung der
#      Suchanfragen) und oft auch mehrfach in einer Suche (Online- und
#      Printfassung).
#    - Gleicher Artikel = gleiche Zeitung + Datum + Überschrift; für fast
#      gleiche Texte zusätzlich LexisNexisTools::lnt_similarity() prüfen
#      (nur innerhalb derselben Zeitung und desselben Tages).
#    - Fast gleiche Texte derselben Zeitung an verschiedenen Tagen (z. B.
#      Agenturmeldung am Folgetag noch einmal): über gleiche Wortfolgen.
#    - Behalten wird die früheste Fassung, am selben Tag die längste.
#    - Beim Zusammenführen ALLE Suchanfragen behalten, die den Artikel
#      gefunden haben (mehrere Werte, getrennt durch " | ").
#    - Gefundene Fast-Dubletten stehen zur Kontrolle in
#      00_ablage/korpus_dubletten.csv.
#
# 8. Spalten des fertigen Korpus (eine Zeile pro Artikel):
#    - id          eigene, stabile ID aus Zeitung + Datum + Überschrift
#    - land        "UK" / "DE" (aus dem Dateinamen)
#    - zeitung     Teilname aus zeitungen.csv; quelle = Quellenname laut Nexis
#    - datum, ueberschrift, autor, rubrik, wortzahl (laut Nexis)
#    - sprache     "en"/"de" (aus dem Land: UK = en, DE = de)
#    - suchanfragen  alle Suchanfragen, die den Artikel gefunden haben,
#                    getrennt durch " | "
#    - ab_7_okt    TRUE/FALSE (datum >= 2023-10-07, Stichtag zählt mit)
#    - text        bereinigter Artikeltext
#    - quelldatei  Name der DOCX-Datei(en), getrennt durch " | "
#
# 9. Speichern mit saveRDS(korpus, AUSGABE_DATEI).
#    Einlesen später mit: korpus <- readRDS("00_ablage/korpus.rds")
#
#
# PROTOKOLL (Nachvollziehbarkeit)
# -------------------------------
# Am Ende in der Konsole und als einfache Log-Datei neben der .rds ausgeben
# (00_ablage/korpus_log.txt): Datum des Laufs, Anzahl Rohdateien, Artikel
# vor/nach jedem Filter- und Dublettenschritt, Artikel je Land und je Zeitung
# im fertigen Korpus.
#
# =============================================================================


# --- EINSTELLUNGEN -----------------------------------------------------------

ROHDATEN_ORDNER    <- "00_ablage/rohdaten"
SUCHBEGRIFFE_DATEI <- "collection/suchbegriffe.txt"
ZEITUNGEN_DATEI    <- "collection/zeitungen.csv"
AUSGABE_DATEI      <- "00_ablage/korpus.rds"

STICHTAG    <- as.Date("2023-10-07")
ZEITRAUM_VON <- as.Date("2022-10-07")   # 1 Jahr vor dem Stichtag
ZEITRAUM_BIS <- as.Date("2024-10-06")   # 1 Jahr nach dem Stichtag

# Ab dieser Ähnlichkeit (Kosinus, 0–1) gelten zwei Texte derselben Zeitung
# vom selben Tag als Dublette (z. B. Online- und Printfassung mit leicht
# geänderter Überschrift).
AEHNLICHKEIT_SCHWELLE <- 0.95

# An verschiedenen Tagen gelten zwei Texte derselben Zeitung als Dublette, wenn
# sie mindestens diesen Anteil ihrer Folgen aus 5 Wörtern gemeinsam haben (0–1).
WORTFOLGEN_SCHWELLE <- 0.6


# --- 1.–4. FUNKTIONEN AUS coverage.R LADEN UND ROHDATEN EINLESEN ------------

# coverage.R in eine eigene Umgebung laden: Dadurch ist dort
# NUR_FUNKTIONEN_LADEN = TRUE, es kommen nur die Funktionen, kein Bericht.
cov <- new.env()
source("collection/coverage.R", local = cov, encoding = "UTF-8")

if (!startsWith(AUSGABE_DATEI, "00_ablage/")) {
  stop("AUSGABE_DATEI muss in 00_ablage/ liegen: Der Korpus enthält Volltexte ",
       "und darf nicht ins öffentliche Repo.")
}
LOG_DATEI       <- sub("\\.rds$", "_log.txt", AUSGABE_DATEI)
DUBLETTEN_DATEI <- sub("\\.rds$", "_dubletten.csv", AUSGABE_DATEI)

# Protokoll: jede Zeile in die Konsole und in die Log-Datei
protokoll <- character(0)
notieren <- function(...) {
  zeile <- paste0(...)
  cat(zeile, "\n")
  protokoll <<- c(protokoll, zeile)
}
anzahl_notieren <- function(schritt, daten) {
  notieren(sprintf("  %-58s %6d", schritt, nrow(daten)))
}

notieren("Korpus-Lauf vom ", format(Sys.time(), "%Y-%m-%d %H:%M"))
notieren("Rohdaten: ", ROHDATEN_ORDNER, " | Zeitraum: ", ZEITRAUM_VON, " bis ", ZEITRAUM_BIS)

artikel   <- cov$rohdaten_einlesen(ROHDATEN_ORDNER)
zeitungen <- read.csv2(ZEITUNGEN_DATEI, fileEncoding = "UTF-8-BOM")
anfragen  <- cov$suchanfragen_lesen(SUCHBEGRIFFE_DATEI)

notieren("Rohdateien: ", n_distinct(artikel$quelldatei))
nicht_in_liste <- setdiff(unique(artikel$suchanfrage), anfragen)
if (length(nicht_in_liste)) {
  notieren("Hinweis: Suchanfragen aus Deckblättern, die nicht in ",
           SUCHBEGRIFFE_DATEI, " stehen: ", paste(nicht_in_liste, collapse = "; "))
}
ohne_land <- unique(artikel$quelldatei[is.na(artikel$land)])
if (length(ohne_land)) {
  stop("Dateien ohne UK oder DE (Großbuchstaben) im Namen: ",
       paste(ohne_land, collapse = ", "))
}

notieren("")
notieren("Artikel nach Schritt:")
anzahl_notieren("eingelesen (Artikel x Datei, mit Mehrfachfunden)", artikel)


# --- 6. FILTERN --------------------------------------------------------------

artikel <- artikel %>% mutate(zeitung = cov$zeitungen_aus_quellen(quelle, zeitungen))

# Ohne Datum kann ein Artikel weder dem Zeitraum noch vor/nach dem 7. Oktober
# zugeordnet werden. Nicht still löschen: Anzahl und Beispiele ins Protokoll.
ohne_datum <- artikel %>% filter(is.na(datum))
if (nrow(ohne_datum) > 0) {
  notieren("  ACHTUNG: ", nrow(ohne_datum), " Artikel ohne erkennbares Datum ",
           "(Datumsformat prüfen, ggf. in rohdaten_einlesen() in coverage.R anpassen). Beispiele:")
  for (i in seq_len(min(10, nrow(ohne_datum)))) {
    notieren("    [", ohne_datum$quelldatei[i], "] '", ohne_datum$datum_roh[i], "' – ",
             ohne_datum$ueberschrift[i])
  }
}
artikel <- artikel %>% filter(!is.na(datum))
anzahl_notieren("mit erkennbarem Datum", artikel)

# Zeitraum: je ein Jahr vor und nach dem 7. Oktober 2023, damit beide Seiten
# des Vergleichs gleich lang sind.
artikel <- artikel %>% filter(datum >= ZEITRAUM_VON, datum <= ZEITRAUM_BIS)
anzahl_notieren("im Zeitraum", artikel)

# Sample: nur überregionale Zeitungen aus collection/zeitungen.csv; regionale
# Blätter, Nachrichtenagenturen, Blogs usw. gehören nicht zur Fragestellung.
artikel <- artikel %>% filter(!is.na(zeitung))
anzahl_notieren("Zeitung im Sample (zeitungen.csv)", artikel)

# Land aus dem Dateinamen soll zum Land der Zeitung passen; sonst ist
# vermutlich eine Datei falsch benannt.
falsches_land <- artikel %>%
  mutate(land_laut_liste = zeitungen$land[match(zeitung, zeitungen$teilname)]) %>%
  filter(land != land_laut_liste) %>%
  distinct(quelldatei, zeitung, land, land_laut_liste)
if (nrow(falsches_land) > 0) {
  notieren("  ACHTUNG: Land im Dateinamen passt nicht zu zeitungen.csv ",
           "(Land aus dem Dateinamen wird verwendet):")
  for (i in seq_len(nrow(falsches_land))) {
    with(falsches_land[i, ], notieren("    ", quelldatei, ": ", zeitung,
                                      " ist laut Liste ", land_laut_liste, ", Datei sagt ", land))
  }
}

# Nicht-Artikel: Börsenberichte und reine Tabellen enthalten keine
# Berichterstattung, würden aber Wortzählungen verzerren.
artikel <- artikel %>% filter(!cov$ist_nicht_artikel(ueberschrift, text))
anzahl_notieren("ohne Nicht-Artikel (Börsenberichte, Tabellen)", artikel)


# --- 7. DUBLETTEN ENTFERNEN --------------------------------------------------

werte_zusammenfassen <- function(x) {
  return(paste(sort(unique(unlist(strsplit(x, " | ", fixed = TRUE)))), collapse = " | "))
}

# Behalten wird die früheste Fassung (Datum der ersten Veröffentlichung), am
# selben Tag die längste (meist die vollständige); Suchanfragen und Quelldateien
# aller Fassungen bleiben erhalten.
dubletten_zusammenfuehren <- function(daten, gruppe) {
  return(
    daten %>%
      group_by({{ gruppe }}) %>%
      mutate(suchanfragen = werte_zusammenfassen(suchanfragen),
             quelldatei   = werte_zusammenfassen(quelldatei)) %>%
      arrange(datum, desc(nchar(text)), quelldatei, lnt_id, .by_group = TRUE) %>%
      slice(1) %>%
      ungroup()
  )
}

artikel <- artikel %>%
  mutate(suchanfragen = suchanfrage,
         schluessel = cov$artikel_schluessel(zeitung, datum, ueberschrift)) %>%
  dubletten_zusammenfuehren(schluessel)
anzahl_notieren("ohne Dubletten (Zeitung + Datum + Überschrift)", artikel)

# Fast gleiche Texte an verschiedenen Tagen. Hier reicht der Vergleich von
# lnt_similarity nicht: Er zählt nur, welche Wörter vorkommen, und hält deshalb
# auch verschiedene Liveblogs und lange Berichte zum selben Thema für gleich.
# Gleiche Wortfolgen gibt es dagegen nur bei wirklich übernommenem Text.
paare_an_verschiedenen_tagen <- function(daten, schwelle = WORTFOLGEN_SCHWELLE) {
  je_zeitung <- lapply(split(daten, daten$zeitung), function(d) {
    woerter <- as.list(tokens_tolower(tokens(d$text, remove_punct = TRUE, remove_symbols = TRUE)))
    folgen <- lapply(woerter, function(w) {
      start <- seq_len(max(length(w) - 4, 0))
      return(unique(paste(w[start], w[start + 1], w[start + 2], w[start + 3], w[start + 4])))
    })
    anzahl <- lengths(folgen, use.names = FALSE)
    # Tabelle Artikel x Wortfolge; mit sich selbst multipliziert ergibt sie je
    # Artikelpaar die Zahl der gemeinsamen Folgen
    alle <- unlist(folgen, use.names = FALSE)
    artikel_x_folge <- Matrix::sparseMatrix(i = rep(seq_along(folgen), anzahl),
                                            j = match(alle, unique(alle)), x = 1,
                                            dims = c(length(folgen), length(unique(alle))))
    gemeinsam <- as(as(Matrix::tcrossprod(artikel_x_folge), "generalMatrix"), "TsparseMatrix")
    return(
      tibble(a = gemeinsam@i + 1L, b = gemeinsam@j + 1L, n = gemeinsam@x) %>%
        filter(a < b, d$datum[a] != d$datum[b]) %>%
        mutate(aehnlichkeit = n / (anzahl[a] + anzahl[b] - n)) %>%   # Jaccard
        filter(aehnlichkeit >= schwelle) %>%
        transmute(artikel_a = d$zeile[a], artikel_b = d$zeile[b],
                  aehnlichkeit = round(aehnlichkeit, 3))
    )
  })
  return(bind_rows(je_zeitung))
}

# Fast gleiche Texte vom selben Tag (z. B. Online-/Printfassung mit anderer Überschrift).
# lnt_similarity vergleicht nur Artikel vom selben Tag; wir werten nur Paare
# derselben Zeitung als Dublette (gleiche Agenturmeldung in zwei Zeitungen
# bleibt zweimal im Korpus, weil wir Zeitungen vergleichen).
artikel <- artikel %>% mutate(zeile = row_number())
aehnlich <- if (nrow(artikel) > 1) {
  lnt_similarity(texts = artikel$text, dates = artikel$datum, IDs = artikel$zeile,
                 threshold = AEHNLICHKEIT_SCHWELLE, verbose = FALSE,
                 rel_dist = FALSE)   # Zeichenabstand: ungenutzt, bei langen Texten sehr langsam
} else NULL
paare <- tibble(artikel_a = integer(0), artikel_b = integer(0), aehnlichkeit = numeric(0))
if (!is.null(aehnlich) && nrow(aehnlich) > 0) {
  paare <- as_tibble(aehnlich) %>%
    transmute(artikel_a = as.integer(ID_original), artikel_b = as.integer(ID_duplicate),
              aehnlichkeit = round(Similarity, 3)) %>%
    filter(artikel$zeitung[artikel_a] == artikel$zeitung[artikel_b])
}
paare <- bind_rows("selber Tag" = paare,
                   "verschiedene Tage" = paare_an_verschiedenen_tagen(artikel),
                   .id = "vergleich")
if (nrow(paare) > 0) {
  # Zur Kontrolle von Hand speichern (enthält nur Überschriften)
  cov$csv_speichern(paare %>% mutate(zeitung = artikel$zeitung[artikel_a],
                                     datum_a = artikel$datum[artikel_a],
                                     datum_b = artikel$datum[artikel_b],
                                     ueberschrift_a = artikel$ueberschrift[artikel_a],
                                     ueberschrift_b = artikel$ueberschrift[artikel_b]),
                    DUBLETTEN_DATEI)

  # Paare zu Gruppen verbinden (A~B und B~C -> A, B, C sind ein Artikel)
  gruppe <- seq_len(nrow(artikel))
  wurzel <- function(i) { while (gruppe[i] != i) i <- gruppe[i]; return(i) }
  for (k in seq_len(nrow(paare))) {
    a <- wurzel(paare$artikel_a[k])
    b <- wurzel(paare$artikel_b[k])
    if (a != b) gruppe[max(a, b)] <- min(a, b)
  }
  artikel$gruppe <- vapply(seq_len(nrow(artikel)), wurzel, integer(1))
  artikel <- dubletten_zusammenfuehren(artikel, gruppe)
}
anzahl_notieren("ohne Fast-Dubletten (selber Tag / verschiedene Tage)", artikel)
notieren("    gefundene Paare: ", sum(paare$vergleich == "selber Tag"), " am selben Tag, ",
         sum(paare$vergleich == "verschiedene Tage"), " an verschiedenen Tagen")


# --- 8. SPALTEN DES FERTIGEN KORPUS ------------------------------------------

id_teil <- function(x, max_zeichen) {
  x <- stringi::stri_trans_general(cov$vereinfachen(x), "Latin-ASCII")
  return(str_sub(str_replace_all(x, " ", "-"), 1, max_zeichen))
}

korpus <- artikel %>%
  arrange(land, zeitung, datum, ueberschrift) %>%
  transmute(
    id = make.unique(paste(id_teil(zeitung, 25), format(datum),
                           id_teil(ueberschrift, 40), sep = "_"), sep = "_"),
    land, zeitung, quelle, datum, ueberschrift, autor, rubrik, wortzahl,
    sprache, suchanfragen,
    ab_7_okt = datum >= STICHTAG,
    text, quelldatei
  )


# --- 9. SPEICHERN UND PROTOKOLL ----------------------------------------------

saveRDS(korpus, AUSGABE_DATEI)

notieren("")
notieren("Fertiger Korpus: ", nrow(korpus), " Artikel -> ", AUSGABE_DATEI)
notieren("")
notieren("Je Land und vor/nach dem 7. Oktober 2023:")
tab <- korpus %>% count(land, ab_7_okt) %>%
  mutate(zeitraum = if_else(ab_7_okt, "ab 7. Okt.", "vor 7. Okt."))
for (i in seq_len(nrow(tab))) {
  notieren(sprintf("  %-4s %-12s %6d", tab$land[i], tab$zeitraum[i], tab$n[i]))
}
notieren("")
notieren("Je Zeitung:")
tab <- korpus %>% count(land, zeitung) %>% arrange(land, desc(n))
for (i in seq_len(nrow(tab))) {
  notieren(sprintf("  %-4s %-35s %6d", tab$land[i], tab$zeitung[i], tab$n[i]))
}
fehlend <- setdiff(zeitungen$teilname, korpus$zeitung)
if (length(fehlend)) {
  notieren("  Ohne Artikel im Korpus: ", paste(fehlend, collapse = ", "))
}

writeLines(protokoll, LOG_DATEI, useBytes = TRUE)
cat("\nProtokoll gespeichert in", LOG_DATEI, "\n")
