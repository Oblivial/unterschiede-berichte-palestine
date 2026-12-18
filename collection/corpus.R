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
# neu aus den Rohdaten (dauert bei ca. 6000 Artikeln unter einer Minute).
#
#
# EINGABEN (oben im Skript als Einstellungen festlegen)
# ---------------------------------------------------
# - ROHDATEN_ORDNER: wie in coverage.R (lokaler Download des Drive-Ordners in "collection/rohdaten")
# - SUCHBEGRIFFE_DATEI: wie in coverage.R
# - ggf. collection/zeitungen.csv (Zeitung -> Land, siehe coverage.R)
# - AUSGABE_DATEI: Pfad der .rds, "collection/korpus.rds".
#   NICHT in collection/ speichern: Der Korpus enthält Volltexte und darf
#   nicht ins öffentliche Repo. Hochladen auf Google Drive machen wir von Hand.
#
#
# ABLAUF
# ------
# Schritte 1–4 wie in coverage.R (Suchbegriff aus Deckblatt, lnt_read mit
# denselben Argumenten, Datum selbst umwandeln, Classification-Felder
# auslesen). Den Code in coverage.R verwalten und hier aufrufen.
#
# 5. Classification-Block aus dem Artikeltext entfernen, NACHDEM die Felder
#    ausgelesen sind (sonst zählen Schlagwörter wie "GENOCIDE (89%)" später
#    als Wörter im Artikel).
#
# 6. Filtern (jede Regel im Code kurz begründen):
#    - Zeitraum 1 Jahr um 7. Oktober
#    - nur Deutsch und Englisch
#    - nur Zeitungen aus unserem Sample (überregional, UK und DE)
#    - Nicht-Artikel entfernen, z. B. Börsenberichte ("Market Pulse",
#      "Market Daily") und andere reine Tabellen
#    - Artikel ohne Datum: nicht stillschweigend löschen, Anzahl ausgeben
#
# 7. Dubletten entfernen:
#    - Derselbe Artikel kommt in mehreren Suchen vor (Überschneidung der
#      Suchbegriffe) und oft auch mehrfach in einer Suche (Online- und
#      Printfassung).
#    - Gleicher Artikel = gleiche Zeitung + Datum + Überschrift; für fast
#      gleiche Texte zusätzlich LexisNexisTools::lnt_similarity() prüfen.
#    - Beim Zusammenführen ALLE Suchbegriffe behalten, die den Artikel
#      gefunden haben (Spalte mit mehreren Werten).
#
# 8. Spalten des fertigen Korpus (eine Zeile pro Artikel):
#    - id          eigene, stabile ID (z. B. aus Zeitung + Datum + Überschrift)
#    - land        "UK" / "DE"
#    - zeitung, datum, ueberschrift, autor, rubrik, laenge
#    - sprache, geographic, subject  (aus dem Classification-Block)
#    - suchbegriffe  alle Suchbegriffe, die den Artikel gefunden haben
#    - nach_7_okt  TRUE/FALSE (datum >= 2023-10-07)
#    - text        bereinigter Artikeltext
#    - quelldatei  Name der DOCX-Datei
#
# 9. Speichern mit saveRDS(korpus, AUSGABE_DATEI).
#
#
# PROTOKOLL (Nachvollziehbarkeit)
# -------------------------------
# Am Ende in der Konsole und als einfache Log-Datei neben der .rds ausgeben:
# Datum des Laufs, Anzahl Rohdateien, Artikel vor/nach jedem Filter- und
# Dublettenschritt, Artikel je Land und je Zeitung im fertigen Korpus.
#
# =============================================================================

