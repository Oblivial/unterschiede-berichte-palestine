# Paketbibliothek ausserhalb von OneDrive ablegen: OneDrive sperrt Dateien
# im Projektordner, wodurch Paketinstallationen fehlschlagen.
if (.Platform$OS.type == "windows" &&
    !nzchar(Sys.getenv("RENV_PATHS_LIBRARY_ROOT")) &&
    nzchar(Sys.getenv("LOCALAPPDATA"))) {
  Sys.setenv(RENV_PATHS_LIBRARY_ROOT = file.path(
    Sys.getenv("LOCALAPPDATA"), "renv", "library"
  ))
}

source("renv/activate.R")
