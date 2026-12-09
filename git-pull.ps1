# Holt die neuesten Aenderungen von GitHub (git pull) fuer das Repository
# im aktuellen Verzeichnis.
# Aufruf: Rechtsklick auf die Datei -> "Mit PowerShell ausfuehren"
#         oder in PowerShell: .\git-pull.ps1

if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
    Write-Host "Git wurde nicht gefunden. Ist Git fuer Windows installiert?" -ForegroundColor Red
    $ok = $false
} else {
    git rev-parse --is-inside-work-tree *> $null
    if ($LASTEXITCODE -ne 0) {
        Write-Host "Das aktuelle Verzeichnis ist kein Git-Repository: $(Get-Location)" -ForegroundColor Red
        $ok = $false
    } else {
        Write-Host "git pull in $(Get-Location) ..." -ForegroundColor Cyan
        git pull
        $ok = ($LASTEXITCODE -eq 0)
        if ($ok) {
            Write-Host "Fertig." -ForegroundColor Green
        } else {
            Write-Host "git pull ist fehlgeschlagen (siehe Meldung oben)." -ForegroundColor Red
        }
    }
}

# Fenster offen lassen, wenn das Skript aus dem Explorer (Rechtsklick) gestartet wurde
$parentId = (Get-CimInstance Win32_Process -Filter "ProcessId=$PID").ParentProcessId
$parent = Get-Process -Id $parentId -ErrorAction SilentlyContinue
if ($parent -and $parent.ProcessName -eq "explorer") {
    Read-Host "Enter druecken zum Schliessen"
}

if (-not $ok) { exit 1 }
