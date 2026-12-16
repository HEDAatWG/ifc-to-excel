# Startet ifc_to_oekobilanz.py: IFC-Datei wählen -> Ökobilanz-Mappe füllen.
#
# Ausführen: Rechtsklick auf diese Datei -> "Mit PowerShell ausführen".
# ifc_to_oekobilanz.py und ifc_to_excel.py liegen im selben Ordner oder im Unterordner Scripts.
# Optional mit Argumenten: .\ifc_to_oekobilanz.ps1 modell.ifc Oekobilanz_template.xlsx

# Das Python-Skript liegt im selben Ordner oder im Unterordner Scripts
$script = Join-Path $PSScriptRoot "ifc_to_oekobilanz.py"
if (-not (Test-Path $script)) { $script = Join-Path $PSScriptRoot "Scripts\ifc_to_oekobilanz.py" }

function Stop-WithMessage($message) {
    Write-Host $message -ForegroundColor Red
    Read-Host "Enter zum Schliessen"
    exit 1
}

# 1. Python suchen. Windows hat einen Platzhalter "python", der nur den Microsoft Store
#    öffnet; deshalb zählt Python erst als gefunden, wenn "python --version" antwortet.
$python = Get-Command python -ErrorAction SilentlyContinue
if ($python) {
    & $python.Source --version 2>$null | Out-Null
}
if (-not $python -or $LASTEXITCODE -ne 0) {
    Stop-WithMessage ("Python wurde nicht gefunden. Bitte Python installieren (python.org)`n" +
                      "und dabei 'Add python.exe to PATH' ankreuzen.")
}

# 2. Prüfen, ob die Python-Pakete installiert sind
& $python.Source -c "import ifcopenshell, pandas, openpyxl, win32com" 2>$null
if ($LASTEXITCODE -ne 0) {
    Stop-WithMessage ("Es fehlen Python-Pakete. Installieren mit:`n" +
                      "  pip install ifcopenshell pandas openpyxl pywin32")
}

# 3. Skript starten (Argumente werden weitergegeben)
& $python.Source $script @args
exit $LASTEXITCODE
