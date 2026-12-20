<#
.SYNOPSIS
    Offline Bank Statement Extractor wrapper (Banque Scotia, Société Générale, Caisse d'Épargne, Wealthsimple).
.EXAMPLE
    .\extract.ps1 "C:\path\to\Scotia_Statements"
.EXAMPLE
    .\extract.ps1 "C:\path\to\SG_folder" "C:\path\to\SG_archive.zip" "C:\path\to\Wealthsimple_CSVs" -BaseCurrency CAD -Output "C:\path\to\out"
#>
param(
    [Parameter(Mandatory = $true, Position = 0, ValueFromRemainingArguments = $true)]
    [string[]]$Inputs,
    [string]$Output = "",
    [string]$BaseCurrency = "",
    [string]$FxFile = "",
    [string[]]$FxRate = @(),
    [switch]$NoOcr
)

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$PythonExe = Join-Path $ScriptDir ".venv\Scripts\python.exe"
$MainPy = Join-Path $ScriptDir "extract_statements.py"

if (-not (Test-Path $PythonExe)) {
    Write-Error "Offline virtual environment not found at $PythonExe"
    exit 1
}

$pyArgs = @($MainPy) + $Inputs
if ($Output)       { $pyArgs += @("--output", $Output) }
if ($BaseCurrency) { $pyArgs += @("--base-currency", $BaseCurrency) }
if ($FxFile)       { $pyArgs += @("--fx-file", $FxFile) }
foreach ($r in $FxRate) { $pyArgs += @("--fx-rate", $r) }
if ($NoOcr)        { $pyArgs += "--no-ocr" }

& $PythonExe @pyArgs
exit $LASTEXITCODE
