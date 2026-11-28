$ErrorActionPreference = 'Stop'
$pythonPath = Join-Path $PSScriptRoot '.venv/Scripts/python.exe'
if (-not (Test-Path -LiteralPath $pythonPath)) {
    throw 'Brak .venv. Wykonaj kroki instalacji z README.md (Python 3.12).'
}
Push-Location -LiteralPath $PSScriptRoot
try {
    & $pythonPath -m pdf_tools.app
    $appExitCode = $LASTEXITCODE
} finally {
    Pop-Location
}
exit $appExitCode
