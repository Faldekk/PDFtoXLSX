param(
    [ValidateSet('tesseract', 'easyocr')][string]$Engine = 'tesseract',
    [ValidateSet('none', 'gentle', 'binary')][string]$Preprocess = 'gentle'
)
$ErrorActionPreference = 'Stop'
$pythonPath = Join-Path $PSScriptRoot '.venv/Scripts/python.exe'
if (-not (Test-Path -LiteralPath $pythonPath)) {
    throw 'Brak .venv. Wykonaj kroki instalacji z README.md (Python 3.12).'
}
& $pythonPath (Join-Path $PSScriptRoot 'pdf2xlsx.py') --engine $Engine --preprocess $Preprocess --debug
exit $LASTEXITCODE
