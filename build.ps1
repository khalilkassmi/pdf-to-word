# Fabrique dist\PDF-vers-Word.exe
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
python -m PyInstaller --noconfirm --clean PDF-vers-Word.spec
exit $LASTEXITCODE
