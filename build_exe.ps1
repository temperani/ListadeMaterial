$ErrorActionPreference = "Stop"

Set-Location $PSScriptRoot
python -m pip install -r requirements.txt
python migrate_xlsm.py
python -m PyInstaller --clean --noconfirm app.spec

Write-Host "Executavel gerado em: $PSScriptRoot\dist\ListaDeMateriais.exe"
