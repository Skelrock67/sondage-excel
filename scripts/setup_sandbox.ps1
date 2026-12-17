# Protocole sandbox one-shot : mailpit + deps + xlsx + app + test total.
$ErrorActionPreference = "Stop"
$racine = Split-Path $PSScriptRoot -Parent
docker run -d --name mailpit -p 1025:1025 -p 8025:8025 axllent/mailpit
python -m pip install --quiet fastapi uvicorn python-multipart openpyxl
python (Join-Path $racine "tools\make_xlsx.py")
$env:SONDAGE_XLSX = Join-Path $racine "sondage-test.xlsx"
$env:SONDAGE_SECRET = "testsecret"
$env:PYTHONIOENCODING = "utf-8"
Start-Process uvicorn -ArgumentList "app:app","--host","127.0.0.1","--port","3000" -WorkingDirectory $racine
Start-Sleep 5
python (Join-Path $racine "tests\test_total.py")
Write-Host "Sandbox prête : app sur http://127.0.0.1:3000, mailpit sur http://127.0.0.1:8025"
