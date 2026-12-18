# Gera dist\VHM.exe e dist\VHM-Instalador-<versão>.exe
# Requisitos: Python 3.10+, "pip install -r requirements-dev.txt" e o Inno Setup 6 (https://jrsoftware.org/isinfo.php)
$ErrorActionPreference = "Stop"
Set-Location (Split-Path $PSScriptRoot -Parent)

Write-Host "1/3 Rodando os testes..."
python -m unittest discover -s tests
if ($LASTEXITCODE -ne 0) { throw "Testes falharam; instalador não gerado." }

Write-Host "2/3 Gerando VHM.exe..."
python -m PyInstaller --noconfirm --distpath dist --workpath build VHM.spec
if ($LASTEXITCODE -ne 0) { throw "PyInstaller falhou." }

Write-Host "3/3 Gerando o instalador..."
$iscc = @("$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe", "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe", "$env:ProgramFiles\Inno Setup 6\ISCC.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $iscc) { throw "Inno Setup 6 não encontrado. Instale em https://jrsoftware.org/isinfo.php" }
& $iscc "installer\VHM.iss"
if ($LASTEXITCODE -ne 0) { throw "Inno Setup falhou." }
Write-Host "Pronto: dist\VHM-Instalador-1.0.0.exe"
