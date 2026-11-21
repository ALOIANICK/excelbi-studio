<#
.SYNOPSIS
  Instala o add-in ExcelBI Studio no Microsoft Excel (Windows) via Trusted Catalog + HTTPS local.
#>
$ErrorActionPreference = "Stop"

$ProjectDir = Split-Path -Parent $PSScriptRoot
$CatalogId = "{D8A6F2E1-4C7B-4F1A-9E8D-2B5C7A1F3E90}"
$ManifestSource = Join-Path $ProjectDir "manifest.xml"
$CatalogDir = Join-Path $env:LOCALAPPDATA "ExcelBIStudio\Catalog"

Write-Host "=== Instalador ExcelBI Studio para Microsoft Excel ===" -ForegroundColor Cyan

if (-not (Test-Path $ManifestSource)) {
    Write-Error "manifest.xml nao encontrado em $ManifestSource"
    exit 1
}

# 1. Preparar pasta do catalogo confiavel
New-Item -ItemType Directory -Force -Path $CatalogDir | Out-Null
Copy-Item -Path $ManifestSource -Destination (Join-Path $CatalogDir "manifest.xml") -Force
Write-Host "[1/3] Manifesto copiado para: $CatalogDir" -ForegroundColor Green

# 2. Registrar Trusted Catalog no Registro do Office (Excel Desktop)
$RegPath = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\$CatalogId"
New-Item -Path $RegPath -Force | Out-Null
Set-ItemProperty -Path $RegPath -Name "Id" -Value $CatalogId -Type String
Set-ItemProperty -Path $RegPath -Name "Url" -Value $CatalogDir -Type String
Set-ItemProperty -Path $RegPath -Name "Flags" -Value 1 -Type DWord
Write-Host "[2/3] Catalogo confiavel registrado no Microsoft Excel (Office 16.0/365)." -ForegroundColor Green

# 3. Gerar certificado HTTPS confiavel para https://localhost:3000 (exigido pelo Excel)
Write-Host "[3/3] Configurando certificado HTTPS local (office-addin-dev-certs)..." -ForegroundColor Yellow
try {
    npx --yes office-addin-dev-certs install --days 365
    Write-Host "Certificado HTTPS configurado com sucesso!" -ForegroundColor Green
} catch {
    Write-Warning "Nao foi possivel instalar o certificado automaticamente via office-addin-dev-certs. Execute manualmente: npx office-addin-dev-certs install"
}

Write-Host ""
Write-Host "=== Instalacao concluida! ===" -ForegroundColor Cyan
Write-Host "Como ativar no Excel agora:" -ForegroundColor White
Write-Host "  1. Execute 'npm run dev' nesta pasta (para iniciar o servidor https://localhost:3000)." -ForegroundColor Gray
Write-Host "  2. Abra o Microsoft Excel -> Inserir -> Suplementos -> Meus Suplementos -> Pasta Compartilhada." -ForegroundColor Gray
Write-Host "  3. Selecione 'ExcelBI Studio' e clique em Adicionar." -ForegroundColor Gray
Write-Host "  4. A aba 'ExcelBI Studio' aparecera automaticamente no menu superior do Excel!" -ForegroundColor Green
