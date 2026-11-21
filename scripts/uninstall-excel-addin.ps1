$CatalogId = "{D8A6F2E1-4C7B-4F1A-9E8D-2B5C7A1F3E90}"
$RegPath = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\$CatalogId"
$CatalogDir = Join-Path $env:LOCALAPPDATA "ExcelBIStudio"

if (Test-Path $RegPath) {
    Remove-Item -Path $RegPath -Recurse -Force
    Write-Host "Registro do ExcelBI Studio removido do Office." -ForegroundColor Green
} else {
    Write-Host "Registro nao encontrado." -ForegroundColor Yellow
}

if (Test-Path $CatalogDir) {
    Remove-Item -Path $CatalogDir -Recurse -Force
    Write-Host "Pasta de catalogo removida: $CatalogDir" -ForegroundColor Green
}
