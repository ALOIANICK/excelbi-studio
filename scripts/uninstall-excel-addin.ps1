$CatalogId = "{D8A6F2E1-4C7B-4F1A-9E8D-2B5C7A1F3E90}"
$RegPath = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\$CatalogId"
$DevRegPath = "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer"
$CatalogDir = Join-Path $env:LOCALAPPDATA "ExcelBIStudio"
$ManifestFile = Join-Path $CatalogDir "Catalog\manifest.xml"

if (Test-Path $RegPath) {
    Remove-Item -Path $RegPath -Recurse -Force
    Write-Host "Registro TrustedCatalog removido do Office." -ForegroundColor Green
} else {
    Write-Host "Registro TrustedCatalog nao encontrado." -ForegroundColor Yellow
}

if (Test-Path $DevRegPath) {
    Remove-ItemProperty -Path $DevRegPath -Name $ManifestFile -ErrorAction SilentlyContinue
    Write-Host "Registro Developer sideload removido do Office." -ForegroundColor Green
}

if (Test-Path $CatalogDir) {
    Remove-Item -Path $CatalogDir -Recurse -Force
    Write-Host "Pasta de catalogo removida: $CatalogDir" -ForegroundColor Green
}
