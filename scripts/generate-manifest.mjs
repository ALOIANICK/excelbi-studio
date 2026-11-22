import fs from 'node:fs';
import path from 'node:path';

const rawUrl = process.argv[2];
if (!rawUrl || !rawUrl.startsWith('https://')) {
  console.error('Uso: npm run manifest:url -- https://SEU-USUARIO.github.io/SEU-REPOSITORIO');
  process.exit(1);
}

const cleanUrl = rawUrl.replace(/\/+$/, '');
const parsed = new URL(cleanUrl);
const originOnly = parsed.origin;

const root = process.cwd();
const templatePath = path.join(root, 'manifest.xml');
const outManifestPath = path.join(root, 'manifest-empresa.xml');

let xml = fs.readFileSync(templatePath, 'utf-8');

// AppDomain deve conter apenas o domínio raiz (https://usuario.github.io)
xml = xml.replace(
  '<AppDomain>https://localhost:3000</AppDomain>',
  `<AppDomain>${originOnly}</AppDomain>`,
);

// Demais URLs recebem a URL completa do GitHub Pages (com subpasta do repositório)
xml = xml.replaceAll('https://localhost:3000', cleanUrl);

fs.writeFileSync(outManifestPath, xml, 'utf-8');

// Também gera um instalador .bat 1-clique para o notebook da empresa (sem precisar de Admin!)
const batContent = `@echo off
chcp 65001 >nul
echo === Instalador ExcelBI Studio (Modo Corporativo - Sem Admin) ===
set "CATALOG_DIR=%LOCALAPPDATA%\\ExcelBIStudio\\Catalog"
if not exist "%CATALOG_DIR%" mkdir "%CATALOG_DIR%"
copy /Y "%~dp0manifest-empresa.xml" "%CATALOG_DIR%\\manifest.xml" >nul

reg add "HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\TrustedCatalogs\\{D8A6F2E1-4C7B-4F1A-9E8D-2B5C7A1F3E90}" /v Id /t REG_SZ /d "{D8A6F2E1-4C7B-4F1A-9E8D-2B5C7A1F3E90}" /f >nul
reg add "HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\TrustedCatalogs\\{D8A6F2E1-4C7B-4F1A-9E8D-2B5C7A1F3E90}" /v Url /t REG_SZ /d "%CATALOG_DIR%" /f >nul
reg add "HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\TrustedCatalogs\\{D8A6F2E1-4C7B-4F1A-9E8D-2B5C7A1F3E90}" /v Flags /t REG_DWORD /d 1 /f >nul
reg add "HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer" /v "%CATALOG_DIR%\\manifest.xml" /t REG_SZ /d "%CATALOG_DIR%\\manifest.xml" /f >nul

echo.
echo [OK] Manifesto instalado em: %CATALOG_DIR%
echo.
echo Agora no Microsoft Excel da empresa:
echo   1. Feche e abra o Excel
echo   2. Clique em: Inserir ^> Suplementos ^> Meus Suplementos ^> Pasta Compartilhada
echo   3. Selecione "ExcelBI Studio" e clique em Adicionar
echo   4. A aba "ExcelBI Studio" aparecera no menu superior!
echo.
pause
`;

fs.writeFileSync(path.join(root, 'instalar-empresa.bat'), batContent, 'utf-8');

console.log(`✅ Gerado: ${outManifestPath}`);
console.log(`✅ Gerado: ${path.join(root, 'instalar-empresa.bat')}`);
console.log(`   URL configurada: ${cleanUrl}`);
