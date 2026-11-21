# ExcelBI Studio — Add-in Power BI para Microsoft Excel

Add-in instalável para Microsoft Excel (Office.js + React + ECharts + SheetJS) projetado para criar **dashboards executivos modernos no estilo Power BI diretamente no Excel**.

## Recursos Principais

- **Aba Própria no Menu (Ribbon) do Excel (`ExcelBI Studio`)**:
  - Botões dedicados: *Abrir Studio*, *Tela Cheia BI*, *Conectar Abas*, *Exportar Dash* e *Proteger Senha*.
- **Integração Seletiva de Abas do Excel**:
  - Escolha exatamente quais abas da pasta de trabalho entram no dashboard (ou importe arquivos `.xlsx`/`.xls`/`.csv`).
- **Visuais no Estilo Power BI**:
  - Cards KPI (com meta, barra de progresso e sparkline), Colunas, Barras Horizontais, Linhas, Área, Combinado, Pizza, Rosca, Dispersão (Scatter), Funil, Velocímetro (Gauge), Treemap, Radar, **Matriz Dinâmica (Pivot com Heatmap)**, **Tabela de Dados (pesquisável + barra de dados)**, **Filtros (Slicers)** e Caixas de Texto Dinâmicas.
  - **Cross-Filtering**: clique em qualquer barra, fatia ou linha da matriz para filtrar os demais visuais.
- **Motor de Fórmulas Estilo Excel (PT-BR e EN)**:
  - Use fórmulas reais nos Cards KPI e textos: `=SOMA(Vendas[Receita])`, `=SOMASES(...)`, `=MÉDIA(...)`, `=CONT.DISTINTOS(...)`, `=SE(...)`, `=SEERRO(...)`, `=RQUAD(...)` e referências de células (`Vendas!C2:C50`).
- **Ciência de Dados & Regressões Automáticas para Gestores**:
  - Regressão **Linear (OLS)**, **Polinomial (Grau 2 e 3)**, **Exponencial**, **Logarítmica**, **Potência** e **Seleção Automática (Melhor R² Ajustado)**.
  - Exibição automática da equação e $R^2$, **Banda de Confiança (IC 95%)**, **Previsão Futura (Forecast)**, **Média Móvel**, **Linha de Média/Mediana/Meta**, **Banda de Desvio Padrão ($\pm 1\sigma$)**, **Detecção de Outliers (IQR/Z-Score)** e **Curva Pareto 80-20**.
- **Layout Livre, Temas e Menus Navegáveis**:
  - Canvas drag-and-drop com redimensionamento e snap-to-grid (8px).
  - 6 temas profissionais (escuros e claros), plano de fundo customizável (cor sólida, gradiente 3 cores, imagem própria + blur/opacidade, texturas).
  - Múltiplas páginas com 5 estilos de menu: *Sidebar Expandida*, *Rail Compacto*, *Barra Superior*, *Pills Flutuantes* e *Oculto*.
- **Envio Inteligente (Com Bases vs. Só o Dash) + Senha AES-256-GCM**:
  - **Versão Completa (`.xlsx`)**: Dashboard + abas originais integradas (com opção `VeryHidden` para ocultar bases).
  - **Versão Só o Dash (`.xlsx`)**: Remove 100% das abas com bases originais.
  - **Dashboard Interativo Standalone (`.html` único offline)**: Qualquer gestor abre direto no navegador sem Power BI e sem instalar o add-in — com gráficos interativos, filtros, regressões e **tela de senha com criptografia real AES-256-GCM**.

---

## Como Testar Agora (Modo Preview no Navegador)

```powershell
npm install
npm run dev
```

Abra `http://localhost:3000` (ou `https://localhost:3000` se o certificado HTTPS já estiver instalado).

---

## Como Instalar como Aba Nativa no Microsoft Excel (Windows)

1. Execute o instalador automático (registra o catálogo confiável no Excel e configura o certificado HTTPS local):
   ```powershell
   npm run install:excel
   ```
2. Inicie o servidor local do Add-in:
   ```powershell
   npm run dev
   ```
3. Abra o **Microsoft Excel** → **Inserir** → **Suplementos** → **Meus Suplementos** → **Pasta Compartilhada** → selecione **ExcelBI Studio** e clique em **Adicionar**.
4. A aba **`ExcelBI Studio`** aparecerá automaticamente no menu superior do Excel!

Para desinstalar do registro do Excel:
```powershell
npm run uninstall:excel
```
