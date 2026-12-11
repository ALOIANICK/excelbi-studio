import React, { useMemo, useRef, useState } from 'react';
import {
  ChevronDown,
  ChevronUp,
  Columns3,
  FunctionSquare,
  Sparkles,
} from 'lucide-react';
import { DashboardWidget, WorkbookSheet } from '../types/dashboard';
import { evaluateExcelFormula, EXCEL_FORMULA_EXAMPLES } from '../engine/formulaEngine';
import { formatValue } from '../engine/dataProcessor';

interface Props {
  selectedWidget: DashboardWidget | null;
  integratedSheets: WorkbookSheet[];
  onUpdateWidget: (id: string, patch: Partial<DashboardWidget>) => void;
  inputRef?: React.RefObject<HTMLTextAreaElement | null>;
}

export const FormulaBar: React.FC<Props> = ({
  selectedWidget,
  integratedSheets,
  onUpdateWidget,
  inputRef,
}) => {
  const internalRef = useRef<HTMLTextAreaElement>(null);
  const editorRef = inputRef ?? internalRef;
  const [expanded, setExpanded] = useState(false);
  const [showTemplates, setShowTemplates] = useState(false);
  const [showColumns, setShowColumns] = useState(false);

  const isFormulaCapable = selectedWidget?.type === 'kpi';
  const currentSheet = useMemo(() => {
    if (!selectedWidget) return integratedSheets[0];
    return (
      integratedSheets.find((s) => s.name === selectedWidget.sheetName) ??
      integratedSheets[0]
    );
  }, [integratedSheets, selectedWidget]);

  const formulaPreview = useMemo(() => {
    if (!selectedWidget || !isFormulaCapable || !selectedWidget.useExcelFormula || !selectedWidget.excelFormula) {
      return null;
    }
    return evaluateExcelFormula(
      selectedWidget.excelFormula,
      integratedSheets,
      selectedWidget.sheetName,
    );
  }, [selectedWidget, isFormulaCapable, integratedSheets]);

  const insertSnippetAtCursor = (snippet: string) => {
    if (!selectedWidget) return;
    const el = editorRef.current;
    const current = selectedWidget.excelFormula || '';
    if (!el) {
      onUpdateWidget(selectedWidget.id, {
        useExcelFormula: true,
        excelFormula: current + snippet,
      });
      return;
    }
    const start = el.selectionStart ?? current.length;
    const end = el.selectionEnd ?? current.length;
    const next = current.slice(0, start) + snippet + current.slice(end);
    onUpdateWidget(selectedWidget.id, {
      useExcelFormula: true,
      excelFormula: next,
    });
    requestAnimationFrame(() => {
      el.focus();
      el.setSelectionRange(start + snippet.length, start + snippet.length);
    });
  };

  if (!isFormulaCapable || !selectedWidget) {
    return (
      <div className="z-30 flex h-9 shrink-0 items-center justify-between gap-3 border-b border-slate-800/90 bg-slate-900/95 px-3 text-[11px] text-slate-400">
        <div className="flex min-w-0 items-center gap-2">
          <span className="inline-flex items-center gap-1 rounded-md border border-slate-700/80 bg-slate-950 px-2 py-0.5 font-mono text-[11px] font-bold text-slate-500">
            <FunctionSquare className="h-3 w-3" />
            fx
          </span>
          <span className="truncate">
            {selectedWidget
              ? `Visual selecionado: "${selectedWidget.title}" • Arraste qualquer borda/canto para redimensionar (segure Alt para ajuste livre sem snap).`
              : 'Selecione um Card KPI para editar fórmulas estilo Excel aqui na barra superior.'}
          </span>
        </div>
        <span className="hidden shrink-0 text-[10px] text-slate-500 lg:inline">
          Linhas-guia inteligentes ativas
        </span>
      </div>
    );
  }

  const formulaEnabled = Boolean(selectedWidget.useExcelFormula);

  return (
    <div className="relative z-[80] flex shrink-0 items-start gap-2 border-b border-indigo-500/30 bg-slate-900/98 px-3 py-1.5 text-slate-100 shadow-sm">
      {/* Left: Widget badge + fx Toggle */}
      <div className="flex shrink-0 items-center gap-2 pt-0.5">
        <span
          className="hidden max-w-[150px] truncate rounded-md border border-slate-700 bg-slate-950 px-2 py-1 text-[11px] font-semibold text-slate-200 md:inline-block"
          title={selectedWidget.title}
        >
          {selectedWidget.title}
        </span>

        <button
          type="button"
          onClick={() => {
            const nextEnabled = !formulaEnabled;
            const defaultCol =
              selectedWidget.valueField ||
              currentSheet?.columns.find((c) => c.type === 'number')?.name ||
              'Receita';
            const sName = currentSheet?.name || 'Vendas';
            const safeSheet = /[^A-Za-zÀ-ÿ0-9_.]/.test(sName) ? `'${sName}'` : sName;
            onUpdateWidget(selectedWidget.id, {
              useExcelFormula: nextEnabled,
              excelFormula:
                selectedWidget.excelFormula || `=SOMA(${safeSheet}[${defaultCol}])`,
            });
          }}
          className={`flex items-center gap-1.5 rounded-lg border px-2.5 py-1 text-[11px] font-bold transition ${
            formulaEnabled
              ? 'border-indigo-500/60 bg-indigo-600/25 text-indigo-200'
              : 'border-slate-700 bg-slate-950 text-slate-400 hover:text-slate-200'
          }`}
          title="Ativar ou desativar fórmula estilo Excel neste Card"
        >
          <FunctionSquare className="h-3.5 w-3.5" />
          <span>fx</span>
          <span className="hidden sm:inline">{formulaEnabled ? 'Ativa' : 'Usar Fórmula'}</span>
        </button>
      </div>

      {/* Center: Full-width Formula Input */}
      <div className="relative flex min-w-0 flex-1 items-start gap-1.5">
        <textarea
          ref={editorRef}
          rows={expanded ? 3 : 1}
          disabled={!formulaEnabled}
          value={selectedWidget.excelFormula || ''}
          onChange={(e) =>
            onUpdateWidget(selectedWidget.id, {
              useExcelFormula: true,
              excelFormula: e.target.value,
            })
          }
          onKeyDown={(e) => {
            if (e.key === 'Enter' && !e.shiftKey && !expanded) {
              e.preventDefault();
              e.currentTarget.blur();
            }
          }}
          placeholder='Ex: =SOMASES(Vendas[Receita]; Vendas[Regiao]; "Sudeste")'
          className={`w-full resize-none rounded-lg border px-3 py-1 font-mono text-xs outline-none transition ${
            formulaEnabled
              ? 'border-slate-700 bg-slate-950 text-indigo-100 placeholder-slate-500 focus:border-indigo-500 focus:ring-1 focus:ring-indigo-500/40'
              : 'cursor-not-allowed border-slate-800 bg-slate-950/40 text-slate-500'
          }`}
        />

        <button
          type="button"
          onClick={() => setExpanded((v) => !v)}
          className="mt-0.5 rounded-lg border border-slate-700 bg-slate-950 p-1 text-slate-400 hover:border-indigo-500/50 hover:text-white"
          title={expanded ? 'Recolher barra de fórmulas' : 'Expandir barra de fórmulas'}
        >
          {expanded ? <ChevronUp className="h-3.5 w-3.5" /> : <ChevronDown className="h-3.5 w-3.5" />}
        </button>
      </div>

      {/* Right: Live Result + Quick Insert Dropdowns */}
      <div className="flex shrink-0 items-center gap-1.5 pt-0.5">
        {formulaPreview && (
          <div
            className={`hidden max-w-[180px] truncate rounded-lg border px-2.5 py-1 text-[11px] font-semibold lg:block ${
              formulaPreview.error
                ? 'border-rose-500/40 bg-rose-500/15 text-rose-300'
                : 'border-emerald-500/35 bg-emerald-500/12 text-emerald-300'
            }`}
            title={
              formulaPreview.error
                ? formulaPreview.error
                : formatValue(formulaPreview.value, selectedWidget.numberFormat)
            }
          >
            {formulaPreview.error
              ? `Erro: ${formulaPreview.error}`
              : `= ${formatValue(formulaPreview.value, selectedWidget.numberFormat)}`}
          </div>
        )}

        {/* Insert Column dropdown */}
        <div className="relative">
          <button
            type="button"
            onClick={() => {
              setShowColumns((v) => !v);
              setShowTemplates(false);
            }}
            className="flex items-center gap-1 rounded-lg border border-slate-700 bg-slate-950 px-2 py-1 text-[11px] font-medium text-slate-300 hover:border-cyan-500/60 hover:text-cyan-200"
            title="Inserir referência de coluna Aba[Coluna]"
          >
            <Columns3 className="h-3.5 w-3.5 text-cyan-400" />
            <span className="hidden xl:inline">Coluna</span>
          </button>

          {showColumns && (
            <>
              <div className="fixed inset-0 z-40" onClick={() => setShowColumns(false)} />
              <div className="absolute right-0 top-8 z-50 max-h-64 w-64 overflow-y-auto rounded-xl border border-slate-700 bg-slate-900 p-2 shadow-2xl">
                {integratedSheets.map((s) => (
                  <div key={s.id} className="mb-2 last:mb-0">
                    <div className="px-2 py-1 text-[10px] font-bold tracking-wider text-cyan-400 uppercase">
                      {s.name}
                    </div>
                    <div className="space-y-0.5">
                      {s.columns.map((c) => (
                        <button
                          key={c.name}
                          type="button"
                          onClick={() => {
                            const safeSheet = /[^A-Za-zÀ-ÿ0-9_.]/.test(s.name)
                              ? `'${s.name}'`
                              : s.name;
                            insertSnippetAtCursor(`${safeSheet}[${c.name}]`);
                            setShowColumns(false);
                          }}
                          className="flex w-full items-center justify-between rounded-lg px-2 py-1 text-left text-xs text-slate-200 hover:bg-indigo-600/25"
                        >
                          <span className="truncate font-mono text-[11px]">{c.name}</span>
                          <span className="text-[10px] text-slate-400">{c.type}</span>
                        </button>
                      ))}
                    </div>
                  </div>
                ))}
              </div>
            </>
          )}
        </div>

        {/* Templates dropdown */}
        <div className="relative">
          <button
            type="button"
            onClick={() => {
              setShowTemplates((v) => !v);
              setShowColumns(false);
            }}
            className="flex items-center gap-1 rounded-lg border border-slate-700 bg-slate-950 px-2 py-1 text-[11px] font-medium text-slate-300 hover:border-indigo-500/60 hover:text-indigo-200"
            title="Modelos prontos de fórmulas estilo Excel"
          >
            <Sparkles className="h-3.5 w-3.5 text-indigo-400" />
            <span className="hidden sm:inline">Modelos</span>
          </button>

          {showTemplates && (
            <>
              <div className="fixed inset-0 z-40" onClick={() => setShowTemplates(false)} />
              <div className="absolute right-0 top-8 z-50 w-80 rounded-xl border border-slate-700 bg-slate-900 p-2 shadow-2xl">
                <div className="mb-1 px-2 text-[10px] font-bold tracking-wider text-slate-400 uppercase">
                  Modelos de Fórmulas Excel
                </div>
                <div className="space-y-1">
                  {EXCEL_FORMULA_EXAMPLES.map((ex) => (
                    <button
                      key={ex.label}
                      type="button"
                      onClick={() => {
                        onUpdateWidget(selectedWidget.id, {
                          useExcelFormula: true,
                          excelFormula: ex.formula,
                        });
                        setShowTemplates(false);
                      }}
                      className="w-full rounded-lg border border-slate-800 bg-slate-950/70 px-2.5 py-1.5 text-left transition hover:border-indigo-500/60 hover:bg-indigo-500/15"
                    >
                      <div className="text-[11px] font-semibold text-white">{ex.label}</div>
                      <div className="truncate font-mono text-[10px] text-indigo-300">
                        {ex.formula}
                      </div>
                    </button>
                  ))}
                </div>
              </div>
            </>
          )}
        </div>
      </div>
    </div>
  );
};
