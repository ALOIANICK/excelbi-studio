import React, { useMemo } from 'react';
import { DashboardTheme, DashboardWidget, WorkbookSheet } from '../../types/dashboard';
import { evaluateExcelFormula } from '../../engine/formulaEngine';
import { formatValue } from '../../engine/dataProcessor';

interface Props {
  widget: DashboardWidget;
  sheets: WorkbookSheet[];
  theme: DashboardTheme;
}

const SIZE_CLASSES: Record<string, string> = {
  sm: 'text-xs',
  md: 'text-sm',
  lg: 'text-base font-semibold',
  xl: 'text-xl font-bold',
  '2xl': 'text-2xl font-extrabold tracking-tight',
};

export const TextWidget: React.FC<Props> = ({ widget, sheets, theme }) => {
  const rendered = useMemo(() => {
    const raw = widget.textContent || widget.title || 'Texto Executivo';
    // Permite interpolar fórmulas Excel dentro do texto usando {=SOMA(Vendas[Receita])}
    return raw.replace(/\{(=[^}]+)\}/g, (_, formula) => {
      const res = evaluateExcelFormula(formula, sheets, widget.sheetName);
      if (res.error) return `[${res.error}]`;
      return formatValue(res.value, widget.numberFormat);
    });
  }, [widget.textContent, widget.title, widget.sheetName, widget.numberFormat, sheets]);

  return (
    <div
      className={`flex h-full w-full items-center whitespace-pre-wrap ${
        SIZE_CLASSES[widget.textSize || 'lg']
      }`}
      style={{
        color: widget.style.titleColor || theme.textColor,
        justifyContent:
          widget.textAlign === 'center'
            ? 'center'
            : widget.textAlign === 'right'
              ? 'flex-end'
              : 'flex-start',
        textAlign: widget.textAlign || 'left',
      }}
    >
      {rendered}
    </div>
  );
};
