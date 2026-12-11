import React from 'react';
import {
  ActiveFilter,
  CrossFilter,
  DashboardTheme,
  DashboardWidget,
  WorkbookSheet,
} from '../../types/dashboard';
import { KpiCardWidget } from './KpiCardWidget';
import { EChartWidget } from './EChartWidget';
import { MatrixWidget } from './MatrixWidget';
import { TableWidget } from './TableWidget';
import { SlicerWidget } from './SlicerWidget';
import { TextWidget } from './TextWidget';

interface Props {
  widget: DashboardWidget;
  filteredSheets: WorkbookSheet[];
  rawSheets: WorkbookSheet[];
  theme: DashboardTheme;
  activeFilter?: ActiveFilter;
  crossFilter: CrossFilter | null;
  onChangeFilter: (filter: ActiveFilter | null) => void;
  onCrossFilter: (cf: CrossFilter | null) => void;
}

export const WidgetRenderer: React.FC<Props> = ({
  widget,
  filteredSheets,
  rawSheets,
  theme,
  activeFilter,
  crossFilter,
  onChangeFilter,
  onCrossFilter,
}) => {
  switch (widget.type) {
    case 'kpi':
      return (
        <KpiCardWidget
          widget={widget}
          sheets={filteredSheets}
          rawSheets={rawSheets}
          crossFilter={crossFilter}
          theme={theme}
        />
      );
    case 'matrix':
      return (
        <MatrixWidget
          widget={widget}
          sheets={filteredSheets}
          theme={theme}
          activeFilter={activeFilter}
          crossFilter={crossFilter}
          onChangeFilter={onChangeFilter}
          onCrossFilter={onCrossFilter}
        />
      );
    case 'table':
      return (
        <TableWidget
          widget={widget}
          sheets={filteredSheets}
          theme={theme}
          activeFilter={activeFilter}
          crossFilter={crossFilter}
          onChangeFilter={onChangeFilter}
          onCrossFilter={onCrossFilter}
        />
      );
    case 'slicer':
      return (
        <SlicerWidget
          widget={widget}
          rawSheets={rawSheets}
          theme={theme}
          activeFilter={activeFilter}
          onChangeFilter={onChangeFilter}
        />
      );
    case 'text':
      return <TextWidget widget={widget} sheets={filteredSheets} theme={theme} />;
    default:
      return (
        <EChartWidget
          widget={widget}
          sheets={filteredSheets}
          theme={theme}
          crossFilter={crossFilter}
          onCrossFilter={onCrossFilter}
        />
      );
  }
};
