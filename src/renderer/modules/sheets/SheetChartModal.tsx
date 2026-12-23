import React, { useEffect, useMemo, useState } from 'react';
import { AreaChart, BarChart3, BarChartHorizontal, CircleDot, LineChart, PieChart, ScatterChart, X } from 'lucide-react';
import type {
  SheetChart,
  SheetChartGrouping,
  SheetChartKind,
  SheetChartLegend,
  SheetTabData,
} from '@shared/types';
import type { CellScalar } from './sheets-engine';
import {
  DEFAULT_CHART_HEIGHT_PX,
  DEFAULT_CHART_WIDTH_PX,
  buildChartSpecFromRange,
  effectiveLegend,
  effectiveShowValues,
  findDefaultChartAnchor,
  resolveChartData,
  specForKind,
} from './sheet-charts';
import { SheetChartSvg } from './SheetChartSvg';

export type { SheetChartKind };

/** Butoanele de tip: „Coloane” și „Bare” sunt același tip din Excel, cu orientări diferite. */
const CHART_TYPES = [
  { id: 'column', label: 'Coloane', kind: 'bar', barDir: undefined, Icon: BarChart3 },
  { id: 'bar', label: 'Bare', kind: 'bar', barDir: 'bar', Icon: BarChartHorizontal },
  { id: 'line', label: 'Linie', kind: 'line', barDir: undefined, Icon: LineChart },
  { id: 'area', label: 'Arie', kind: 'area', barDir: undefined, Icon: AreaChart },
  { id: 'pie', label: 'Plăcintă', kind: 'pie', barDir: undefined, Icon: PieChart },
  { id: 'doughnut', label: 'Inel', kind: 'doughnut', barDir: undefined, Icon: CircleDot },
  { id: 'scatter', label: 'Puncte XY', kind: 'scatter', barDir: undefined, Icon: ScatterChart },
] as const;

const SELECT_CLS =
  'px-2 py-1 rounded border border-line bg-surface text-xs text-ink focus:outline-none focus:border-accent';

interface SheetChartModalProps {
  open: boolean;
  onClose: () => void;
  sheets: SheetTabData[];
  activeSheetIdx: number;
  getEvaluatedMap: (sheetIdx: number) => Record<string, CellScalar>;
  range: { minRow: number; maxRow: number; minCol: number; maxCol: number };
  editingChart?: SheetChart | null;
  onSaveChart: (chart: SheetChart, isEdit: boolean) => void;
}

export const SheetChartModal: React.FC<SheetChartModalProps> = ({
  open,
  onClose,
  sheets,
  activeSheetIdx,
  getEvaluatedMap,
  range,
  editingChart,
  onSaveChart,
}) => {
  const [kind, setKind] = useState<SheetChartKind>('bar');
  const [title, setTitle] = useState<string>('');
  const [barDir, setBarDir] = useState<SheetChart['barDir']>(undefined);
  const [grouping, setGrouping] = useState<SheetChartGrouping>('clustered');
  // `undefined` = implicit: urmează tipul și datele până alege utilizatorul.
  const [legend, setLegend] = useState<SheetChartLegend | undefined>(undefined);
  const [showValues, setShowValues] = useState<boolean | undefined>(undefined);

  const sheet = sheets[activeSheetIdx];
  const activeEvalMap = useMemo(
    () => (sheet ? getEvaluatedMap(activeSheetIdx) : {}),
    [sheet, getEvaluatedMap, activeSheetIdx],
  );

  const extracted = useMemo(
    () =>
      sheet
        ? buildChartSpecFromRange(sheet, activeEvalMap, range)
        : { series: [], defaultTitle: 'Grafic' },
    [sheet, activeEvalMap, range],
  );

  const isEdit = Boolean(editingChart);

  useEffect(() => {
    if (!open) return;
    if (editingChart) {
      setKind(editingChart.kind);
      setTitle(editingChart.title);
    } else {
      setKind('bar');
      setTitle('');
    }
    setBarDir(editingChart?.barDir);
    setGrouping(editingChart?.grouping ?? 'clustered');
    // O valoare egală cu cea implicită nu e o alegere: urmează tipul nou (plăcinta: legenda la dreapta).
    const count = editingChart?.series.length ?? 0;
    const points = editingChart
      ? resolveChartData(editingChart, sheets, getEvaluatedMap).categories.length
      : 0;
    setLegend(
      editingChart && editingChart.legend !== effectiveLegend(editingChart.kind, undefined, count)
        ? editingChart.legend
        : undefined,
    );
    setShowValues(
      editingChart &&
        editingChart.showValues !== effectiveShowValues(editingChart.kind, undefined, points, count)
        ? editingChart.showValues
        : undefined,
    );
    // `sheets` se citește doar la deschidere, ca alegerile din fereastră să nu se piardă.
  }, [open, editingChart]);

  const activeSpec = useMemo(
    () =>
      editingChart
        ? {
            categoriesRef: editingChart.categoriesRef,
            series: editingChart.series,
            plotHidden: editingChart.plotHidden,
          }
        : specForKind(extracted, kind),
    [editingChart, extracted, kind],
  );

  const defaultTitle = useMemo(() => {
    if (editingChart) return editingChart.title || 'Grafic';
    // La „Puncte XY” coloana devenită X nu mai apare în titlu.
    if (activeSpec.series.length < extracted.series.length) {
      const names = resolveChartData(activeSpec, sheets, getEvaluatedMap).series.map((s) => s.name);
      return activeSpec.series.every((s) => s.nameRef) ? names.join(', ') : 'Grafic';
    }
    return extracted.defaultTitle;
  }, [editingChart, extracted, activeSpec, sheets, getEvaluatedMap]);

  const resolved = useMemo(
    () => resolveChartData(activeSpec, sheets, getEvaluatedMap),
    [activeSpec, sheets, getEvaluatedMap],
  );

  const hasData = resolved.series.some((s) => s.values.some((v) => v !== null));

  if (!open || !sheet) return null;

  // Un grafic fără titlu în fișier rămâne fără titlu dacă nu scrie nimeni unul.
  const effectiveTitle = title.trim() || (editingChart && !editingChart.title ? '' : defaultTitle);
  const chosenLegend = effectiveLegend(kind, legend, resolved.series.length);
  const chosenValues = effectiveShowValues(
    kind,
    showValues,
    resolved.categories.length,
    resolved.series.length,
  );
  const canGroup = kind === 'bar' || kind === 'area';
  const chartOptions = {
    barDir: kind === 'bar' ? barDir : undefined,
    grouping: canGroup && grouping !== 'clustered' ? grouping : undefined,
    legend: chosenLegend,
    showValues: chosenValues,
    autoTitle: effectiveTitle ? undefined : editingChart?.autoTitle,
    // Vine doar din fișier; se păstrează la editare.
    blanksAs: editingChart?.blanksAs,
  };

  const handleInsert = () => {
    if (!hasData) return;
    if (editingChart) {
      onSaveChart(
        {
          ...editingChart,
          kind,
          title: effectiveTitle,
          ...chartOptions,
        },
        true,
      );
      return;
    }
    const anchor = findDefaultChartAnchor(sheet, range);
    const newChart: SheetChart = {
      id: `chart-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      kind,
      title: effectiveTitle,
      ...chartOptions,
      anchor,
      widthPx: DEFAULT_CHART_WIDTH_PX,
      heightPx: DEFAULT_CHART_HEIGHT_PX,
      ...(activeSpec.categoriesRef ? { categoriesRef: activeSpec.categoriesRef } : {}),
      series: activeSpec.series,
    };
    onSaveChart(newChart, false);
  };

  return (
    <div
      data-testid="pf-sheet-chart-modal"
      className="fixed inset-0 z-50 bg-black/45 flex items-center justify-center p-4"
      onMouseDown={onClose}
    >
      <div
        onMouseDown={(e) => e.stopPropagation()}
        className="w-full max-w-2xl rounded-xl border border-line-strong bg-surface shadow-2xl overflow-hidden"
      >
        <div className="flex items-center justify-between px-4 py-3 border-b border-line">
          <div className="flex items-center gap-2">
            <span className="font-semibold text-sm text-ink">
              {isEdit ? 'Editează grafic' : 'Inserează grafic'}
            </span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded hover:bg-surface-2 text-ink-2 hover:text-ink cursor-pointer"
            title="Închide"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="px-4 py-3 border-b border-line bg-surface-2/60 flex flex-col gap-2">
          <div className="flex flex-wrap items-center gap-1.5">
            {CHART_TYPES.map(({ id, label, kind: typeKind, barDir: typeDir, Icon }) => {
              const active = kind === typeKind && (typeKind !== 'bar' || barDir === typeDir);
              return (
                <button
                  key={id}
                  type="button"
                  data-testid={`pf-chart-type-${id}`}
                  aria-pressed={active}
                  onClick={() => {
                    setKind(typeKind);
                    setBarDir(typeDir);
                  }}
                  className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded text-xs font-medium border cursor-pointer ${
                    active
                      ? 'bg-accent text-white border-accent'
                      : 'bg-surface border-line text-ink hover:bg-surface-2'
                  }`}
                >
                  <Icon className="w-3.5 h-3.5" />
                  <span>{label}</span>
                </button>
              );
            })}
          </div>
          <div className="flex flex-wrap items-center gap-x-3 gap-y-2 text-xs text-ink-2">
            {canGroup && (
              <label className="inline-flex items-center gap-1.5">
                <span>Grupare</span>
                <select
                  data-testid="pf-chart-grouping"
                  value={grouping}
                  onChange={(e) => setGrouping(e.target.value as SheetChartGrouping)}
                  className={SELECT_CLS}
                >
                  <option value="clustered">Alăturat</option>
                  <option value="stacked">Stivuit</option>
                  <option value="percentStacked">Stivuit 100%</option>
                </select>
              </label>
            )}
            <label className="inline-flex items-center gap-1.5">
              <span>Legendă</span>
              <select
                data-testid="pf-chart-legend-pos"
                value={chosenLegend}
                onChange={(e) => setLegend(e.target.value as SheetChartLegend)}
                className={SELECT_CLS}
              >
                <option value="right">Dreapta</option>
                <option value="bottom">Jos</option>
                <option value="top">Sus</option>
                <option value="left">Stânga</option>
                <option value="none">Fără</option>
              </select>
            </label>
            <label className="inline-flex items-center gap-1.5 cursor-pointer">
              <input
                type="checkbox"
                data-testid="pf-chart-values"
                checked={chosenValues}
                onChange={(e) => setShowValues(e.target.checked)}
              />
              <span>Arată valorile</span>
            </label>
            <input
              type="text"
              data-testid="pf-chart-title-input"
              aria-label="Titlul graficului"
              value={title}
              onChange={(e) => setTitle(e.target.value)}
              placeholder={defaultTitle}
              className="ml-auto px-2.5 py-1 rounded border border-line bg-surface text-xs text-ink w-56 focus:outline-none focus:border-accent"
            />
          </div>
        </div>

        <div className="p-4 flex flex-col items-center justify-center bg-surface">
          {!hasData ? (
            <p className="text-sm text-ink-2 py-12 text-center">
              Selectează cel puțin o celulă cu valoare numerică pentru a genera graficul.
            </p>
          ) : (
            <div className="w-full max-w-[560px] h-[330px] border border-line rounded-lg bg-white dark:bg-slate-900 p-2">
              <SheetChartSvg
                kind={kind}
                title={effectiveTitle}
                options={chartOptions}
                data={resolved}
                width={540}
                height={275}
                svgTestId="pf-sheet-chart-svg"
              />
            </div>
          )}
        </div>

        <div className="px-4 py-3 border-t border-line bg-surface-2/40 flex items-center justify-end gap-2">
          <button
            type="button"
            data-testid="pf-chart-cancel-btn"
            onClick={onClose}
            className="px-3 py-1.5 rounded text-xs font-medium border border-line-strong bg-surface text-ink hover:bg-surface-2 cursor-pointer"
          >
            Anulează
          </button>
          <button
            type="button"
            data-testid="pf-chart-insert-btn"
            disabled={!hasData}
            onClick={handleInsert}
            className="px-3.5 py-1.5 rounded text-xs font-medium bg-accent text-white hover:bg-accent/90 disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer"
          >
            {isEdit ? 'Salvează modificările' : 'Inserează în foaie'}
          </button>
        </div>
      </div>
    </div>
  );
};
