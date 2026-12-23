/**
 * Desenul obiectelor care nu sunt text sau formă (imagine, tabel, grafic), același pe planșă, în miniatură,
 * în prezentare și la tipărire.
 */
import React from 'react';
import type { SlideBox, SlideChartBox, SlideImageBox, SlideTableBox, SlideTableCell } from '@shared/types';
import { slideHtmlForDisplay, smallestExplicitFontPx } from '@shared/slide-text';
import { SheetChartSvg } from '../sheets/SheetChartSvg';
import { ArtBackground, ArtPicture } from './ShapeArt';

/** Rotirea și oglindirea casetei; `undefined` pentru casetele drepte. */
export function boxTransform(box: SlideBox): string | undefined {
  const parts = [
    box.rot ? `rotate(${box.rot}deg)` : '',
    box.kind === 'image' && box.flipH ? 'scaleX(-1)' : '',
    box.kind === 'image' && box.flipV ? 'scaleY(-1)' : '',
  ].filter(Boolean);
  return parts.length > 0 ? parts.join(' ') : undefined;
}

export const SlideImageView: React.FC<{ box: SlideImageBox; className?: string }> = ({ box, className }) => {
  if (!box.art) return <PlainImage box={box} className={className} />;
  return (
    <ArtPicture box={box}>
      {/* PowerPoint întinde imaginea pe toată forma. */}
      <PlainImage box={box} className="w-full h-full object-fill pointer-events-none select-none" />
    </ArtPicture>
  );
};

const PlainImage: React.FC<{ box: SlideImageBox; className?: string }> = ({
  box,
  className = 'w-full h-full object-contain',
}) => {
  if (!box.crop) return <img src={box.src} alt={box.alt ?? ''} draggable={false} className={className} />;
  // Partea rămasă după decupare umple caseta.
  const { l, t, r, b } = box.crop;
  const w = 1 - l - r;
  const h = 1 - t - b;
  return (
    <div className="relative w-full h-full overflow-hidden pointer-events-none select-none" data-testid="pf-slide-crop">
      <img
        src={box.src}
        alt={box.alt ?? ''}
        draggable={false}
        style={{
          position: 'absolute',
          left: `${(-l / w) * 100}%`,
          top: `${(-t / h) * 100}%`,
          width: `${100 / w}%`,
          height: `${100 / h}%`,
          maxWidth: 'none',
          objectFit: 'fill',
        }}
      />
    </div>
  );
};

/**
 * Mărimea de bază a unei celule: cea mai mică din textul ei. Altfel rândul e ținut la înălțimea fontului
 * implicit, iar tabelul iese mai înalt decât în PowerPoint. O celulă goală ia mărimea celorlalte.
 */
export function cellFontPx(box: SlideTableBox, cell: SlideTableCell): number {
  const own = smallestExplicitFontPx(cell.html);
  if (own !== undefined) return own;
  if (cell.html.replace(/<[^>]*>/g, '').trim()) return 24;
  const sizes = box.rows.flatMap((r) => r.cells.map((c) => smallestExplicitFontPx(c.html) ?? Infinity));
  const least = Math.min(...sizes);
  return Number.isFinite(least) ? least : 24;
}

function cellStyle(cell: SlideTableCell): React.CSSProperties {
  const [top, right, bottom, left] = cell.borders ?? [];
  const line = (b: typeof top) => (b ? `${b.width}px solid ${b.color}` : 'none');
  return {
    fontSize: '1px',
    backgroundColor: cell.fill,
    ...(cell.gradient && cell.gradient.was === cell.fill ? { backgroundImage: cell.gradient.css } : {}),
    color: cell.color,
    borderTop: line(top),
    borderRight: line(right),
    borderBottom: line(bottom),
    borderLeft: line(left),
    padding: cell.insets?.map((px) => `${px}px`).join(' ') ?? '5px 10px',
    verticalAlign: cell.valign ?? 'top',
    overflowWrap: 'break-word',
  };
}

export const SlideTableView: React.FC<{
  box: SlideTableBox;
  onCellDoubleClick?: (row: number, col: number) => void;
  /** Înlocuiește conținutul unei celule (editorul). */
  renderCell?: (row: number, col: number) => React.ReactNode;
}> = ({ box, onCellDoubleClick, renderCell }) => {
  const sum = (values: number[]) => values.reduce((s, v) => s + v, 0) || 1;
  const kx = box.w / sum(box.cols);
  const ky = box.h / sum(box.rows.map((r) => r.h));
  return (
    <table
      data-testid="pf-slide-table"
      style={{
        width: `${box.w}px`,
        height: `${box.h}px`,
        tableLayout: 'fixed',
        borderCollapse: 'collapse',
        // Fiecare celulă își pune mărimea; a tabelului nu trebuie să țină rândurile mai înalte.
        fontSize: '1px',
        fontWeight: 400,
        lineHeight: 1.2,
        textAlign: 'left',
      }}
    >
      <colgroup>
        {box.cols.map((col, i) => (
          <col key={i} style={{ width: `${col * kx}px` }} />
        ))}
      </colgroup>
      <tbody>
        {box.rows.map((row, r) => (
          <tr key={r} style={{ height: `${row.h * ky}px` }}>
            {row.cells.map((cell, c) =>
              cell.covered ? null : (
                <td
                  key={c}
                  colSpan={cell.colSpan}
                  rowSpan={cell.rowSpan}
                  style={cellStyle(cell)}
                  onDoubleClick={
                    onCellDoubleClick
                      ? (e) => {
                          e.stopPropagation();
                          onCellDoubleClick(r, c);
                        }
                      : undefined
                  }
                >
                  {renderCell?.(r, c) ?? (
                    <div
                      className="pf-slide-html"
                      style={{ fontSize: cellFontPx(box, cell) }}
                      dangerouslySetInnerHTML={{ __html: slideHtmlForDisplay(cell.html) }}
                    />
                  )}
                </td>
              ),
            )}
          </tr>
        ))}
      </tbody>
    </table>
  );
};

export const SlideChartView: React.FC<{ box: SlideChartBox }> = ({ box }) => {
  const { chart } = box;
  if (!chart) {
    return (
      <div
        data-testid="pf-slide-chart-missing"
        className="w-full h-full flex items-center justify-center text-center select-none"
        style={{ background: '#f1f5f9', border: '1px solid #94a3b8', color: '#475569', fontSize: 20, padding: 8 }}
      >
        Grafic care nu poate fi afișat
      </div>
    );
  }
  // Desenul din Tabel are text de circa 10 px; aici se mărește cât textul graficului din fișier.
  const scale = Math.max(1, Math.min(2.5, ((chart.textPt ?? 12) * 4) / 3 / 10.5, box.w / 240, box.h / 160));
  return (
    <div data-testid="pf-slide-chart" className="relative w-full h-full overflow-hidden pointer-events-none select-none">
      {chart.area?.paint && <ArtBackground paint={chart.area.paint} width={box.w} height={box.h} />}
      {(chart.area?.line || chart.area?.shadow) && (
        <div
          data-testid="pf-slide-chart-border"
          className="absolute inset-0"
          style={chart.area.line ? { border: `${chart.area.line.width}px solid ${chart.area.line.color}` } : undefined}
        />
      )}
      <div style={{ position: 'relative', width: box.w / scale, height: box.h / scale, transform: `scale(${scale})`, transformOrigin: '0 0' }}>
        <SheetChartSvg
          kind={chart.type}
          title={chart.title}
          options={{
            barDir: chart.barDir,
            grouping: chart.grouping,
            legend: chart.legend,
            showValues: chart.showValues,
            blanksAs: chart.blanksAs,
          }}
          data={{ categories: chart.categories, series: chart.series, xValues: chart.xValues }}
          width={box.w / scale}
          height={box.h / scale}
          onSlide={{
            text: chart.textColor,
            title: chart.titleColor,
            label: chart.labelColor,
            format: chart.format,
            valMax: chart.valMax,
            valMin: chart.valMin,
            grid: chart.gridLines !== false,
            titleBold: chart.titleBold,
            gapWidth: chart.gapWidth,
            overlap: chart.overlap,
            ...(chart.legendPt ? { legendSize: (chart.legendPt * 4) / 3 / scale } : {}),
            ...(chart.titlePt ? { titleSize: (chart.titlePt * 4) / 3 / scale } : {}),
            ...(chart.axisPt ? { axisSize: (chart.axisPt * 4) / 3 / scale } : {}),
            ...(chart.labelPt ? { labelSize: (chart.labelPt * 4) / 3 / scale } : {}),
            majorUnit: chart.majorUnit,
            catAxisLine: chart.catAxisLine,
            valAxisLine: chart.valAxisLine,
            gridColor: chart.gridColor,
            legendY: chart.legendY,
            shapes: chart.series.map((s) => s.shape),
          }}
        />
      </div>
    </div>
  );
};

export const SlideObject: React.FC<{ box: SlideBox }> = ({ box }) => {
  if (box.kind === 'image') return <SlideImageView box={box} />;
  if (box.kind === 'table') return <SlideTableView box={box} />;
  if (box.kind === 'chart') return <SlideChartView box={box} />;
  return null;
};
