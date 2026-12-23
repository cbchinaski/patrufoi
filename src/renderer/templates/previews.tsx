/** Miniaturile galeriei, desenate din conținutul șablonului. „Foaia” e albă și în tema întunecată. */
import React from 'react';
import type { ProseMirrorNode, SheetWorkbook, SlideBox, SlideDeck, SlideItem } from '@shared/types';
import { slideHtmlForDisplay } from '@shared/slide-text';
import { SheetChartSvg } from '../modules/sheets/SheetChartSvg';
import { resolveChartData } from '../modules/sheets/sheet-charts';
import { createWorkbookEvaluator, formatCellValue } from '../modules/sheets/sheets-engine';
import { SlideShapeSvg, textBoxLookStyle, textBoxPadding, textBoxTypeStyle } from '../modules/slides/SlideBoxItem';
import { SlideObject } from '../modules/slides/SlideObjectView';
import { SLIDE_THEMES } from '../modules/slides/slides-model';

/** Conținutul la mărimea lui, micșorat într-un dreptunghi de `width` × `height`. */
const Scaled: React.FC<{
  width: number;
  height: number;
  inner: [number, number];
  scale: number;
  children: React.ReactNode;
}> = ({ width, height, inner, scale, children }) => (
  <div
    aria-hidden="true"
    className="relative overflow-hidden rounded-sm border border-slate-300 bg-white pointer-events-none select-none shrink-0"
    style={{ width, height, color: '#0f172a' }}
  >
    <div style={{ width: inner[0], height: inner[1], transform: `scale(${scale})`, transformOrigin: '0 0' }}>
      {children}
    </div>
  </div>
);

function docNode(node: ProseMirrorNode, key: number): React.ReactNode {
  const children = () => node.content?.map(docNode);
  const align = node.attrs?.textAlign as React.CSSProperties['textAlign'];
  const style = align ? { textAlign: align } : undefined;
  switch (node.type) {
    case 'text': {
      const marks = node.marks?.map((m) => m.type) ?? [];
      let out: React.ReactNode = node.text;
      if (marks.includes('bold')) out = <strong>{out}</strong>;
      if (marks.includes('italic')) out = <em>{out}</em>;
      return <React.Fragment key={key}>{out}</React.Fragment>;
    }
    case 'paragraph':
      return <p key={key} style={style}>{node.content ? children() : ' '}</p>;
    case 'heading': {
      const Tag = `h${node.attrs?.level ?? 1}` as 'h1';
      return <Tag key={key} style={style}>{children()}</Tag>;
    }
    case 'bulletList':
      return <ul key={key}>{children()}</ul>;
    case 'orderedList':
      return <ol key={key}>{children()}</ol>;
    case 'listItem':
      return <li key={key}>{children()}</li>;
    case 'horizontalRule':
      return <hr key={key} />;
    case 'table':
      return <table key={key}><tbody>{children()}</tbody></table>;
    case 'tableRow':
      return <tr key={key}>{children()}</tr>;
    case 'tableHeader':
    case 'tableCell': {
      const Tag = node.type === 'tableHeader' ? 'th' : 'td';
      return <Tag key={key} style={{ width: (node.attrs?.colwidth as number[] | undefined)?.[0] }}>{children()}</Tag>;
    }
    default:
      return null;
  }
}

/** Prima pagină A4. */
export const DocPreview: React.FC<{ content: ProseMirrorNode; width: number; height?: number }> = ({
  content,
  width,
  height = Math.round(width * 1.414),
}) => {
  const nodes = content.content ?? [];
  const end = nodes.findIndex((n) => n.type === 'pageBreak');
  return (
    <Scaled width={width} height={height} inner={[794, 1123]} scale={width / 794}>
      <div className="pf-tpl-page">{nodes.slice(0, end < 0 ? nodes.length : end).map(docNode)}</div>
    </Scaled>
  );
};

const ROW_PX = 26;
const COL_PX = 104;

export const SheetPreview: React.FC<{ workbook: SheetWorkbook; width: number; height: number }> = ({
  workbook,
  width,
  height,
}) => {
  const sheet = workbook.sheets[0]!;
  const evaluator = createWorkbookEvaluator(workbook.sheets);
  const values = evaluator(0);
  const keys = Object.keys(sheet.cells).map((k) => k.split(',').map(Number) as [number, number]);
  const rows = Math.max(...keys.map((k) => k[0])) + 1;
  const cols = Math.max(...keys.map((k) => k[1])) + 1;
  const colW = (c: number) => sheet.colWidths?.[c] ?? COL_PX;
  const rowH = (r: number) => sheet.rowHeights?.[r] ?? ROW_PX;
  const sum = (n: number, size: (i: number) => number) => Array.from({ length: n }, (_, i) => size(i)).reduce((a, b) => a + b, 0);
  const charts = sheet.charts ?? [];
  const contentW = Math.max(sum(cols, colW), ...charts.map((c) => sum(c.anchor.col, colW) + c.widthPx)) + 16;
  const contentH = Math.max(sum(rows, rowH), ...charts.map((c) => sum(c.anchor.row, rowH) + c.heightPx)) + 16;
  const scale = Math.min(width / contentW, height / contentH, 1);
  const merges = sheet.merges ?? [];

  return (
    <Scaled width={width} height={height} inner={[contentW, contentH]} scale={scale}>
      <div className="relative" style={{ margin: 8, fontFamily: 'Calibri, Segoe UI, Arial, sans-serif', fontSize: 14 }}>
        {Object.entries(sheet.cells).map(([key, cell]) => {
          const [r, c] = key.split(',').map(Number) as [number, number];
          const merge = merges.find((m) => m.startRow === r && m.startCol === c);
          const w = merge ? sum(merge.endCol - merge.startCol + 1, (i) => colW(c + i)) : colW(c);
          const style = cell.style ?? {};
          const shown = values[key] ?? cell.raw;
          const edge = (e: { color?: string } | undefined) => (e ? `1px solid ${e.color ?? '#94a3b8'}` : undefined);
          return (
            <div
              key={key}
              style={{
                position: 'absolute',
                left: sum(c, colW),
                top: sum(r, rowH),
                width: w,
                height: rowH(r),
                overflow: 'hidden',
                whiteSpace: style.wrap ? 'normal' : 'nowrap',
                display: 'flex',
                alignItems: 'center',
                justifyContent:
                  style.align === 'center' ? 'center' : style.align === 'right' || (!style.align && typeof shown === 'number') ? 'flex-end' : 'flex-start',
                padding: '0 6px',
                background: style.bg,
                color: style.color,
                fontWeight: style.bold ? 700 : 400,
                fontStyle: style.italic ? 'italic' : undefined,
                fontSize: style.fontSize ? (style.fontSize * 4) / 3 : undefined,
                borderTop: edge(style.borders?.top),
                borderRight: edge(style.borders?.right),
                borderBottom: edge(style.borders?.bottom),
                borderLeft: edge(style.borders?.left),
              }}
            >
              {formatCellValue(shown, style)}
            </div>
          );
        })}
        {charts.map((chart) => (
          <div
            key={chart.id}
            className="bg-white border border-slate-300"
            style={{ position: 'absolute', left: sum(chart.anchor.col, colW), top: sum(chart.anchor.row, rowH), width: chart.widthPx, height: chart.heightPx, padding: 6 }}
          >
            <SheetChartSvg
              kind={chart.kind}
              title={chart.title}
              options={chart}
              data={resolveChartData(chart, workbook.sheets, evaluator)}
              width={chart.widthPx - 12}
              height={chart.heightPx - 30}
              onSlide={{ text: '#475569', title: '#0f172a' }}
            />
          </div>
        ))}
      </div>
    </Scaled>
  );
};

const roleStyle = (box: SlideBox, theme: (typeof SLIDE_THEMES)['classic-blue']): React.CSSProperties => {
  if (box.kind !== 'text') return { color: theme.textColor };
  if (box.role === 'title') return { color: theme.titleColor, fontSize: 42, fontWeight: 700, lineHeight: 1.18 };
  return { color: theme.textColor, fontSize: box.role === 'subtitle' ? 26 : 24, lineHeight: box.role === 'subtitle' ? 1.35 : 1.4 };
};

export const SlidePreview: React.FC<{ deck: SlideDeck; slide: SlideItem; width: number }> = ({ deck, slide, width }) => {
  const theme = SLIDE_THEMES[deck.themeId];
  return (
    <Scaled width={width} height={Math.round((width * 9) / 16)} inner={[1280, 720]} scale={width / 1280}>
      <div className="relative" style={{ width: 1280, height: 720, background: theme.bg, fontFamily: theme.fontFamily }}>
        {slide.boxes.map((b) => (
          <div
            key={b.id}
            style={{
              position: 'absolute',
              left: b.x,
              top: b.y,
              width: b.w,
              height: b.h,
              overflow: 'hidden',
              ...roleStyle(b, theme),
              ...(b.kind === 'text' ? { ...textBoxLookStyle(b), ...textBoxTypeStyle(b), padding: textBoxPadding(b) ?? '8px 12px' } : {}),
              ...(b.kind === 'text' && (b.valign === 'middle' || b.valign === 'bottom')
                ? { display: 'flex', flexDirection: 'column', justifyContent: b.valign === 'bottom' ? 'flex-end' : 'center' }
                : {}),
            }}
          >
            {b.kind === 'text' ? (
              <div className="pf-slide-html" dangerouslySetInnerHTML={{ __html: slideHtmlForDisplay(b.html) }} />
            ) : b.kind === 'shape' ? (
              <SlideShapeSvg box={b} />
            ) : b.kind === 'image' && !b.src ? (
              <div className="w-full h-full rounded-lg border-4 border-dashed border-slate-400 bg-slate-200/70 flex items-center justify-center text-slate-500" style={{ fontSize: 30 }}>
                Fotografie
              </div>
            ) : (
              <SlideObject box={b} />
            )}
          </div>
        ))}
      </div>
    </Scaled>
  );
};
