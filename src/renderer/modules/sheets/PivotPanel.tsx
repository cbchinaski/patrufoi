import React, { useMemo, useState } from 'react';
import { ArrowDown, ArrowUp, ChevronDown, ChevronRight, X } from 'lucide-react';
import type { PivotAxisField, PivotDateGroup, PivotValueField, SheetPivot, SheetWorkbook } from '@shared/types';
import { AGG_LABELS, GROUP_LABELS, buildEntry, fieldIndex, type PivotSource } from './sheet-pivot';
import { sourceOf } from './sheet-pivot-apply';
import type { WorkbookEvaluator } from './sheets-engine';
import { refText } from './usePivot';

type Zone = 'filters' | 'cols' | 'rows' | 'values';
const ZONES: { id: Zone; label: string }[] = [
  { id: 'filters', label: 'Filtre' },
  { id: 'cols', label: 'Coloane' },
  { id: 'rows', label: 'Rânduri' },
  { id: 'values', label: 'Valori' },
];
const SHOW_AS_LABELS = {
  normal: 'Valoarea',
  percentTotal: '% din totalul general',
  percentRow: '% din totalul rândului',
  percentCol: '% din totalul coloanei',
} as const;
const DRAG_TYPE = 'application/x-patrufoi-pivot';
const ITEM_LIMIT = 500;

const selectCls = 'min-w-0 px-1 py-0.5 rounded border border-line bg-surface text-ink';
const iconCls = 'p-0.5 rounded hover:bg-surface-2 text-ink-2 cursor-pointer disabled:opacity-30 disabled:cursor-default';

/** De unde vine câmpul tras: din listă (`zone` lipsă) sau dintr-o zonă. */
interface Dragged {
  field: string;
  zone?: Zone;
  index?: number;
}

function isNumeric(source: PivotSource, column: number): boolean {
  const data = source.column(column);
  return !data.isDate && data.values.some((v) => v.t === 'n') && data.values.every((v) => v.t === 'n' || v.t === 'm');
}

/** Gruparea cu care intră o coloană de date calendaristice (ca în Excel, nu fiecare zi în parte). */
function dateFields(source: PivotSource, column: number, pivot: SheetPivot): PivotAxisField[] {
  const data = source.column(column);
  const name = source.names[column];
  if (!data.isDate) return [{ field: name }];
  const used = new Set(
    [...pivot.rows, ...pivot.cols, ...pivot.filters]
      .filter((f) => fieldIndex(source, f.field) === column)
      .map((f) => f.group),
  );
  if (used.size) {
    const free = (['year', 'quarter', 'month'] as PivotDateGroup[]).find((g) => !used.has(g));
    return free ? [{ field: name, group: free }] : [];
  }
  const years = new Set(
    data.values.flatMap((v) => (v.t === 'n' ? [new Date(Math.round((v.v - 25569) * 86_400_000)).getUTCFullYear()] : [])),
  );
  return years.size > 1
    ? [
        { field: name, group: 'year' },
        { field: name, group: 'month' },
      ]
    : [{ field: name, group: 'month' }];
}

/** Pune în zona `to` un câmp luat din listă sau mutat din altă zonă. */
export function placeField(
  pivot: SheetPivot,
  source: PivotSource,
  dragged: Dragged,
  to: Zone,
  at?: number,
): SheetPivot {
  const column = fieldIndex(source, dragged.field);
  if (column < 0) return pivot;
  const next = {
    ...pivot,
    rows: [...pivot.rows],
    cols: [...pivot.cols],
    filters: [...pivot.filters],
    values: [...pivot.values],
  };
  const taken: PivotAxisField | PivotValueField | undefined =
    dragged.zone !== undefined && dragged.index !== undefined
      ? next[dragged.zone].splice(dragged.index, 1)[0]
      : undefined;
  if (to === 'values') {
    const value: PivotValueField =
      taken && 'agg' in taken ? taken : { field: dragged.field, agg: isNumeric(source, column) ? 'sum' : 'count' };
    next.values.splice(at ?? next.values.length, 0, value);
    return next;
  }
  let fields: PivotAxisField[];
  if (taken && !('agg' in taken)) fields = [taken];
  else {
    // Un câmp stă într-o singură zonă (la date, o singură dată pe fiecare grupare).
    const same = (f: PivotAxisField) => fieldIndex(source, f.field) === column;
    if (!source.column(column).isDate) {
      next.rows = next.rows.filter((f) => !same(f));
      next.cols = next.cols.filter((f) => !same(f));
      next.filters = next.filters.filter((f) => !same(f));
    }
    fields = dateFields(source, column, next);
  }
  next[to].splice(at ?? next[to].length, 0, ...fields);
  return next;
}

interface PivotPanelProps {
  workbook: SheetWorkbook;
  pivot: SheetPivot;
  evaluatorFor: (workbook: SheetWorkbook) => WorkbookEvaluator;
  onChange: (next: SheetPivot) => void;
  onRemove: () => void;
  onClose: () => void;
}

export const PivotPanel: React.FC<PivotPanelProps> = ({
  workbook,
  pivot,
  evaluatorFor,
  onChange,
  onRemove,
  onClose,
}) => {
  const source = useMemo(
    () => sourceOf(workbook, pivot, evaluatorFor(workbook)),
    [workbook, pivot, evaluatorFor],
  );
  const [expanded, setExpanded] = useState<string | null>(null);

  const drop = (e: React.DragEvent, zone: Zone, at?: number) => {
    const text = e.dataTransfer.getData(DRAG_TYPE);
    if (!text || 'error' in source) return;
    e.preventDefault();
    e.stopPropagation();
    const dragged = JSON.parse(text) as Dragged;
    const index = dragged.zone === zone && at !== undefined && dragged.index! < at ? at - 1 : at;
    onChange(placeField(pivot, source, dragged, zone, index));
  };
  const allow = (e: React.DragEvent) => {
    if (e.dataTransfer.types.includes(DRAG_TYPE)) e.preventDefault();
  };
  const drag = (e: React.DragEvent, dragged: Dragged) => {
    e.dataTransfer.setData(DRAG_TYPE, JSON.stringify(dragged));
    e.dataTransfer.effectAllowed = 'move';
  };

  const update = (zone: Zone, index: number, patch: Partial<PivotAxisField> | Partial<PivotValueField>) =>
    onChange({
      ...pivot,
      [zone]: pivot[zone].map((f, i) => (i === index ? { ...f, ...patch } : f)),
    });
  const move = (zone: Zone, index: number, by: number) => {
    const list = [...pivot[zone]] as (PivotAxisField & PivotValueField)[];
    const [item] = list.splice(index, 1);
    list.splice(index + by, 0, item);
    onChange({ ...pivot, [zone]: list });
  };
  const without = (zone: Zone, index: number) => {
    // Sortarea „după valoare” ține minte poziția câmpului din Valori.
    const fix = (fields: PivotAxisField[]) =>
      zone !== 'values'
        ? fields
        : fields.map((f) => {
            if (!f.sort || f.sort.by === 'label' || f.sort.by < index) return f;
            const { sort, ...rest } = f;
            return sort.by === index ? rest : { ...rest, sort: { ...sort, by: (sort.by as number) - 1 } };
          });
    const next = { ...pivot, rows: fix(pivot.rows), cols: fix(pivot.cols) };
    onChange({ ...next, [zone]: next[zone].filter((_, i) => i !== index) });
  };

  const items = (zone: Zone, index: number, field: PivotAxisField) => {
    if ('error' in source) return null;
    const entry = buildEntry(source, field);
    if ('error' in entry) return null;
    const present = new Set(entry.records);
    const shown = entry.items.filter((_, i) => present.has(i));
    const hidden = new Set(field.hidden ?? []);
    const set = (next: Set<string>) => update(zone, index, { hidden: next.size ? [...next] : undefined });
    return (
      <div className="flex flex-col gap-0.5">
        <div className="flex gap-2">
          <button type="button" className="underline cursor-pointer" onClick={() => set(new Set())}>
            Toate
          </button>
          <button type="button" className="underline cursor-pointer" onClick={() => set(new Set(shown.map((i) => i.key)))}>
            Niciunul
          </button>
        </div>
        <div className="max-h-40 overflow-auto rounded border border-line p-1" data-testid="pf-pivot-items">
          {shown.slice(0, ITEM_LIMIT).map((item) => (
            <label key={item.key} className="flex items-center gap-1.5">
              <input
                type="checkbox"
                checked={!hidden.has(item.key)}
                onChange={() => {
                  const next = new Set(hidden);
                  if (!next.delete(item.key)) next.add(item.key);
                  set(next);
                }}
              />
              <span className="truncate">{item.caption}</span>
            </label>
          ))}
          {shown.length > ITEM_LIMIT && <p className="text-ink-2">Primele {ITEM_LIMIT} din {shown.length}.</p>}
        </div>
      </div>
    );
  };

  const chip = (zone: Zone, field: PivotAxisField | PivotValueField, index: number) => {
    const value = zone === 'values' ? (field as PivotValueField) : null;
    const axis = zone === 'values' ? null : (field as PivotAxisField);
    const key = `${zone}:${index}`;
    const isOpen = expanded === key;
    const isDate = !('error' in source) && Boolean(source.column(Math.max(0, fieldIndex(source, field.field)))?.isDate);
    const label = value
      ? (value.name ?? `${AGG_LABELS[value.agg]} de ${value.field}`)
      : axis!.group
        ? `${GROUP_LABELS[axis!.group]} (${field.field})`
        : field.field;
    const sortValue = !axis?.sort ? '' : `${axis.sort.by}:${axis.sort.desc ? 1 : 0}`;
    return (
      <li
        key={key}
        draggable
        onDragStart={(e) => drag(e, { field: field.field, zone, index })}
        onDragOver={allow}
        onDrop={(e) => drop(e, zone, index)}
        data-testid={`pf-pivot-chip-${zone}-${index}`}
        className="rounded border border-line bg-surface"
      >
        <div className="flex items-center gap-0.5 px-1 py-0.5">
          <button
            type="button"
            aria-expanded={isOpen}
            onClick={() => setExpanded(isOpen ? null : key)}
            className="flex-1 min-w-0 flex items-center gap-1 text-left cursor-pointer"
            title="Setările câmpului"
          >
            {isOpen ? <ChevronDown className="w-3 h-3 shrink-0" /> : <ChevronRight className="w-3 h-3 shrink-0" />}
            <span className="truncate">{label}</span>
          </button>
          <button type="button" className={iconCls} title="Mai sus" aria-label={`${label}: mai sus`} disabled={index === 0} onClick={() => move(zone, index, -1)}>
            <ArrowUp className="w-3 h-3" />
          </button>
          <button type="button" className={iconCls} title="Mai jos" aria-label={`${label}: mai jos`} disabled={index === pivot[zone].length - 1} onClick={() => move(zone, index, 1)}>
            <ArrowDown className="w-3 h-3" />
          </button>
          <button type="button" className={iconCls} title="Scoate câmpul" aria-label={`${label}: scoate`} data-testid={`pf-pivot-remove-${zone}-${index}`} onClick={() => without(zone, index)}>
            <X className="w-3 h-3" />
          </button>
        </div>
        {isOpen && (
          <div className="flex flex-col gap-1.5 px-2 py-1.5 border-t border-line">
            <label className="flex items-center justify-between gap-2">
              Mută la
              <select
                data-testid="pf-pivot-move"
                className={selectCls}
                value={zone}
                onChange={(e) => {
                  setExpanded(null);
                  if (!('error' in source)) {
                    onChange(placeField(pivot, source, { field: field.field, zone, index }, e.target.value as Zone));
                  }
                }}
              >
                {ZONES.map((z) => (
                  <option key={z.id} value={z.id}>
                    {z.label}
                  </option>
                ))}
              </select>
            </label>
            {value && (
              <>
                <label className="flex items-center justify-between gap-2">
                  Calcul
                  <select data-testid="pf-pivot-agg" className={selectCls} value={value.agg} onChange={(e) => update(zone, index, { agg: e.target.value as PivotValueField['agg'], name: undefined })}>
                    {Object.entries(AGG_LABELS).map(([id, text]) => (
                      <option key={id} value={id}>
                        {text}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="flex items-center justify-between gap-2">
                  Arată
                  <select data-testid="pf-pivot-showas" className={selectCls} value={value.showAs ?? 'normal'} onChange={(e) => update(zone, index, { showAs: e.target.value as PivotValueField['showAs'] })}>
                    {Object.entries(SHOW_AS_LABELS).map(([id, text]) => (
                      <option key={id} value={id}>
                        {text}
                      </option>
                    ))}
                  </select>
                </label>
              </>
            )}
            {axis && isDate && (
              <label className="flex items-center justify-between gap-2">
                Grupare
                <select data-testid="pf-pivot-group" className={selectCls} value={axis.group ?? ''} onChange={(e) => update(zone, index, { group: (e.target.value || undefined) as PivotDateGroup | undefined, hidden: undefined })}>
                  <option value="">Fiecare dată</option>
                  {Object.entries(GROUP_LABELS).map(([id, text]) => (
                    <option key={id} value={id}>
                      {text}
                    </option>
                  ))}
                </select>
              </label>
            )}
            {axis && zone !== 'filters' && (
              <label className="flex items-center justify-between gap-2">
                Sortare
                <select
                  data-testid="pf-pivot-sort"
                  className={selectCls}
                  value={sortValue}
                  onChange={(e) => {
                    const [by, desc] = e.target.value.split(':');
                    update(zone, index, {
                      sort: by ? { by: by === 'label' ? 'label' : Number(by), desc: desc === '1' } : undefined,
                    });
                  }}
                >
                  <option value="">Etichetă, crescător</option>
                  <option value="label:1">Etichetă, descrescător</option>
                  {pivot.values.flatMap((v, i) =>
                    [0, 1].map((desc) => (
                      <option key={`${i}:${desc}`} value={`${i}:${desc}`}>
                        {`${AGG_LABELS[v.agg]} de ${v.field}, ${desc ? 'descrescător' : 'crescător'}`}
                      </option>
                    )),
                  )}
                </select>
              </label>
            )}
            {axis && items(zone, index, axis)}
          </div>
        )}
      </li>
    );
  };

  const used = new Set(
    [...pivot.rows, ...pivot.cols, ...pivot.filters, ...pivot.values].map((f) => f.field.toLocaleLowerCase('ro')),
  );

  return (
    <aside
      data-testid="pf-pivot-panel"
      data-pivot-ui
      aria-label="Câmpurile tabelului pivot"
      className="w-72 shrink-0 min-h-0 overflow-auto border-l border-line bg-surface-2 text-xs text-ink flex flex-col gap-3 p-3"
      onKeyDown={(e) => {
        if (e.key === 'Escape') onClose();
      }}
    >
      <div className="flex items-center justify-between gap-2">
        <span className="font-semibold text-sm truncate">Tabel pivot</span>
        <button type="button" className={iconCls} title="Închide panoul" data-testid="pf-pivot-close" onClick={onClose}>
          <X className="w-4 h-4" />
        </button>
      </div>
      {'error' in source ? (
        <p role="alert" className="text-red-700 dark:text-red-300">{source.error}</p>
      ) : (
        <>
          <p className="text-ink-2 truncate">
            Sursă: {refText(pivot.source.sheet, pivot.source)}
          </p>
          <div>
            <p className="font-medium mb-1">Câmpuri</p>
            <ul className="max-h-48 overflow-auto rounded border border-line bg-surface">
              {source.names.map((name, column) => (
                <li
                  key={name}
                  draggable
                  onDragStart={(e) => drag(e, { field: name })}
                  className="flex items-center gap-1.5 px-1.5 py-0.5 cursor-grab"
                >
                  <input
                    type="checkbox"
                    data-testid={`pf-pivot-field-${column}`}
                    aria-label={name}
                    checked={used.has(name.toLocaleLowerCase('ro'))}
                    onChange={(e) => {
                      if (e.target.checked) {
                        onChange(placeField(pivot, source, { field: name }, isNumeric(source, column) ? 'values' : 'rows'));
                        return;
                      }
                      const other = (f: { field: string }) => fieldIndex(source, f.field) !== column;
                      const unsorted = (f: PivotAxisField) => {
                        const { sort: _, ...rest } = f;
                        return rest;
                      };
                      const values = pivot.values.filter(other);
                      const keep = values.length === pivot.values.length ? (f: PivotAxisField) => f : unsorted;
                      onChange({
                        ...pivot,
                        rows: pivot.rows.filter(other).map(keep),
                        cols: pivot.cols.filter(other).map(keep),
                        filters: pivot.filters.filter(other),
                        values,
                      });
                    }}
                  />
                  <span className="flex-1 truncate">{name}</span>
                  <select
                    data-testid={`pf-pivot-add-${column}`}
                    aria-label={`Adaugă „${name}” la`}
                    className={`${selectCls} w-8`}
                    value=""
                    onChange={(e) => onChange(placeField(pivot, source, { field: name }, e.target.value as Zone))}
                  >
                    <option value="" disabled>
                      +
                    </option>
                    {ZONES.map((z) => (
                      <option key={z.id} value={z.id}>
                        La {z.label}
                      </option>
                    ))}
                  </select>
                </li>
              ))}
            </ul>
          </div>
          {ZONES.map((zone) => (
            <div key={zone.id} data-testid={`pf-pivot-zone-${zone.id}`} onDragOver={allow} onDrop={(e) => drop(e, zone.id)}>
              <p className="font-medium mb-1">{zone.label}</p>
              <ul className="flex flex-col gap-1 min-h-8 rounded border border-dashed border-line-strong p-1">
                {pivot[zone.id].map((f, i) => chip(zone.id, f, i))}
              </ul>
            </div>
          ))}
          <div className="flex flex-col gap-1">
            {(
              [
                ['subtotals', 'Subtotaluri'],
                ['rowGrand', 'Rândul de total general'],
                ['colGrand', 'Coloana de total general'],
              ] as const
            ).map(([id, text]) => (
              <label key={id} className="flex items-center gap-1.5">
                <input type="checkbox" data-testid={`pf-pivot-${id}`} checked={pivot[id]} onChange={(e) => onChange({ ...pivot, [id]: e.target.checked })} />
                {text}
              </label>
            ))}
          </div>
        </>
      )}
      <div className="flex gap-2">
        <button type="button" data-testid="pf-pivot-refresh" className="flex-1 px-2 py-1 rounded bg-accent text-white font-medium cursor-pointer" onClick={() => onChange(pivot)}>
          Actualizează
        </button>
        <button type="button" data-testid="pf-pivot-delete" className="px-2 py-1 rounded border border-line hover:bg-surface cursor-pointer" onClick={onRemove}>
          Șterge tabelul
        </button>
      </div>
    </aside>
  );
};
