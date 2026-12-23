import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { buildDocxBuffer, importDocxToHtml } from '../../src/main/docx-io';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';
import { rustXlsxRead, rustXlsxWrite } from '../../src/main/rust-core';
import { createWorkbookEvaluator, parseCellRef } from '../../src/renderer/modules/sheets/sheets-engine';
import { resolveChartData } from '../../src/renderer/modules/sheets/sheet-charts';
import { galleryItems, matchesSearch, type TemplateModule } from '../../src/renderer/templates/gallery';
import type { ProseMirrorNode, SheetWorkbook } from '../../src/shared/types';

vi.mock('electron', () => ({ app: { getAppPath: () => process.cwd() } }));

const NOW = new Date(2027, 2, 15);
const items = galleryItems(NOW);
const of = (module: TemplateModule) => items.filter((i) => i.module === module);

const words = (node: ProseMirrorNode): string[] => [
  ...(node.text ? [node.text] : []),
  ...(node.content ?? []).flatMap(words),
];

let dir = '';
beforeAll(async () => {
  (process as { resourcesPath?: string }).resourcesPath ??= os.tmpdir();
  dir = await fs.mkdtemp(path.join(os.tmpdir(), 'patrufoi-sabloane-'));
});
afterAll(async () => {
  await fs.rm(dir, { recursive: true, force: true });
});

describe('galeria de șabloane', () => {
  it('are numărul cerut de șabloane pe module, cu id-uri unice', () => {
    expect(of('docs').length).toBeGreaterThanOrEqual(11);
    expect(of('sheets').length).toBeGreaterThanOrEqual(12);
    expect(of('slides').length).toBeGreaterThanOrEqual(8);
    expect(new Set(items.map((i) => i.id)).size).toBe(items.length);
    expect(new Set(of('sheets').map((i) => i.category))).toEqual(new Set(['Buget', 'Tabele', 'Grafice']));
  });

  it('caută fără să țină cont de diacritice', () => {
    const found = (q: string) => items.filter((i) => matchesSearch(i, q)).map((i) => i.id);
    expect(found('sedinta')).toEqual([]);
    expect(found('lectie')).toContain('plan-de-lectie');
    expect(found('buget vacanta')).toEqual(['buget-vacanta']);
  });

  it('nume propus cu anul și luna de la creare', () => {
    const name = (id: string) => items.find((i) => i.id === id)!.build({}).fileName;
    expect(name('buget-familie')).toBe('Buget familie martie 2027.xlsx');
    expect(name('raport-stare')).toBe('Raport de stare 2027.pptx');
    expect(name('proces-verbal')).toBe('Proces-verbal 2027.docx');
  });

  it.each(of('docs').map((i) => [i.id, i] as const))('document %s: se salvează și se recitește', async (_id, item) => {
    const built = item.build({});
    if (built.kind !== 'docs') throw new Error('tip greșit');
    const texts = words(built.content);
    expect(texts.join(' ')).not.toContain('{{');
    const target = path.join(dir, `${item.id}.docx`);
    await fs.writeFile(target, await buildDocxBuffer({ doc: built.content }));
    const read = await importDocxToHtml(target);
    const plain = read.html.replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/\s+/g, '');
    for (const t of texts) expect(plain).toContain(t.replace(/\s+/g, ''));
    const tables = built.content.content!.filter((n) => n.type === 'table').length;
    expect(read.html.match(/<table/g)?.length ?? 0).toBe(tables);
  });

  it.each(of('sheets').map((i) => [i.id, i] as const))('tabel %s: formule fără erori, salvat și recitit', async (_id, item) => {
    const built = item.build({});
    if (built.kind !== 'sheets') throw new Error('tip greșit');
    const check = (workbook: SheetWorkbook) => {
      const values = createWorkbookEvaluator(workbook.sheets)(0);
      for (const value of Object.values(values)) expect(String(value)).not.toMatch(/^#/);
      return values;
    };
    const before = check(built.workbook);
    const sheet = built.workbook.sheets[0]!;
    const target = path.join(dir, `${item.id}.xlsx`);
    const written = await rustXlsxWrite(built.workbook, target);
    expect(written.brokenFormulaCount ?? 0).toBe(0);
    const read = await rustXlsxRead(target);
    const back = read.sheets[0]!;
    expect(back.name).toBe(sheet.name);
    expect(back.merges?.length ?? 0).toBe(sheet.merges?.length ?? 0);
    expect(back.charts?.length ?? 0).toBe(sheet.charts?.length ?? 0);
    const after = check(read);
    for (const [key, cell] of Object.entries(sheet.cells)) {
      expect(back.cells[key]?.raw ?? '').toBe(cell.raw);
      expect(back.cells[key]?.style?.numFmtCode).toBe(cell.style?.numFmtCode);
      if (cell.raw.startsWith('=')) expect(after[key]).toEqual(before[key]);
    }
    for (const chart of sheet.charts ?? []) {
      const data = resolveChartData(chart, built.workbook.sheets, () => before);
      expect(data.series.every((s) => s.values.length === data.categories.length && s.values.every((v) => v !== null))).toBe(true);
      expect(data.series.every((s) => !s.name.startsWith('Seria '))).toBe(true);
    }
  });

  it('tabel: totalurile bugetului de familie și ale facturilor sunt cele așteptate', () => {
    const value = (id: string, address: string) => {
      const built = items.find((i) => i.id === id)!.build({});
      if (built.kind !== 'sheets') throw new Error('tip greșit');
      const at = parseCellRef(address)!;
      return createWorkbookEvaluator(built.workbook.sheets)(0)[`${at.row},${at.col}`];
    };
    expect(value('buget-familie', 'C9')).toBe(12700);
    expect(value('buget-familie', 'C20')).toBe(10070);
    expect(value('buget-familie', 'C22')).toBe(2630);
    expect(value('facturi-tva', 'G12')).toBeCloseTo(4844.24, 2);
    expect(value('facturi-tva', 'D14')).toBeCloseTo(2211.88, 2);
  });

  it.each(of('slides').map((i) => [i.id, i] as const))('prezentare %s: 5–8 slide-uri în margini, salvată și recitită', async (_id, item) => {
    const built = item.build({});
    if (built.kind !== 'slides') throw new Error('tip greșit');
    const { deck } = built;
    expect(deck.slides.length).toBeGreaterThanOrEqual(5);
    expect(deck.slides.length).toBeLessThanOrEqual(8);
    for (const box of deck.slides.flatMap((s) => s.boxes)) {
      expect(box.x).toBeGreaterThanOrEqual(0);
      expect(box.y).toBeGreaterThanOrEqual(0);
      expect(box.x + box.w).toBeLessThanOrEqual(1280);
      expect(box.y + box.h).toBeLessThanOrEqual(720);
    }
    const target = path.join(dir, `${item.id}.pptx`);
    await exportSlidesToPptx(target, deck);
    const read = await importPptxToDeck(target);
    expect(read.deck.slides.length).toBe(deck.slides.length);
    expect(read.deck.themeId).toBe(deck.themeId);
    deck.slides.forEach((slide, i) => {
      const back = read.deck.slides[i]!.boxes;
      for (const kind of ['table', 'chart'] as const) {
        expect(back.filter((b) => b.kind === kind).length).toBe(slide.boxes.filter((b) => b.kind === kind).length);
      }
      const text = JSON.stringify(back).replace(/<[^>]+>/g, '');
      for (const box of slide.boxes) {
        if (box.kind !== 'text') continue;
        for (const part of box.html.split(/<[^>]+>/).filter(Boolean)) expect(text).toContain(part);
      }
    });
  });

  it('prezentare: tema aleasă în galerie se aplică', () => {
    const built = items.find((i) => i.id === 'prezentare-referat')!;
    const result = built.build({}, 'slate-dark');
    expect(result.kind === 'slides' && result.deck.themeId).toBe('slate-dark');
  });
});
