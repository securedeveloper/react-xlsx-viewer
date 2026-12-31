// The grid in real Chromium: layout, sticky panes, scrolling and focus, which jsdom does not have.
import { createElement, StrictMode } from 'react';
import { flushSync } from 'react-dom';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, describe, expect, it } from 'vitest';
import { DEFAULT_LABELS, XlsxViewer } from '../../src/index';
import '../../src/styles.css';
import { bigWorkbook } from './fixtures';

let root: Root | null = null;
let host: HTMLElement | null = null;
afterEach(() => {
  root?.unmount();
  host?.remove();
  root = null;
});

const nextFrame = (): Promise<void> => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => r())));

function mount(props: Parameters<typeof XlsxViewer>[0]): HTMLElement {
  host = document.createElement('div');
  host.style.cssText = 'width: 900px; height: 600px;';
  document.body.append(host);
  root = createRoot(host);
  flushSync(() => root!.render(createElement(StrictMode, null, createElement(XlsxViewer, { style: { height: '100%' }, locale: 'en-US', ...props }))));
  return host;
}
const activeCell = (): HTMLElement => document.querySelector<HTMLElement>('[role="gridcell"][tabindex="0"]')!;
const key = (k: string, init: KeyboardEventInit = {}): void => {
  document.activeElement!.dispatchEvent(new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, ...init }));
};

describe('grid in Chromium', () => {
  it('keeps focus on the active cell while the keyboard scrolls far away, and bounds the DOM', async () => {
    mount({ source: bigWorkbook(20_000, 30) });
    await nextFrame();
    activeCell().focus();
    for (let i = 0; i < 10; i++) {
      key('PageDown');
      await nextFrame();
    }
    expect(document.activeElement).toBe(activeCell());
    const row = Number(activeCell().dataset['r']);
    expect(row).toBeGreaterThan(150);
    key('ArrowDown', { ctrlKey: true });
    await nextFrame();
    expect(Number(activeCell().dataset['r'])).toBe(19_999);
    expect(document.activeElement).toBe(activeCell());
    // The active cell is on screen.
    const scroller = document.querySelector<HTMLElement>('.xv-scroll')!.getBoundingClientRect();
    const box = activeCell().getBoundingClientRect();
    expect(box.top).toBeGreaterThanOrEqual(scroller.top);
    expect(box.bottom).toBeLessThanOrEqual(scroller.bottom + 1);
    // Only the window is in the DOM, not 600,000 cells.
    expect(document.querySelectorAll('[role="gridcell"]').length).toBeLessThan(2000);
  });

  it('frozen rows, frozen columns and headers stay in place while scrolling', async () => {
    mount({ source: bigWorkbook(2_000, 60) });
    await nextFrame();
    const scroller = document.querySelector<HTMLElement>('.xv-scroll')!;
    const header = (): DOMRect => document.querySelector<HTMLElement>('[data-r="0"][data-c="0"]')!.getBoundingClientRect(); // A1: frozen row and column
    const frozenCol = (): DOMRect => document.querySelector<HTMLElement>('[data-r="5"][data-c="0"]')?.getBoundingClientRect() ?? new DOMRect();
    const before = { header: header().top, col: frozenCol().left };
    scroller.scrollTop = 3000;
    scroller.scrollLeft = 1500;
    scroller.dispatchEvent(new Event('scroll'));
    await nextFrame();
    expect(Math.round(header().top)).toBe(Math.round(before.header));
    const firstBodyRow = Number(document.querySelector<HTMLElement>('.xv-body [role="row"]')!.getAttribute('aria-rowindex'));
    expect(firstBodyRow).toBeGreaterThan(100);
    // Column A (frozen) is still drawn at the same x.
    const a = document.querySelector<HTMLElement>(`.xv-body [data-c="0"]`)!.getBoundingClientRect();
    expect(Math.round(a.left)).toBe(Math.round(before.col));
  });

  it('right-to-left sheets put column A on the right', async () => {
    const wb = bigWorkbook(50, 5);
    wb.sheets[0]!.view = { rightToLeft: true };
    mount({ source: wb });
    await nextFrame();
    const a = document.querySelector<HTMLElement>('[data-r="1"][data-c="0"]')!.getBoundingClientRect();
    const b = document.querySelector<HTMLElement>('[data-r="1"][data-c="1"]')!.getBoundingClientRect();
    expect(a.left).toBeGreaterThan(b.left);
  });

  it('scales fonts and sizes with zoom (11 pt is 14.67 px at 100 %)', async () => {
    mount({ source: { sheets: [{ name: 'S', rows: [['abc']] }] }, defaultZoom: 200 });
    await nextFrame();
    const text = document.querySelector<HTMLElement>('[data-r="0"][data-c="0"] .xv-text')!;
    expect(parseFloat(getComputedStyle(text).fontSize)).toBeCloseTo(29.33, 1);
    expect(document.querySelector<HTMLElement>('[data-r="0"][data-c="0"]')!.getBoundingClientRect().height).toBeCloseTo(40, 0);
  });

  it('draws 1px borders inside the cell, and diagonal borders', async () => {
    const thin = { style: 'thin' as const, color: 'FF0000' };
    mount({ source: { sheets: [{ name: 'S', rows: [[{ value: 'a', style: { border: { top: thin, left: thin, right: thin, bottom: thin } } }, { value: 'X', style: { border: { diagonal: thin, diagonalUp: true, diagonalDown: true } } }]] }] } });
    await nextFrame();
    const cell = document.querySelector<HTMLElement>('[data-r="0"][data-c="0"]')!;
    const edges = cell.querySelector<HTMLElement>('.xv-edges')!;
    const c = cell.getBoundingClientRect();
    const e = edges.getBoundingClientRect();
    // The overlay lies within the cell box, so overflow: hidden doesn't clip the edge.
    expect(e.top).toBeGreaterThanOrEqual(c.top);
    expect(e.left).toBeGreaterThanOrEqual(c.left);
    expect(getComputedStyle(edges).borderTopWidth).toBe('1px');
    expect(document.querySelectorAll('[data-r="0"][data-c="1"] .xv-diagonals line').length).toBe(2);
  });

  it('in a right-to-left sheet, long text spills to the left into empty cells', async () => {
    mount({ source: { sheets: [{ name: 'S', rows: [['A1 is on the right and this text is long', undefined, undefined]], view: { rightToLeft: true } }] } });
    await nextFrame();
    const cell = document.querySelector<HTMLElement>('[data-r="0"][data-c="0"]')!.getBoundingClientRect();
    const text = document.querySelector<HTMLElement>('[data-r="0"][data-c="0"] .xv-text')!.getBoundingClientRect();
    expect(Math.round(text.right)).toBeLessThanOrEqual(Math.round(cell.right));
    expect(text.left).toBeLessThan(cell.left);
    // The text itself hugs the cell's right edge (general alignment starts on the right in an RTL sheet).
    const range = document.createRange();
    range.selectNodeContents(document.querySelector('[data-r="0"][data-c="0"] .xv-text')!);
    expect(cell.right - range.getBoundingClientRect().right).toBeLessThan(8);
  });

  it('superscript cells are raised, fill alignment repeats, RTL reading order aligns right', async () => {
    mount({
      source: {
        sheets: [{
          name: 'S',
          rows: [
            [{ value: 'base' }, { value: 'sup', style: { font: { vertAlign: 'superscript' } } }],
            [{ value: 'ab', style: { alignment: { horizontal: 'fill' } } }],
            [{ value: 'abc', style: { alignment: { readingOrder: 'rtl' } } }],
          ],
        }],
      },
    });
    await nextFrame();
    const base = document.querySelector<HTMLElement>('[data-r="0"][data-c="0"] .xv-text')!.getBoundingClientRect();
    const sup = document.querySelector<HTMLElement>('[data-r="0"][data-c="1"] .xv-text')!;
    expect(sup.getBoundingClientRect().bottom).toBeLessThan(base.bottom - 2); // raised above the baseline of normal text
    expect(parseFloat(getComputedStyle(sup).fontSize)).toBeLessThan(14.67);
    expect(document.querySelector('[data-r="1"][data-c="0"]')!.textContent!.length).toBeGreaterThan(4);
    const rtlCell = document.querySelector<HTMLElement>('[data-r="2"][data-c="0"]')!.getBoundingClientRect();
    const rtlText = document.querySelector<HTMLElement>('[data-r="2"][data-c="0"] .xv-text')!.getBoundingClientRect();
    expect(rtlCell.right - rtlText.right).toBeLessThan(rtlText.left - rtlCell.left);
  });

  it('shows #### for a number that does not fit (measured text)', async () => {
    mount({ source: { sheets: [{ name: 'S', rows: [[{ value: 123456789012345, style: { numFmt: '#,##0' } }]], colProps: [{ width: 4 }] }] } });
    await nextFrame();
    expect(document.querySelector('[data-r="0"][data-c="0"]')!.textContent).toMatch(/^#+$/);
  });
  describe('auto-fit rows (issue #14)', () => {
    const rowH = (r: number): number => document.querySelector<HTMLElement>(`[data-r="${r}"][data-c="0"]`)!.getBoundingClientRect().height;
    const long = 'one two three four five six seven eight nine ten eleven twelve';

    it('grows rows without a stored height to wrapped, larger and rotated text; leaves the rest alone', async () => {
      mount({
        source: {
          sheets: [{
            name: 'S',
            rows: [
              ['plain'],
              [{ value: long, style: { alignment: { wrapText: true } } }],
              [{ value: 'Big', style: { font: { size: 28 } } }],
              [{ value: 'Rotated text', style: { alignment: { rotation: 90 } } }],
              [{ value: long, style: { alignment: { wrapText: true } } }],
              [{ value: 'Stacked', style: { alignment: { rotation: 'vertical' } } }],
            ],
            rowProps: [undefined, undefined, undefined, undefined, { height: 15 }],
            colProps: [{ width: 12 }],
          }],
        },
      });
      await nextFrame();
      await nextFrame();
      expect(rowH(0)).toBeCloseTo(20, 0); // default
      expect(rowH(1)).toBeGreaterThan(50); // several wrapped lines
      expect(rowH(2)).toBeGreaterThan(40); // 28 pt is 37.3 px, line height 1.2
      expect(rowH(3)).toBeGreaterThan(60); // the rotated box is as tall as the text is long
      expect(rowH(4)).toBeCloseTo(20, 0); // a stored height wins
      expect(rowH(5)).toBeGreaterThan(60); // stacked letters
      // The wrapped text fits: nothing is cut off.
      const text = document.querySelector<HTMLElement>('[data-r="1"][data-c="0"] .xv-text')!;
      expect(text.getBoundingClientRect().height).toBeLessThanOrEqual(rowH(1) + 0.5);
    });

    it('keeps the row at the top in place when rows around the viewport grow', async () => {
      // Rows 0–199 have a stored height (20 px, never auto-fitted); rows from 200 on wrap and grow when they are rendered.
      const rows = Array.from({ length: 400 }, () => [{ value: long, style: { alignment: { wrapText: true } } }]);
      const rowProps = Array.from({ length: 200 }, () => ({ height: 15 }));
      const el = mount({ source: { sheets: [{ name: 'S', rows, rowProps, colProps: [{ width: 12 }] }] } });
      await nextFrame();
      const scroller = el.querySelector<HTMLElement>('.xv-scroll')!;
      // Before the jump every row is 20 px, so this position puts row 250 at the top, 7 px into it.
      scroller.scrollTop = 250 * 20 + 7;
      for (let i = 0; i < 4; i++) await nextFrame();
      const line = scroller.getBoundingClientRect().top + 20; // just below the column headers
      const top = [...el.querySelectorAll<HTMLElement>('.xv-body [data-c="0"]')].find((c) => {
        const b = c.getBoundingClientRect();
        return b.top <= line + 0.5 && b.bottom > line + 0.5;
      })!;
      // The rows in the overscan above it grew too, yet row 250 is still at the top, 7 px into it.
      expect(Number(top.dataset['r'])).toBe(250);
      expect(rowH(250)).toBeGreaterThan(40);
      expect(line - top.getBoundingClientRect().top).toBeCloseTo(7, 0);
    });
  });
  describe('small sheets fill the viewport (issue #17)', () => {
    const filled = (el: HTMLElement): void => {
      const scroller = el.querySelector<HTMLElement>('.xv-scroll')!;
      const canvas = el.querySelector<HTMLElement>('.xv-canvas')!.getBoundingClientRect();
      expect(canvas.width).toBeGreaterThanOrEqual(scroller.clientWidth);
      expect(canvas.height).toBeGreaterThanOrEqual(scroller.clientHeight);
    };

    it('adds enough empty rows and columns to fill the viewer at a small zoom', async () => {
      const el = mount({ source: { sheets: [{ name: 'S', rows: [['a', 'b'], ['c', 'd']] }] }, defaultZoom: 25 });
      for (let i = 0; i < 3; i++) await nextFrame();
      filled(el);
    });

    it('grows when zooming out, keeping the selection and scroll position', async () => {
      const el = mount({ source: { sheets: [{ name: 'S', rows: [['a', 'b'], ['c', 'd']] }] } });
      await nextFrame();
      document.querySelector<HTMLElement>('[data-r="1"][data-c="1"]')!.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, button: 0, buttons: 1 }));
      await nextFrame();
      const zoomOut = el.querySelector<HTMLButtonElement>(`button[aria-label="${DEFAULT_LABELS.zoomOut}"]`)!;
      for (let i = 0; i < 6; i++) {
        zoomOut.click();
        await nextFrame();
      }
      for (let i = 0; i < 3; i++) await nextFrame();
      expect(el.querySelector<HTMLSelectElement>('select.xv-zoom')!.value).not.toBe('100');
      filled(el);
      expect(activeCell().dataset['r']).toBe('1');
      expect(activeCell().dataset['c']).toBe('1');
    });
  });

  it('shrink to fit draws the text smaller so it fits the cell, and does not spill (issue #15)', async () => {
    const long = 'a long sentence that shrinks to fit';
    mount({
      source: {
        sheets: [{
          name: 'S',
          rows: [
            [{ value: long, style: { alignment: { shrinkToFit: true } } }],
            [{ value: 'short', style: { alignment: { shrinkToFit: true } } }],
            [{ value: 123456789012345, style: { numFmt: '#,##0', alignment: { shrinkToFit: true } } }],
          ],
          colProps: [{ width: 10 }],
        }],
      },
    });
    await nextFrame();
    const cell = (r: number): HTMLElement => document.querySelector<HTMLElement>(`[data-r="${r}"][data-c="0"]`)!;
    const text = (r: number): HTMLElement => cell(r).querySelector<HTMLElement>('.xv-text')!;
    // Smaller than 11 pt (14.67 px), and the whole text fits inside the cell.
    expect(parseFloat(getComputedStyle(text(0)).fontSize)).toBeLessThan(14);
    expect(text(0).scrollWidth).toBeLessThanOrEqual(cell(0).clientWidth);
    expect(cell(0).classList.contains('xv-spill')).toBe(false);
    // Text that fits keeps its size.
    expect(parseFloat(getComputedStyle(text(1)).fontSize)).toBeCloseTo(14.67, 1);
    // A number shrinks instead of showing ####.
    expect(text(2).textContent).toBe('123,456,789,012,345');
    expect(parseFloat(getComputedStyle(text(2)).fontSize)).toBeLessThan(14);
  });
  it('decides #### with the file font\'s metrics when a wider fallback is drawn (issue #16)', async () => {
    // Calibri is drawn as the platform monospace (digits about 0.6 em, Calibri's are 0.507 em), as on a machine
    // without Calibri or Carlito. 4,270.50 fits a width-8 column in Calibri bold 11 (about 52 of 55 px), as in
    // the conformance corpus file 19-builders.xlsx.
    const total = { numFmt: '#,##0.00', font: { name: 'Calibri', size: 11, bold: true } };
    mount({
      fonts: { calibri: 'monospace' },
      source: {
        sheets: [{
          name: 'S',
          rows: [[{ value: 4270.5, style: total }], [{ value: 123456789, style: total }], [{ value: 42, style: total }]],
          colProps: [{ width: 8 }],
        }],
      },
    });
    await nextFrame();
    const cell = (r: number): HTMLElement => document.querySelector<HTMLElement>(`[data-r="${r}"][data-c="0"]`)!;
    const text = (r: number): HTMLElement => cell(r).querySelector<HTMLElement>('.xv-text')!;
    // Fits in Calibri: shown in full, slightly smaller so it fits the fallback, not ####.
    expect(text(0).textContent).toBe('4,270.50');
    expect(parseFloat(getComputedStyle(text(0)).fontSize)).toBeLessThan(14.6);
    expect(text(0).scrollWidth).toBeLessThanOrEqual(cell(0).clientWidth);
    // Doesn't fit even in Calibri: #### as in Excel.
    expect(text(1).textContent).toMatch(/^#+$/);
    // Fits in both: unchanged.
    expect(text(2).textContent).toBe('42.00');
    expect(parseFloat(getComputedStyle(text(2)).fontSize)).toBeCloseTo(14.67, 1);
  });

  it('keeps the drawn width when the file font\'s metrics are unknown (issue #16)', async () => {
    mount({
      fonts: { 'some font': 'monospace' },
      source: {
        sheets: [{
          name: 'S',
          rows: [[{ value: 4270.5, style: { numFmt: '#,##0.00', font: { name: 'Some Font', size: 11, bold: true } } }]],
          colProps: [{ width: 8 }],
        }],
      },
    });
    await nextFrame();
    const text = document.querySelector<HTMLElement>('[data-r="0"][data-c="0"] .xv-text')!;
    expect(text.textContent).toMatch(/^#+$/);
  });

  it('draws read-only autofilter buttons at the bottom-right of the filter range\'s header cells (issue #19)', async () => {
    // Like the conformance corpus file 19-builders.xlsx: a two-row header where A1:A2 is merged, filter on row 2.
    mount({
      source: {
        sheets: [{
          name: 'S',
          rows: [
            [{ value: 'Name' }, { value: 'Sales' }, undefined],
            [undefined, { value: 'Q1' }, { value: 'Q2' }],
            [{ value: 'Ada' }, { value: 1 }, { value: 2 }],
            [{ value: 'Total' }, { value: 1 }, { value: 2 }],
          ],
          merges: ['A1:A2', 'B1:C1'],
          autoFilter: 'A2:C3',
        }],
      },
    });
    await nextFrame();
    const buttons = [...document.querySelectorAll<HTMLButtonElement>('.xv-filter')];
    expect(buttons).toHaveLength(3);
    for (const b of buttons) {
      expect(b.disabled).toBe(true);
      expect(b.getAttribute('aria-label')).toBe(DEFAULT_LABELS.filterButton);
    }
    // Each sits in the bottom-right corner of its column's cell in row 2 (the merged A1:A2 included).
    const cellBox = (r: number, c: number): DOMRect => document.querySelector<HTMLElement>(`[data-r="${r}"][data-c="${c}"]`)!.getBoundingClientRect();
    const a = cellBox(0, 0);
    const [ba, bb, bc] = buttons.map((b) => b.getBoundingClientRect());
    expect(ba!.right).toBeCloseTo(a.right, 0);
    expect(ba!.bottom).toBeCloseTo(a.bottom, 0);
    expect(bb!.right).toBeCloseTo(cellBox(1, 1).right, 0);
    expect(bb!.bottom).toBeCloseTo(cellBox(1, 1).bottom, 0);
    expect(bc!.right).toBeCloseTo(cellBox(1, 2).right, 0);
    // Not on the totals row or the data rows.
    expect(document.querySelector('[data-r="2"] .xv-filter, [data-r="3"] .xv-filter')).toBeNull();
    // Clicking a button selects its cell, as a click anywhere else in the cell does.
    const at = { clientX: bc!.left + bc!.width / 2, clientY: bc!.top + bc!.height / 2 };
    const target = document.elementFromPoint(at.clientX, at.clientY)!;
    expect(target.closest('[data-r]')?.getAttribute('data-c')).toBe('2');
  });

  describe('merges, overflow and spill', () => {
    const scrollerEl = (): HTMLElement => document.querySelector<HTMLElement>('.xv-scroll')!;
    const scrollTo = async (pos: { top?: number; left?: number }): Promise<void> => {
      const s = scrollerEl();
      if (pos.top !== undefined) s.scrollTop = pos.top;
      if (pos.left !== undefined) s.scrollLeft = pos.left;
      s.dispatchEvent(new Event('scroll'));
      for (let i = 0; i < 3; i++) await nextFrame();
    };
    const hitCell = (x: number, y: number): HTMLElement | null => document.elementFromPoint(x, y)?.closest<HTMLElement>('[data-r]') ?? null;

    it('a merge from a frozen row across the freeze line does not cover scrolled rows (XLV-41)', async () => {
      const rows = Array.from({ length: 60 }, (_, r) => (r === 0 ? ['Title'] : r < 3 ? [undefined, `b${r + 1}`] : [`a${r + 1}`, `b${r + 1}`]));
      mount({ source: { sheets: [{ name: 'S', rows, merges: ['A1:A3'], view: { freeze: { rows: 1 } } }] } });
      await nextFrame();
      await scrollTo({ top: 20 * 20 });
      const a1 = document.querySelector<HTMLElement>('[data-r="0"][data-c="0"]')!.getBoundingClientRect();
      const line = scrollerEl().getBoundingClientRect().top + 20 + 20; // below the column headers and the frozen row
      const hit = hitCell(a1.left + a1.width / 2, line + 10)!;
      expect(hit.getAttribute('role')).toBe('gridcell');
      expect(Number(hit.dataset['r'])).toBeGreaterThanOrEqual(20);
      expect(hit.dataset['c']).toBe('0');
    });

    const cellEl = (r: number, c: number): HTMLElement => document.querySelector<HTMLElement>(`[role="gridcell"][data-r="${r}"][data-c="${c}"]`)!;
    const headerEl = (c: number): HTMLElement => document.querySelector<HTMLElement>(`[role="columnheader"][aria-colindex="${c + 2}"]`)!;
    const centre = (b: DOMRect): [number, number] => [b.left + b.width / 2, b.top + b.height / 2];
    /** The spill drawn for text left of the window ignores the pointer (a click selects the cell under it); let it be hit-tested here. */
    const hitTestSpill = (): void => {
      for (const el of document.querySelectorAll<HTMLElement>('.xv-spill-back')) el.style.pointerEvents = 'auto';
    };
    const long = 'This sentence is long enough to spill across a good number of empty neighbouring cells to its right';

    it('a merge from a frozen column across the freeze line keeps its row aligned (XLV-41)', async () => {
      const thin = { style: 'thin' as const, color: 'FF0000' };
      const title = { fill: 'FFFF00', border: { top: thin, bottom: thin, left: thin, right: thin } };
      const cols = 31; // A..AE
      const rows = [
        [{ value: 'Title', style: title }, { value: null, style: title }, { value: null, style: title }, ...Array.from({ length: cols - 3 }, (_, c) => `x${c + 3}`)],
        ...Array.from({ length: 10 }, (_, r) => Array.from({ length: cols }, (_, c) => `r${r + 2}c${c}`)),
      ];
      mount({ source: { sheets: [{ name: 'S', rows, merges: ['A1:C1'], view: { freeze: { cols: 1 } } }] } });
      await nextFrame();
      const aligned = (): number => {
        let checked = 0;
        for (const el of document.querySelectorAll<HTMLElement>('[role="gridcell"][data-r="0"]')) {
          const c = Number(el.dataset['c']);
          if (c < 3) continue;
          expect(Math.abs(el.getBoundingClientRect().left - headerEl(c).getBoundingClientRect().left)).toBeLessThanOrEqual(1);
          expect(Math.abs(el.getBoundingClientRect().left - cellEl(1, c).getBoundingClientRect().left)).toBeLessThanOrEqual(1);
          checked++;
        }
        return checked;
      };
      expect(aligned()).toBeGreaterThan(5);
      // The frozen part ends at the freeze line (the right edge of column A).
      const freezeLine = headerEl(0).getBoundingClientRect().right;
      expect(Math.abs(cellEl(0, 0).getBoundingClientRect().right - freezeLine)).toBeLessThanOrEqual(1);
      // B1:C1 show the merge's fill and its top border, and scroll.
      const b = headerEl(1).getBoundingClientRect();
      const cont = document.elementFromPoint(b.left + b.width / 2, cellEl(1, 1).getBoundingClientRect().top - 10)!.closest<HTMLElement>('.xv-cell')!;
      expect(cont.getAttribute('aria-hidden')).toBe('true');
      expect(cont.getAttribute('role')).toBeNull();
      expect(getComputedStyle(cont).backgroundColor).toBe('rgb(255, 255, 0)');
      expect(getComputedStyle(cont.querySelector('.xv-edges')!).borderTopWidth).toBe('1px');
      // No start-side edge at the freeze line, which is inside the merge; the merge's bottom border (the top edge of
      // the cells below it) runs under B1:C1 too.
      expect(getComputedStyle(cont.querySelector('.xv-edges')!).borderLeftWidth).toBe('0px');
      for (const c of [1, 2]) expect(getComputedStyle(cellEl(1, c).querySelector('.xv-edges')!).borderTopWidth).toBe('1px');
      expect(Math.abs(cellEl(1, 1).getBoundingClientRect().top - cont.getBoundingClientRect().bottom)).toBeLessThanOrEqual(1);
      const contLeft = cont.getBoundingClientRect().left;
      await scrollTo({ left: 30 });
      expect(cont.getBoundingClientRect().left).toBeCloseTo(contLeft - 30, 0);
      expect(cellEl(0, 0).getBoundingClientRect().right).toBeCloseTo(freezeLine, 0);
      // Scrolled to AE: still aligned, and AE is there.
      const width = headerEl(2).getBoundingClientRect().left - headerEl(1).getBoundingClientRect().left;
      await scrollTo({ left: 25 * width });
      expect(cellEl(0, 30)).toBeTruthy();
      expect(aligned()).toBeGreaterThan(5);
      expect(Math.abs(cellEl(0, 30).getBoundingClientRect().left - headerEl(30).getBoundingClientRect().left)).toBeLessThanOrEqual(1);
    });

    for (const rightToLeft of [false, true]) {
      it(`the active cell keeps overflow text visible${rightToLeft ? ' (right to left)' : ''} (XLV-41)`, async () => {
        mount({
          source: { sheets: [{ name: 'S', rows: [['Text that spills over B1 to D1', undefined, undefined, undefined, 'E1']], view: { rightToLeft } }] },
          defaultSelection: { ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }], active: { row: 0, col: 1 } },
        });
        host!.style.width = '400px'; // inside the test frame, so a right-to-left A1 can be hit-tested
        for (let i = 0; i < 2; i++) await nextFrame();
        const b1 = cellEl(0, 1);
        expect(b1.getAttribute('tabindex')).toBe('0');
        const text = cellEl(0, 0).querySelector<HTMLElement>('.xv-text')!.getBoundingClientRect();
        const box = b1.getBoundingClientRect();
        const hit = document.elementFromPoint(box.left + box.width / 2, text.top + text.height / 2)!;
        expect(hit.closest('.xv-text')).toBe(cellEl(0, 0).querySelector('.xv-text'));
        // The active outline is still drawn.
        const after = getComputedStyle(b1, '::after');
        expect(after.outlineStyle).toBe('solid');
        expect(after.outlineWidth).toBe('2px');
      });
    }

    it('a scrolled active cell stays under the frozen pane (XLV-41)', async () => {
      const rows = Array.from({ length: 10 }, (_, r) => Array.from({ length: 30 }, (_, c) => `r${r}c${c}`));
      mount({
        source: { sheets: [{ name: 'S', rows, view: { freeze: { cols: 1 } } }] },
        defaultSelection: { ranges: [{ start: { row: 1, col: 2 }, end: { row: 1, col: 2 } }], active: { row: 1, col: 2 } },
      });
      await nextFrame();
      const shift = headerEl(2).getBoundingClientRect().left - headerEl(0).getBoundingClientRect().left;
      await scrollTo({ left: shift }); // C now lies exactly under A
      expect(Math.abs(cellEl(1, 2).getBoundingClientRect().left - cellEl(1, 0).getBoundingClientRect().left)).toBeLessThanOrEqual(1);
      const hit = hitCell(...centre(cellEl(1, 0).getBoundingClientRect()))!;
      expect(hit).toBe(cellEl(1, 0));
    });

    it('text spills from a cell left of the rendered window (XLV-41)', async () => {
      const rows = [[long], ...Array.from({ length: 5 }, () => Array.from({ length: 30 }, (_, c) => (c > 13 ? c : undefined)))];
      // The active cell is always rendered, so it is not A1 here.
      mount({ source: { sheets: [{ name: 'S', rows }] }, defaultSelection: { ranges: [{ start: { row: 2, col: 9 }, end: { row: 2, col: 9 } }], active: { row: 2, col: 9 } } });
      await nextFrame();
      const width = headerEl(1).getBoundingClientRect().left - headerEl(0).getBoundingClientRect().left;
      // The window starts 3 columns (the overscan) left of the first visible column: with I first, it starts at F, 5 columns right of A.
      await scrollTo({ left: 8 * width + 5 });
      expect(document.querySelector('[role="gridcell"][data-r="0"][data-c="4"]')).toBeNull();
      expect(document.querySelector('[role="gridcell"][data-r="0"][data-c="5"]')).not.toBeNull();
      const first = document.querySelector<HTMLElement>('[role="gridcell"][data-r="0"][data-c="8"]')!.getBoundingClientRect();
      hitTestSpill();
      const hit = document.elementFromPoint(first.left + 10, first.top + first.height / 2)!;
      const spill = hit.closest<HTMLElement>('.xv-spill-back')!;
      expect(spill).not.toBeNull();
      expect(spill.getAttribute('aria-hidden')).toBe('true');
      expect(spill.textContent).toBe(long);
      // The glyphs themselves, not just the element's box, reach across the first visible column.
      const glyphs = document.createRange();
      glyphs.selectNodeContents(spill.querySelector('.xv-text')!);
      expect(glyphs.getBoundingClientRect().right).toBeGreaterThan(first.right);
      expect(spill.querySelector('[role], [id]')).toBeNull();
      // No second grid cell for A1.
      expect(document.querySelectorAll('[data-r="0"][data-c="0"]').length).toBe(0);
      expect(document.querySelectorAll('[id$="-0-0"]').length).toBe(0);
    });

    it('text in the last frozen column spills into the scrolling pane (XLV-41)', async () => {
      const rows = [[long], ...Array.from({ length: 5 }, () => Array.from({ length: 30 }, (_, c) => (c > 13 ? c : undefined)))];
      mount({ source: { sheets: [{ name: 'S', rows, view: { freeze: { cols: 1 } } }] } });
      await nextFrame();
      hitTestSpill();
      // At scroll 0: visible right of the freeze line, in B1.
      const at = (c: number): [number, number] => {
        const h = headerEl(c).getBoundingClientRect();
        return [h.left + 10, cellEl(1, 0).getBoundingClientRect().top - 10];
      };
      expect(document.elementFromPoint(...at(1))!.closest('.xv-spill-back')?.textContent).toBe(long);
      // Scrolled: the spill scrolls under the frozen pane; A1 stays on top, the text goes on right of the line.
      const spillLeft = document.querySelector<HTMLElement>('.xv-spill-back')!.getBoundingClientRect().left;
      await scrollTo({ left: 100 });
      hitTestSpill();
      expect(document.querySelector<HTMLElement>('.xv-spill-back')!.getBoundingClientRect().left).toBeCloseTo(spillLeft - 100, 0);
      expect(hitCell(...centre(cellEl(0, 0).getBoundingClientRect()))).toBe(cellEl(0, 0));
      expect(document.elementFromPoint(...at(3))!.closest('.xv-spill-back')?.textContent).toBe(long);
    });

    /** The sides ('t', 'b', 'l', 'r', sorted) on which a cell draws the selection outline. */
    const outlineSides = (el: HTMLElement): string =>
      el.style.boxShadow
        .split(/,\s*(?=inset)/)
        .filter((part) => part.includes('--xv-selection-line'))
        .map((part) => {
          const [x, y] = part.replace(/var\([^)]*\)/, '').replace('inset', '').trim().split(/\s+/).map(parseFloat);
          return x! > 0 ? 'l' : x! < 0 ? 'r' : y! > 0 ? 't' : 'b';
        })
        .sort()
        .join('');
    const part = (r: number, c: number): HTMLElement => document.querySelector<HTMLElement>(`.xv-cell[aria-hidden="true"][data-r="${r}"][data-c="${c}"]`)!;
    const tint = (el: HTMLElement): string => getComputedStyle(el, '::after').backgroundColor;
    const none = 'rgba(0, 0, 0, 0)';

    for (const rightToLeft of [false, true]) {
      it(`a merge cut by the freeze line is selected as one cell${rightToLeft ? ' (right to left)' : ''} (XLV-41)`, async () => {
        const [start, end] = rightToLeft ? ['r', 'l'] : ['l', 'r'];
        const rows = Array.from({ length: 6 }, (_, r) => Array.from({ length: 30 }, (_, c) => (r === 0 && c < 3 ? (c === 0 ? 'Merged A1:C1' : undefined) : `r${r}c${c}`)));
        const sheet = { name: 'S', rows, merges: ['A1:C1'], view: { freeze: { cols: 1 }, rightToLeft } };
        // The merge is the active cell: one outline around A1:C1, no tint.
        mount({ source: { sheets: [sheet] } });
        if (rightToLeft) host!.style.width = '400px';
        for (let i = 0; i < 2; i++) await nextFrame();
        const anchor = cellEl(0, 0);
        expect(anchor.getAttribute('tabindex')).toBe('0');
        expect(outlineSides(anchor)).toBe(['b', start, 't'].sort().join(''));
        expect(outlineSides(part(0, 1))).toBe(['b', end, 't'].sort().join(''));
        // The active outline on the anchor's ::after is not drawn at the freeze line: it reaches past it and is clipped.
        const after = getComputedStyle(anchor, '::after');
        expect(after.outlineStyle).toBe('solid');
        expect(after[rightToLeft ? 'left' : 'right']).toBe('-4px');
        expect(after[rightToLeft ? 'right' : 'left']).toBe('0px');
        expect(tint(part(0, 1))).toBe(none);
        expect(part(0, 1).getAttribute('role')).toBeNull();
        expect(part(0, 1).hasAttribute('tabindex')).toBe(false);
        root!.unmount();
        host!.remove();
        // A range A1:D2 with the active cell D2: both parts are tinted and carry the range's outline sides.
        mount({ source: { sheets: [sheet] }, defaultSelection: { ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 3 } }], active: { row: 1, col: 3 } } });
        if (rightToLeft) host!.style.width = '400px';
        for (let i = 0; i < 2; i++) await nextFrame();
        expect(tint(cellEl(0, 0))).not.toBe(none);
        expect(tint(part(0, 1))).toBe(tint(cellEl(0, 0)));
        expect(outlineSides(cellEl(0, 0))).toBe([start, 't'].sort().join(''));
        expect(outlineSides(part(0, 1))).toBe('t');
        expect(getComputedStyle(cellEl(0, 0), '::after')[rightToLeft ? 'left' : 'right']).toBe('0px');
      });
    }

    it('a merge cut by a frozen row is selected as one cell (XLV-41)', async () => {
      const rows = Array.from({ length: 60 }, (_, r) => (r === 0 ? ['Merged A1:A3', 'b1'] : r < 3 ? [undefined, `b${r + 1}`] : [`a${r + 1}`, `b${r + 1}`]));
      mount({ source: { sheets: [{ name: 'S', rows, merges: ['A1:A3'], view: { freeze: { rows: 1 } } }] } });
      await nextFrame();
      const anchor = cellEl(0, 0);
      expect(outlineSides(anchor)).toBe('lrt');
      expect(outlineSides(part(1, 0))).toBe('blr');
      expect(getComputedStyle(anchor, '::after').bottom).toBe('-4px');
      expect(tint(part(1, 0))).toBe(none);
      // Selecting B1 leaves the merge plain; selecting A1:B3 tints both of its parts.
      anchor.focus();
      key('ArrowRight');
      await nextFrame();
      expect(activeCell()).toBe(cellEl(0, 1));
      expect(part(1, 0).style.boxShadow).not.toContain('--xv-selection-line');
      key('ArrowLeft', { shiftKey: true });
      await nextFrame();
      expect(tint(part(1, 0))).not.toBe(none);
      expect(tint(part(1, 0))).toBe(tint(anchor));
    });

    it('a merged, frozen header with an autofilter keeps one button per header column (XLV-41)', async () => {
      const rows = [['Merged header A1:C1', undefined, undefined, 'D1'], ...Array.from({ length: 5 }, (_, r) => Array.from({ length: 30 }, (_, c) => `r${r + 2}c${c}`))];
      mount({ source: { sheets: [{ name: 'S', rows, merges: ['A1:C1'], autoFilter: 'A1:D6', view: { freeze: { rows: 1, cols: 1 } } }] } });
      await nextFrame();
      const buttons = [...document.querySelectorAll<HTMLButtonElement>('.xv-filter')].sort((a, b) => a.getBoundingClientRect().left - b.getBoundingClientRect().left);
      expect(buttons).toHaveLength(4);
      // Each at the right end of its column, where a header cell inside a merge has its button.
      buttons.forEach((b, c) => expect(b.getBoundingClientRect().right).toBeCloseTo(headerEl(c).getBoundingClientRect().right, 0));
      // Those of B1 and C1 are in the part past the freeze line: hidden from assistive technology, disabled and out of the tab order.
      const inPart = [...part(0, 1).querySelectorAll<HTMLButtonElement>('.xv-filter')];
      expect(inPart).toHaveLength(2);
      for (const b of buttons) {
        expect(b.disabled).toBe(true);
        expect(b.tabIndex).toBe(-1);
      }
    });

    it('spill crosses hidden columns (XLV-41)', async () => {
      mount({ source: { sheets: [{ name: 'S', rows: [['Text that spills across the hidden column B', undefined, undefined, undefined, undefined, undefined, 'G1']], colProps: [undefined, { hidden: true }] }] } });
      await nextFrame();
      const c1 = cellEl(0, 2).getBoundingClientRect();
      const text = cellEl(0, 0).querySelector<HTMLElement>('.xv-text')!.getBoundingClientRect();
      const hit = document.elementFromPoint(c1.left + c1.width / 2, text.top + text.height / 2)!;
      expect(hit.closest('.xv-text')).toBe(cellEl(0, 0).querySelector('.xv-text'));
    });
  });
});
