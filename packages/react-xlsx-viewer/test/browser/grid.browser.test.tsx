// The grid in real Chromium: layout, sticky panes, scrolling and focus, which jsdom does not have.
import { createElement, StrictMode } from 'react';
import { flushSync } from 'react-dom';
import { createRoot, type Root } from 'react-dom/client';
import { userEvent } from 'vitest/browser';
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

  it('explains the autofilter buttons with a tooltip on hover and while the header cell is focused, not otherwise (XLV-37)', async () => {
    mount({
      source: { sheets: [{ name: 'S', rows: [[{ value: 'Name' }, { value: 'Sales' }], [{ value: 'Ada' }, { value: 1 }], [{ value: 'Bo' }, { value: 2 }]], autoFilter: 'A1:B3' }] },
      defaultSelection: { ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }], active: { row: 1, col: 0 } },
    });
    await nextFrame();
    const cellAt = (r: number, c: number): HTMLElement => document.querySelector<HTMLElement>(`[data-r="${r}"][data-c="${c}"]`)!;
    const tip = (c: number): HTMLElement => cellAt(0, c).nextElementSibling!.querySelector<HTMLElement>('.xv-filter-tip')!;
    const shown = (c: number): boolean => getComputedStyle(tip(c)).display !== 'none' && tip(c).getBoundingClientRect().height > 0;
    expect(tip(0).textContent).toBe(DEFAULT_LABELS.filterButton);
    expect(document.querySelectorAll('.xv-filter-tip')).toHaveLength(2);
    // Nothing is shown while the pointer is elsewhere and the header cells aren't focused.
    await userEvent.hover(cellAt(2, 1));
    expect(shown(0)).toBe(false);
    expect(shown(1)).toBe(false);

    // Keyboard: the header cell becomes the active (focused) cell.
    activeCell().focus();
    await userEvent.keyboard('{ArrowUp}');
    await nextFrame();
    expect(document.activeElement).toBe(cellAt(0, 0));
    expect(shown(0)).toBe(true);
    expect(shown(1)).toBe(false);
    // Below its cell, not clipped by it, and on top of the data row under it.
    const box = tip(0).getBoundingClientRect();
    const head = cellAt(0, 0).getBoundingClientRect();
    expect(box.top).toBeGreaterThanOrEqual(head.bottom);
    expect(box.width).toBeGreaterThan(head.width / 2);
    const scroller = document.querySelector<HTMLElement>('.xv-scroll')!.getBoundingClientRect();
    expect(box.bottom).toBeLessThanOrEqual(scroller.bottom);
    await userEvent.keyboard('{ArrowRight}');
    await nextFrame();
    expect(shown(0)).toBe(false);
    expect(shown(1)).toBe(true);
    await userEvent.keyboard('{ArrowDown}');
    await nextFrame();
    expect(shown(0)).toBe(false);
    expect(shown(1)).toBe(false);

    // Pointer: hovering a header cell shows its tooltip; moving away hides it.
    await userEvent.hover(cellAt(0, 0));
    expect(shown(0)).toBe(true);
    expect(shown(1)).toBe(false);
    await userEvent.hover(cellAt(2, 0));
    expect(shown(0)).toBe(false);
  });

  // The tooltip takes no pointer events (hovering it must not end the cell's hover), so hit-testing, which follows
  // the painted order, looks through it unless it is made hit-testable for the check.
  const topmostAt = (tip: HTMLElement, x: number, y: number): Element | null => {
    tip.style.pointerEvents = 'auto';
    const el = document.elementFromPoint(x, y);
    tip.style.pointerEvents = '';
    return el;
  };
  const tipOf = (r: number, c: number): HTMLElement => document.querySelector<HTMLElement>(`[data-r="${r}"][data-c="${c}"] + .xv-filter-layer > .xv-filter-tip`)!;
  const cellEl = (r: number, c: number): HTMLElement => document.querySelector<HTMLElement>(`[data-r="${r}"][data-c="${c}"]`)!;
  const expectOnTop = (tip: HTMLElement): void => {
    const box = tip.getBoundingClientRect();
    expect(box.height).toBeGreaterThan(0);
    const y = box.top + box.height / 2;
    for (const x of [box.left + 4, box.left + box.width / 2, box.right - 4]) expect(topmostAt(tip, x, y)?.closest('.xv-filter-tip')).toBe(tip);
  };

  it('stacks the filter tooltip above a frozen first column (XLV-37)', async () => {
    mount({
      source: {
        sheets: [{
          name: 'S',
          rows: [[{ value: 'Name' }, { value: 'Sales' }], ...Array.from({ length: 6 }, (_, i) => [{ value: `Person ${i}` }, { value: i }])],
          autoFilter: 'A1:B7',
          view: { freeze: { rows: 0, cols: 1 } },
        }],
      },
    });
    await nextFrame();
    expect(cellEl(1, 0).style.position).toBe('sticky');
    await userEvent.hover(cellEl(0, 0));
    expectOnTop(tipOf(0, 0));
  });

  it('stacks the filter tooltip of a merged header cell above the active cell under it (XLV-37)', async () => {
    mount({
      source: {
        sheets: [{
          name: 'S',
          rows: [[{ value: 'Sales' }, undefined], [{ value: 1 }, { value: 2 }], [{ value: 3 }, { value: 4 }]],
          merges: ['A1:B1'],
          autoFilter: 'A1:B3',
        }],
      },
      defaultSelection: { ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }], active: { row: 1, col: 0 } },
    });
    await nextFrame();
    expect(cellEl(1, 0).classList.contains('xv-active')).toBe(true);
    await userEvent.hover(cellEl(0, 0));
    expectOnTop(tipOf(0, 0));
  });

  it('keeps the column letters above a focused header cell\'s tooltip while scrolling (XLV-37)', async () => {
    mount({
      source: { sheets: [{ name: 'S', rows: [['Name', 'Sales'], ...Array.from({ length: 80 }, (_, i) => [`Person ${i}`, i])], autoFilter: 'A1:B81' }] },
    });
    await nextFrame();
    await userEvent.hover(cellEl(5, 1));
    cellEl(0, 0).focus();
    await nextFrame();
    const tip = tipOf(0, 0);
    const scroller = document.querySelector<HTMLElement>('.xv-scroll')!;
    const header = document.querySelector<HTMLElement>('.xv-header-row')!.getBoundingClientRect();
    // Scroll until the tooltip's top is just inside the column-letter row.
    scroller.scrollTop = tip.getBoundingClientRect().top - header.top - 2;
    scroller.dispatchEvent(new Event('scroll'));
    await nextFrame();
    expect(document.activeElement).toBe(cellEl(0, 0));
    const box = tip.getBoundingClientRect();
    const head = document.querySelector<HTMLElement>('.xv-header-row')!.getBoundingClientRect();
    expect(box.top).toBeLessThan(head.bottom - 4);
    expect(box.bottom).toBeGreaterThan(head.bottom);
    const y = (Math.max(box.top, head.top) + head.bottom) / 2;
    expect(topmostAt(tip, box.left + 10, y)?.closest('[role="columnheader"]')).not.toBeNull();
    // Below the column letters the tooltip is still on top.
    expect(topmostAt(tip, box.left + 10, (head.bottom + box.bottom) / 2)?.closest('.xv-filter-tip')).toBe(tip);
  });

  it('keeps a wrapped header\'s text clipped to its cell while the tooltip shows (XLV-37)', async () => {
    mount({
      source: {
        sheets: [{
          name: 'S',
          rows: [['Title'], [{ value: 'a long header that wraps over many lines '.repeat(4), style: { alignment: { wrapText: true } } }], ['x'], ['y']],
          rowProps: [undefined, { height: 15 }],
          colProps: [{ width: 12 }],
          autoFilter: 'A2:A4',
        }],
      },
    });
    await nextFrame();
    await nextFrame();
    const head = cellEl(1, 0);
    const box = head.getBoundingClientRect();
    // The text is taller than its stored row height, so the cell is what clips it.
    expect(head.querySelector<HTMLElement>('.xv-text')!.getBoundingClientRect().height).toBeGreaterThan(box.height + 10);
    await userEvent.hover(head);
    expect(getComputedStyle(tipOf(1, 0)).display).toBe('block');
    expect(getComputedStyle(head).overflow).toBe('hidden');
    // Just above the header cell, inside A1, the point belongs to A1, not to the header's text.
    expect(document.elementFromPoint(box.left + box.width / 2, box.top - 3)?.closest('[data-r]')?.getAttribute('data-r')).toBe('0');
    // Just below it, the tooltip (not the header's text) is drawn.
    expect(topmostAt(tipOf(1, 0), box.left + 6, box.bottom + 8)?.closest('.xv-filter-tip')).toBe(tipOf(1, 0));
  });
});
