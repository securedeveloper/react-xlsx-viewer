import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { createRef, StrictMode, version as reactVersion } from 'react';
import { version as reactDomVersion } from 'react-dom';
import { toUint8Array, type CellInput, type Workbook } from 'javascript-excel';
import pkg from '../package.json';
import { DEFAULT_FONT_MAP, DEFAULT_LABELS, XlsxViewer, useWorkbook, version, type XlsxViewerHandle } from '../src/index';
import { numberMetrics } from '../src/fonts';
import { fileFontWidth } from '../src/measure';
import { patternCss } from '../src/grid';

const book = (): Workbook<CellInput> => ({
  sheets: [
    {
      name: 'Sales',
      rows: [
        [{ value: 'Region' }, { value: 'Q1' }, { value: 'Q2' }],
        [{ value: 'North' }, { value: 1250.5, style: { numFmt: '#,##0.00' } }, { value: 980 }],
        [{ value: 'South' }, { value: 700 }, { formula: 'SUM(B2:B3)', value: 1950.5 }],
        [{ value: 'Link', hyperlink: 'javascript:alert(1)' }, { value: 'Site', hyperlink: 'https://example.com/x' }, { formula: 'NOW()' }],
      ],
      view: { freeze: { rows: 1 } },
    },
    { name: 'Costs', rows: [[{ value: 'c' }]] },
    { name: 'Secret', rows: [[1]], state: 'hidden' },
  ],
});

const cell = (r: number, c: number): HTMLElement => document.querySelector<HTMLElement>(`[data-r="${r}"][data-c="${c}"]`)!;
const active = (): HTMLElement => document.querySelector<HTMLElement>('[role="gridcell"][tabindex="0"]')!;

describe('react-xlsx-viewer', () => {
  it('exports the package version', () => {
    expect(version).toBe(pkg.version);
  });

  it('the entry starts with the "use client" directive', () => {
    const entry = join(dirname(fileURLToPath(import.meta.url)), '../src/index.ts');
    expect(readFileSync(entry, 'utf8').split('\n', 1)[0]).toBe("'use client';");
  });

  // Guards the CI matrix: fails if the job did not really install the React major it claims.
  it.runIf(process.env['REACT_MAJOR'])('runs against the expected React major', () => {
    expect(reactVersion.split('.')[0]).toBe(process.env['REACT_MAJOR']);
    expect(reactDomVersion).toBe(reactVersion);
  });
});

describe('<XlsxViewer> grid', () => {
  it('renders an ARIA grid with true row/column indices, headers and values', () => {
    render(
      <StrictMode>
        <XlsxViewer source={book()} locale="en-US" />
      </StrictMode>,
    );
    const grid = screen.getByRole('grid', { name: 'Sheet: Sales' });
    expect(grid.getAttribute('aria-readonly')).toBe('true');
    expect(Number(grid.getAttribute('aria-rowcount'))).toBeGreaterThan(4);
    expect(within(grid).getAllByRole('columnheader').map((h) => h.textContent).slice(1, 4)).toEqual(['A', 'B', 'C']);
    expect(cell(1, 1).textContent).toBe('1,250.50'); // the format hook is /format's formatCell
    expect(cell(1, 1).getAttribute('aria-colindex')).toBe('3');
    expect(cell(1, 1).closest('[role="row"]')!.getAttribute('aria-rowindex')).toBe('3');
    expect(active()).toBe(cell(0, 0));
  });

  it('moves with the keyboard (arrows, Ctrl+arrow, Shift extends, Escape collapses)', () => {
    render(<XlsxViewer source={book()} locale="en-US" />);
    act(() => cell(0, 0).focus());
    fireEvent.keyDown(active(), { key: 'ArrowRight' });
    expect(active()).toBe(cell(0, 1));
    expect(screen.getByLabelText('Cell address')).toHaveProperty('value', 'B1');
    fireEvent.keyDown(active(), { key: 'ArrowDown', ctrlKey: true });
    expect(active()).toBe(cell(3, 1));
    fireEvent.keyDown(active(), { key: 'ArrowUp', shiftKey: true });
    expect(cell(2, 1).getAttribute('aria-selected')).toBe('true');
    expect(cell(3, 1).getAttribute('aria-selected')).toBe('true');
    expect(document.querySelector(".xv-status-text")!.textContent).toBe("2 cells · Sum 700 · Average 700");
    fireEvent.keyDown(active(), { key: 'Escape' });
    expect(cell(2, 1).getAttribute('aria-selected')).toBe('false');
    fireEvent.keyDown(active(), { key: 'End', ctrlKey: true });
    expect(active()).toBe(cell(3, 2));
  });

  it('Home and Ctrl+Home stop after the frozen panes; Left and Right follow the screen in an RTL sheet (docs/ux.md §3.1)', () => {
    const rows = Array.from({ length: 6 }, (_, r) => Array.from({ length: 6 }, (_, c) => ({ value: r * 10 + c })));
    const { unmount } = render(<XlsxViewer source={{ sheets: [{ name: 'S', rows, view: { freeze: { rows: 2, cols: 1 } } }] }} locale="en-US" />);
    act(() => cell(0, 0).focus());
    fireEvent.keyDown(active(), { key: 'ArrowDown' });
    fireEvent.keyDown(active(), { key: 'ArrowDown' });
    fireEvent.keyDown(active(), { key: 'ArrowDown' });
    fireEvent.keyDown(active(), { key: 'ArrowRight' });
    fireEvent.keyDown(active(), { key: 'ArrowRight' });
    expect(active()).toBe(cell(3, 2));
    fireEvent.keyDown(active(), { key: 'Home' });
    expect(active()).toBe(cell(3, 1));
    fireEvent.keyDown(active(), { key: 'Home', ctrlKey: true });
    expect(active()).toBe(cell(2, 1));
    unmount();
    render(<XlsxViewer source={{ sheets: [{ name: 'S', rows, view: { rightToLeft: true } }] }} locale="en-US" />);
    act(() => cell(0, 0).focus());
    // Column A is on the right: Left goes to B, C; Right comes back.
    fireEvent.keyDown(active(), { key: 'ArrowLeft' });
    fireEvent.keyDown(active(), { key: 'ArrowLeft' });
    expect(active()).toBe(cell(0, 2));
    fireEvent.keyDown(active(), { key: 'ArrowRight' });
    expect(active()).toBe(cell(0, 1));
  });

  it('shows formula text and the cached result in the formula bar', () => {
    render(<XlsxViewer source={book()} locale="en-US" defaultSelection={{ ranges: [{ start: { row: 2, col: 2 }, end: { row: 2, col: 2 } }], active: { row: 2, col: 2 } }} />);
    expect(screen.getByLabelText('Formula')).toHaveProperty('value', '=SUM(B2:B3)');
    expect(screen.getByText('Result: 1950.5')).toBeTruthy();
  });

  it('marks formulas without a cached value and describes them to screen readers', () => {
    render(<XlsxViewer source={book()} locale="en-US" defaultSelection={{ ranges: [{ start: { row: 3, col: 2 }, end: { row: 3, col: 2 } }], active: { row: 3, col: 2 } }} />);
    expect(screen.getByText('Result: not calculated')).toBeTruthy();
    const desc = document.getElementById(active().getAttribute('aria-describedby')!)!;
    expect(desc.textContent).toContain('Formula: =NOW()');
  });

  it('labels the corner header, gives link cells a hover text, and draws the frozen divider', () => {
    render(<XlsxViewer source={book()} />);
    expect(screen.getByRole('columnheader', { name: 'Select all cells' })).toBeTruthy();
    expect(cell(3, 1).getAttribute('title')).toBe('https://example.com/x');
    expect(cell(3, 1).className).toContain('xv-link');
    // Row 1 is frozen: its cells carry the divider below them.
    expect(cell(0, 1).style.boxShadow).toContain('var(--xv-frozen-line)');
    expect(cell(1, 1).style.boxShadow).not.toContain('var(--xv-frozen-line)');
  });

  it('link chip: shows the real target, blocks disallowed schemes', () => {
    const { rerender } = render(<XlsxViewer source={book()} defaultSelection={{ ranges: [{ start: { row: 3, col: 1 }, end: { row: 3, col: 1 } }], active: { row: 3, col: 1 } }} />);
    expect(screen.getByText('example.com').tagName).toBe('STRONG');
    expect(screen.getByRole('link', { name: 'Open' }).getAttribute('rel')).toBe('noopener noreferrer');
    rerender(<XlsxViewer source={book()} selection={{ ranges: [{ start: { row: 3, col: 0 }, end: { row: 3, col: 0 } }], active: { row: 3, col: 0 } }} />);
    expect(document.querySelector('.xv-link-chip')!.textContent).toBe(DEFAULT_LABELS.linkBlocked);
    // The cell's description says the same, so screen readers don't hear it as a link they can open.
    expect(cell(3, 0).getAttribute('aria-describedby')).toBeTruthy();
    expect(document.getElementById(cell(3, 0).getAttribute('aria-describedby')!)!.textContent).toBe(DEFAULT_LABELS.linkBlocked);
    expect(screen.queryByRole('link', { name: 'Open' })).toBeNull();
  });

  it('sheet tabs: visible sheets only, arrow keys move focus, Enter activates; Ctrl+PageDown switches', () => {
    const onSheetChange = vi.fn();
    render(<XlsxViewer source={book()} onSheetChange={onSheetChange} />);
    const tabs = within(screen.getByRole('tablist', { name: 'Sheets' })).getAllByRole('tab');
    expect(tabs.map((t) => t.textContent)).toEqual(['Sales', 'Costs']);
    fireEvent.keyDown(tabs[0]!, { key: 'ArrowRight' });
    expect(document.activeElement).toBe(tabs[1]);
    fireEvent.keyDown(tabs[1]!, { key: 'Enter' });
    expect(onSheetChange).toHaveBeenLastCalledWith(1);
    expect(screen.getByRole('grid', { name: 'Sheet: Costs' })).toBeTruthy();
    fireEvent.keyDown(active(), { key: 'PageUp', ctrlKey: true });
    expect(screen.getByRole('grid', { name: 'Sheet: Sales' })).toBeTruthy();
  });

  it('shows hidden sheets on request', () => {
    render(<XlsxViewer source={book()} showHiddenSheets />);
    expect(within(screen.getByRole('tablist')).getAllByRole('tab').map((t) => t.textContent)).toEqual(['Sales', 'Costs', 'Secret (hidden)']);
  });

  it('copies TSV and HTML through the copy event', () => {
    render(<XlsxViewer source={book()} locale="en-US" />);
    fireEvent.keyDown(active(), { key: 'ArrowRight', shiftKey: true });
    const data = new Map<string, string>();
    const event = new Event('copy', { bubbles: true, cancelable: true }) as ClipboardEvent;
    Object.defineProperty(event, 'clipboardData', { value: { setData: (t: string, v: string) => data.set(t, v) } });
    act(() => {
      active().dispatchEvent(event);
    });
    expect(data.get('text/plain')).toBe('Region\tQ1');
    expect(data.get('text/html')).toMatch(/^<table><tr><td[^>]*>Region<\/td><td[^>]*>Q1<\/td><\/tr><\/table>$/);
    expect(event.defaultPrevented).toBe(true);
  });

  it('zoom controls scale the geometry', () => {
    render(<XlsxViewer source={book()} />);
    const before = parseFloat(cell(0, 1).style.width);
    fireEvent.click(screen.getByRole('button', { name: 'Zoom in' }));
    expect(parseFloat(cell(0, 1).style.width)).toBeCloseTo(before * 1.1, 5);
    expect(screen.getByLabelText('Zoom')).toHaveProperty('value', '110');
  });

  it('the imperative handle scrolls, selects and returns the workbook', () => {
    const ref = createRef<XlsxViewerHandle>();
    const wb = book();
    render(<XlsxViewer ref={ref} source={wb} />);
    act(() => ref.current!.scrollTo("'Costs'!A1"));
    expect(screen.getByRole('grid', { name: 'Sheet: Costs' })).toBeTruthy();
    expect(ref.current!.getWorkbook()).toBe(wb);
  });
});

describe('links', () => {
  const at = (row: number, col: number) => ({ ranges: [{ start: { row, col }, end: { row, col } }], active: { row, col } });
  const addressBox = (): string => (screen.getByLabelText('Cell address') as HTMLInputElement).value;
  const status = (): string => document.querySelector('[role="status"]')!.textContent ?? '';
  const tab = (name: string): HTMLElement => within(screen.getByRole('tablist')).getByRole('tab', { name });
  const twoSheets = (): Workbook<CellInput> => ({
    sheets: [
      { name: 'One', rows: [[{ value: 'go', hyperlink: { location: "'Two'!C5" } }, 'b'], ['x', 'y']] },
      { name: 'Two', rows: [['two']] },
    ],
  });

  it('XLV-40: an internal link to another sheet selects its target there', () => {
    for (const how of ['Alt+Enter', 'chip'] as const) {
      const onSelectionChange = vi.fn();
      const { unmount } = render(<XlsxViewer source={twoSheets()} onSelectionChange={onSelectionChange} />);
      expect(addressBox()).toBe('A1');
      if (how === 'Alt+Enter') fireEvent.keyDown(active(), { key: 'Enter', altKey: true });
      else fireEvent.click(screen.getByRole('button', { name: DEFAULT_LABELS.linkGoTo('Two, C5') }));
      expect(screen.getByRole('grid', { name: 'Sheet: Two' })).toBeTruthy();
      expect(addressBox()).toBe('C5');
      expect(active()).toBe(cell(4, 2));
      expect(onSelectionChange).toHaveBeenLastCalledWith(at(4, 2));
      fireEvent.click(tab('One'));
      expect(screen.getByRole('grid', { name: 'Sheet: One' })).toBeTruthy();
      expect(addressBox()).toBe('A1');
      expect(active()).toBe(cell(0, 0));
      unmount();
    }
  });

  it('XLV-40: with a controlled sheet the app does not change, a followed link leaves no target behind', () => {
    const wb = twoSheets();
    const onHyperlink = vi.fn();
    const onSheetChange = vi.fn();
    const { rerender } = render(<XlsxViewer source={wb} sheet={0} onSheetChange={onSheetChange} onHyperlink={onHyperlink} />);
    fireEvent.keyDown(active(), { key: 'Enter', altKey: true });
    expect(onHyperlink.mock.calls).toEqual([[{ kind: 'internal', sheet: 1, ref: 'C5' }]]);
    expect(onSheetChange.mock.calls).toEqual([[1]]);
    expect(screen.getByRole('grid', { name: 'Sheet: One' })).toBeTruthy();
    expect(addressBox()).toBe('A1');
    // Later the app shows Two for its own reasons: Two's own selection, not the link's target.
    rerender(<XlsxViewer source={wb} sheet={1} onSheetChange={onSheetChange} onHyperlink={onHyperlink} />);
    expect(screen.getByRole('grid', { name: 'Sheet: Two' })).toBeTruthy();
    expect(addressBox()).toBe('A1');
    expect(active()).toBe(cell(0, 0));
  });

  it('XLV-40: scrollTo another sheet selects its target there', () => {
    const ref = createRef<XlsxViewerHandle>();
    const { unmount } = render(<XlsxViewer ref={ref} source={twoSheets()} />);
    fireEvent.keyDown(active(), { key: 'ArrowDown' });
    expect(addressBox()).toBe('A2');
    act(() => ref.current!.scrollTo("'Two'!D7"));
    expect(screen.getByRole('grid', { name: 'Sheet: Two' })).toBeTruthy();
    expect(addressBox()).toBe('D7');
    expect(active()).toBe(cell(6, 3));
    fireEvent.click(tab('One'));
    expect(addressBox()).toBe('A2');
    unmount();

    // { select: false }: Two keeps its own selection, One its own.
    render(<XlsxViewer ref={ref} source={twoSheets()} />);
    fireEvent.click(tab('Two'));
    fireEvent.keyDown(active(), { key: 'ArrowRight' });
    expect(addressBox()).toBe('B1');
    fireEvent.click(tab('One'));
    fireEvent.keyDown(active(), { key: 'ArrowDown' });
    expect(addressBox()).toBe('A2');
    act(() => ref.current!.scrollTo("'Two'!D7", { select: false }));
    expect(screen.getByRole('grid', { name: 'Sheet: Two' })).toBeTruthy();
    expect(addressBox()).toBe('B1');
    fireEvent.click(tab('One'));
    expect(addressBox()).toBe('A2');
  });

  it('XLV-40: a link to a sheet that is not shown is blocked and never names it', () => {
    const wb = (): Workbook<CellInput> => ({
      sheets: [
        {
          name: 'One',
          rows: [
            [
              { value: 'h', hyperlink: { location: "'Hidden sheet'!C5" } },
              { value: 'v', hyperlink: { location: "'Very hidden'!C5" } },
              { value: 'n', hyperlink: { location: 'Target' } },
            ],
          ],
        },
        { name: 'Two', rows: [['two']] },
        { name: 'Hidden sheet', rows: [['h']], state: 'hidden' },
        { name: 'Very hidden', rows: [['v']], state: 'veryHidden' },
      ],
      definedNames: [{ name: 'Target', ref: "'Hidden sheet'!$C$5" }],
    });
    const hiddenOf = (col: number): [string, number] => (col === 1 ? ['Very hidden', 3] : ['Hidden sheet', 2]);
    const ref = createRef<XlsxViewerHandle>();
    const onHyperlink = vi.fn();
    const onSheetChange = vi.fn();
    const { unmount } = render(<XlsxViewer ref={ref} source={wb()} onHyperlink={onHyperlink} onSheetChange={onSheetChange} />);
    for (const col of [0, 1, 2]) {
      const [name, index] = hiddenOf(col);
      if (col > 0) fireEvent.keyDown(active(), { key: 'ArrowRight' });
      expect(active()).toBe(cell(0, col));
      const chip = document.querySelector<HTMLElement>('.xv-link-chip')!;
      const desc = document.getElementById(active().getAttribute('aria-describedby')!)!.textContent!;
      const title = active().getAttribute('title') ?? '';
      expect(chip.textContent).toBe(DEFAULT_LABELS.linkBlocked);
      expect(desc).toBe(DEFAULT_LABELS.linkBlocked);
      for (const text of [chip.textContent!, desc, title]) {
        expect(text).not.toContain(name);
        expect(text).not.toContain(String(index));
      }
      fireEvent.keyDown(active(), { key: 'Enter', altKey: true });
      fireEvent.click(within(chip).getByRole('button'));
      expect(screen.getByRole('grid', { name: 'Sheet: One' })).toBeTruthy();
      expect(active()).toBe(cell(0, col));
      expect(status()).toBe('');
    }
    act(() => ref.current!.scrollTo("'Hidden sheet'!C5"));
    act(() => ref.current!.scrollTo("'Very hidden'!C5"));
    act(() => ref.current!.scrollTo('Hidden sheet!A1'));
    expect(screen.getByRole('grid', { name: 'Sheet: One' })).toBeTruthy();
    expect(active()).toBe(cell(0, 2));
    expect(status()).toBe('');
    expect(onHyperlink).not.toHaveBeenCalled();
    expect(onSheetChange).not.toHaveBeenCalled();
    unmount();

    // showHiddenSheets: a 'hidden' target opens like any other (directly or through a name); 'veryHidden' stays blocked.
    for (const col of [0, 2]) {
      const shown = render(<XlsxViewer source={wb()} showHiddenSheets defaultSelection={at(0, col)} onHyperlink={onHyperlink} onSheetChange={onSheetChange} />);
      expect(screen.getByRole('button', { name: DEFAULT_LABELS.linkGoTo('Hidden sheet, C5') })).toBeTruthy();
      fireEvent.keyDown(active(), { key: 'Enter', altKey: true });
      expect(screen.getByRole('grid', { name: 'Sheet: Hidden sheet' })).toBeTruthy();
      expect(addressBox()).toBe('C5');
      expect(onHyperlink).toHaveBeenLastCalledWith({ kind: 'internal', sheet: 2, ref: 'C5' });
      expect(onSheetChange).toHaveBeenLastCalledWith(2);
      shown.unmount();
    }
    onHyperlink.mockClear();
    onSheetChange.mockClear();
    render(<XlsxViewer ref={ref} source={wb()} showHiddenSheets defaultSelection={at(0, 1)} onHyperlink={onHyperlink} onSheetChange={onSheetChange} />);
    expect(document.querySelector('.xv-link-chip')!.textContent).toBe(DEFAULT_LABELS.linkBlocked);
    fireEvent.keyDown(active(), { key: 'Enter', altKey: true });
    act(() => ref.current!.scrollTo("'Very hidden'!C5"));
    expect(screen.getByRole('grid', { name: 'Sheet: One' })).toBeTruthy();
    expect(onHyperlink).not.toHaveBeenCalled();
    expect(onSheetChange).not.toHaveBeenCalled();
  });

  it('XLV-40: onSheetChange reports changes, not the load', async () => {
    const onSheetChange = vi.fn();
    const onSelectionChange = vi.fn();
    const onZoomChange = vi.fn();
    const cbs = { onSheetChange, onSelectionChange, onZoomChange };
    const bytes = await toUint8Array({ sheets: [{ name: 'A', rows: [['a']] }, { name: 'B', rows: [['b']] }], activeSheet: 1 });
    const { rerender } = render(<XlsxViewer source={bytes} {...cbs} />);
    await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: B' })).toBeTruthy());
    rerender(<XlsxViewer source={twoSheets()} {...cbs} />);
    expect(screen.getByRole('grid', { name: 'Sheet: One' })).toBeTruthy();
    rerender(<XlsxViewer source={{ ...twoSheets(), activeSheet: 1 }} {...cbs} />);
    expect(screen.getByRole('grid', { name: 'Sheet: Two' })).toBeTruthy();
    expect(onSheetChange).not.toHaveBeenCalled();
    expect(onSelectionChange).not.toHaveBeenCalled();
    expect(onZoomChange).not.toHaveBeenCalled();

    fireEvent.click(tab('One'));
    expect(onSheetChange.mock.calls).toEqual([[0]]);
    fireEvent.keyDown(active(), { key: 'PageDown', ctrlKey: true });
    expect(onSheetChange.mock.calls).toEqual([[0], [1]]);
    fireEvent.click(tab('One'));
    fireEvent.keyDown(active(), { key: 'Enter', altKey: true });
    expect(screen.getByRole('grid', { name: 'Sheet: Two' })).toBeTruthy();
    expect(onSheetChange.mock.calls).toEqual([[0], [1], [0], [1]]);
  });

  it('XLV-40: every way to open an external link asks onHyperlink', () => {
    const open = vi.spyOn(window, 'open').mockImplementation(() => null);
    const auxclick = (el: Element): boolean => el.dispatchEvent(new MouseEvent('auxclick', { bubbles: true, cancelable: true, button: 1 }));
    const wb = (): Workbook<CellInput> => ({ sheets: [{ name: 'S', rows: [[{ value: 'site', hyperlink: 'https://example.com/x' }]] }] });
    try {
      const onHyperlink = vi.fn(() => false);
      const { unmount } = render(<XlsxViewer source={wb()} onHyperlink={onHyperlink} />);
      const chip = document.querySelector<HTMLElement>('.xv-link-chip')!;
      const control = within(chip).getByRole('button', { name: DEFAULT_LABELS.linkOpen });
      fireEvent.click(control);
      fireEvent.click(control, { ctrlKey: true });
      fireEvent.click(control, { metaKey: true });
      act(() => void auxclick(control));
      expect(open).not.toHaveBeenCalled();
      expect(onHyperlink).toHaveBeenCalledTimes(3);
      expect(onHyperlink).toHaveBeenLastCalledWith({ kind: 'external', href: 'https://example.com/x' });
      expect(chip.querySelector('[href]')).toBeNull();
      // Allowed by onHyperlink: the same control opens it.
      onHyperlink.mockReturnValue(undefined as unknown as false);
      fireEvent.click(control);
      expect(open).toHaveBeenCalledWith('https://example.com/x', '_blank', 'noopener,noreferrer');
      unmount();

      // Without onHyperlink the chip keeps its link, and a middle click goes through the same open.
      open.mockClear();
      render(<XlsxViewer source={wb()} />);
      const a = screen.getByRole('link', { name: DEFAULT_LABELS.linkOpen });
      let notPrevented = true;
      act(() => {
        notPrevented = auxclick(a);
      });
      expect(notPrevented).toBe(false);
      expect(open).toHaveBeenCalledTimes(1);
    } finally {
      open.mockRestore();
    }
  });

  it('XLV-40: an internal link cell\'s hover text names its sheet', () => {
    const wb = (tooltip?: string): Workbook<CellInput> => ({
      sheets: [
        { name: 'First', rows: [[{ value: 'go', hyperlink: tooltip ? { location: "'Second sheet'!A1", tooltip } : { location: "'Second sheet'!A1" } }]] },
        { name: 'Second sheet', rows: [['s']] },
      ],
    });
    const { unmount } = render(<XlsxViewer source={wb()} />);
    expect(cell(0, 0).getAttribute('title')).toBe('Second sheet, A1');
    expect(screen.getByRole('button', { name: DEFAULT_LABELS.linkGoTo('Second sheet, A1') })).toBeTruthy();
    unmount();
    render(<XlsxViewer source={wb('See the totals')} />);
    expect(cell(0, 0).getAttribute('title')).toBe('See the totals');
  });
});

describe('pattern fills', () => {
  it('each of the 17 non-solid patterns has its own CSS', () => {
    const patterns = ['mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625'];
    const css = patterns.map((p) => JSON.stringify(patternCss(p, '#FF0000', '#FFFF00')));
    expect(new Set(css).size).toBe(patterns.length);
    for (const c of css) expect(c).not.toContain('url(');
  });
});

describe('loading', () => {
  it('reads an .xlsx from bytes, with progress then the grid', async () => {
    const bytes = await toUint8Array({ sheets: [{ name: 'Data', rows: [[{ value: 45306, style: { numFmt: 14 } }, 'x']] }] });
    render(<XlsxViewer source={bytes} locale="de-DE" />);
    await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: Data' })).toBeTruthy());
    expect(cell(0, 0).textContent).toBe('15.01.2024');
  });

  it('reads a CSV File, named after the file', async () => {
    const file = new File(['name,amount\r\nAda,1250.5\r\n'], 'people.csv', { type: 'text/csv' });
    render(<XlsxViewer source={file} />);
    await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: people' })).toBeTruthy());
    expect(cell(1, 1).textContent).toBe('1250.5');
    expect(screen.getByRole('region', { name: 'people.csv' })).toBeTruthy();
  });

  it('shows a specific message per error code', async () => {
    const onError = vi.fn();
    render(<XlsxViewer source={new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0])} onError={onError} />);
    const alert = await screen.findByRole('alert');
    expect(alert.textContent).toContain('older binary workbook (.xls)');
    expect(alert.textContent).toContain('UNSUPPORTED_FORMAT');
    expect(onError).toHaveBeenCalledOnce();
  });

  it('useWorkbook: idle without a source', () => {
    function Probe() {
      const w = useWorkbook(null);
      return <output>{w.status}</output>;
    }
    render(<Probe />);
    expect(screen.getByText('idle')).toBeTruthy();
  });
});

describe('fonts', () => {
  it('maps Office fonts to installed metric-compatible fonts, never web fonts', () => {
    expect(DEFAULT_FONT_MAP['calibri']).toContain('Carlito');
    expect(DEFAULT_FONT_MAP['arial']).toMatch(/"Liberation Sans", Arimo/);
    expect(DEFAULT_FONT_MAP['times new roman']).toMatch(/"Liberation Serif", Tinos/);
    expect(DEFAULT_FONT_MAP['courier new']).toMatch(/"Liberation Mono", Cousine/);
  });

  it('knows the number metrics of common file fonts, case-insensitively (issue #16)', () => {
    expect(numberMetrics('Calibri', false)?.digit).toBe(1038);
    expect(numberMetrics('CALIBRI', true)?.['.']).toBe(547);
    expect(numberMetrics('Arial', false)?.digit).toBe(1139);
    expect(numberMetrics('Aptos', false)).toBeUndefined();
  });

  it('measures as drawn where nothing can be measured (jsdom)', () => {
    expect(fileFontWidth('4,270.50', numberMetrics('Calibri', true), 14.67, '700 14.67px monospace')).toBeNull();
  });
});

describe('autofilter buttons (issue #19)', () => {
  const filtered = (autoFilter?: string): Workbook<CellInput> => ({
    sheets: [{ name: 'F', rows: [[{ value: 'a' }, { value: 'b' }, { value: 'c' }], [1, 2, 3]], autoFilter, colProps: [undefined, { hidden: true }] }],
  });

  it('shows a disabled, named button in each visible header cell of the range', () => {
    render(<XlsxViewer source={filtered('A1:C2')} locale="en-US" />);
    const buttons = screen.getAllByRole('button', { name: DEFAULT_LABELS.filterButton });
    expect(buttons).toHaveLength(2); // B is hidden
    expect(buttons.every((b) => (b as HTMLButtonElement).disabled)).toBe(true);
    expect(cell(0, 0).querySelector('.xv-filter')).not.toBeNull();
    expect(cell(0, 2).querySelector('.xv-filter')).not.toBeNull();
    expect(cell(1, 0).querySelector('.xv-filter')).toBeNull();
  });

  it('shows none without an autofilter, and takes a translated label', () => {
    const { unmount } = render(<XlsxViewer source={filtered()} locale="en-US" />);
    expect(document.querySelector('.xv-filter')).toBeNull();
    unmount();
    render(<XlsxViewer source={filtered('$A$1:$C$2')} locale="en-US" labels={{ filterButton: 'Filtre' }} />);
    expect(screen.getAllByRole('button', { name: 'Filtre' })).toHaveLength(2);
  });
});
