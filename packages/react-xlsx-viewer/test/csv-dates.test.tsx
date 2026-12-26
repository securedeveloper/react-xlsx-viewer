// XLV-38: a date in a CSV or TSV file (typed as a Date by javascript-excel's CSV
// reader) shows as a date in the viewer's locale, as an .xlsx date does: built-in
// format 14 for a date alone, 22 when it has a time. The formula bar shows the
// date without 0:00 when there is no time.
//
// The viewer reads CSV dates as UTC fields and turns them into serials, as the
// .xlsx path does; this file runs in a zone away from UTC to catch a mix-up of
// local and UTC fields. test/csv-dates-dst.test.tsx covers zones whose local
// midnight is skipped on a DST day.
process.env['TZ'] = 'America/New_York';

import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { toUint8Array, type Cell } from 'javascript-excel';
import { XlsxViewer } from '../src/index';
import { loadWorkbook } from '../src/use-workbook';

const csvFile = (text: string, name = 'data.csv') => new File([text], name, { type: 'text/csv' });
const load = (source: Blob | Uint8Array) => loadWorkbook(source, {}, new AbortController().signal, () => {});

const cell = (r: number, c: number): HTMLElement => document.querySelector<HTMLElement>(`[data-r="${r}"][data-c="${c}"]`)!;
const active = (): HTMLElement => document.querySelector<HTMLElement>('[role="gridcell"][tabindex="0"]')!;
const at = (row: number, col: number) => ({ ranges: [{ start: { row, col }, end: { row, col } }], active: { row, col } });

/** The review's file: semicolon-separated, a decimal comma, a quoted line break and ISO dates. */
const SEMI = 'Name;Amount;Date\nAlice;1.234,50;2024-01-02\nBob;"multi\nline";2024-02-03\nÇelik;-5;\n';

/** The text an .xlsx cell with this serial and built-in format shows in the viewer. */
async function xlsxText(serial: number, numFmt: number, locale: string): Promise<string> {
  const bytes = await toUint8Array({ sheets: [{ name: 'X', rows: [[{ value: serial, style: { numFmt } }]] }] });
  const view = render(<XlsxViewer source={bytes} locale={locale} />);
  await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: X' })).toBeTruthy());
  const text = cell(0, 0).textContent ?? '';
  view.unmount();
  return text;
}

describe('XLV-38: CSV dates show as dates', () => {
  it('runs in a zone away from UTC', () => {
    expect(new Date(2024, 0, 2).getTimezoneOffset()).toBe(300);
  });

  it('the review file: a date alone shows the short date, as an .xlsx cell with format 14 (45293)', async () => {
    for (const locale of ['en-US', 'de-DE']) {
      const expected = { b2: await xlsxText(45293, 14, locale), b3: await xlsxText(45325, 14, locale) };
      const view = render(<XlsxViewer source={csvFile(SEMI, 'semi.csv')} locale={locale} />);
      await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: semi' })).toBeTruthy());
      expect(cell(1, 2).textContent).toBe(expected.b2);
      expect(cell(2, 2).textContent).toBe(expected.b3);
      expect(cell(1, 2).textContent).not.toBe('45293');
      view.unmount();
    }
    expect(await xlsxText(45293, 14, 'en-US')).toBe('1/2/2024');
    expect(await xlsxText(45293, 14, 'de-DE')).toBe('02.01.2024');
  });

  it('a date cell is right-aligned like an .xlsx date', async () => {
    render(<XlsxViewer source={csvFile(SEMI, 'semi.csv')} locale="en-US" />);
    await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: semi' })).toBeTruthy());
    const csvDate = cell(1, 2).style.justifyContent;
    const csvNumber = cell(3, 1).style.justifyContent;
    expect(csvDate).toBe(csvNumber);
    expect(csvDate).not.toBe(cell(1, 0).style.justifyContent);
  });

  it('a date with a time shows date and time, as format 22', async () => {
    const serial = 45293 + (13 * 60 + 45) / 1440;
    const expected = await xlsxText(serial, 22, 'en-US');
    expect(expected).toBe('1/2/2024 13:45');
    render(<XlsxViewer source={csvFile('When\n2024-01-02T13:45\n2024-01-02\n')} locale="en-US" />);
    await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: data' })).toBeTruthy());
    expect(cell(1, 0).textContent).toBe(expected);
    expect(cell(2, 0).textContent).toBe('1/2/2024');
  });

  it('cells carry format 14 or 22 from one shared, frozen style per format; other cells get no style', async () => {
    const { workbook } = await load(csvFile('a,b,c,d\n2024-01-02,2024-01-02T13:45,12.5,text\n2024-03-04,2024-03-04T00:00:01,TRUE,\n'));
    const rows = workbook.sheets[0]!.rows as Cell[][];
    const [d1, t1, n, s] = rows[1]!;
    const [d2, t2, b] = rows[2]!;
    expect(d1!.value).toBe(45293);
    expect(t1!.value).toBeCloseTo(45293 + (13 * 60 + 45) / 1440, 9);
    expect(t2!.value).toBeCloseTo(45355 + 1 / 86400, 9);
    expect(d1!.style).toEqual({ numFmt: 14 });
    expect(t1!.style).toEqual({ numFmt: 22 });
    expect(t2!.style).toEqual({ numFmt: 22 });
    expect(d2!.style).toBe(d1!.style);
    expect(t2!.style).toBe(t1!.style);
    expect(Object.isFrozen(d1!.style)).toBe(true);
    expect(Object.isFrozen(t1!.style)).toBe(true);
    for (const other of [n, s, b, rows[0]![0]]) expect(other).not.toHaveProperty('style');
    expect(n!.value).toBe(12.5);
    expect(s!.value).toBe('text');
    expect(b!.value).toBe(true);
  });

  it('TSV dates get the same formats', async () => {
    const { workbook } = await load(new File(['a\tb\n2024-01-02\t2024-01-02T08:00\n'], 'data.tsv', { type: 'text/tab-separated-values' }));
    const row = (workbook.sheets[0]!.rows as Cell[][])[1]!;
    expect(row.map((c) => c.style?.numFmt)).toEqual([14, 22]);
  });

  it('the formula bar shows a date alone without 0:00, and the time when there is one', async () => {
    const source = csvFile('When\n2024-01-02\n2024-01-02T13:45\n');
    const view = render(<XlsxViewer source={source} locale="en-US" defaultSelection={at(1, 0)} />);
    await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: data' })).toBeTruthy());
    expect(screen.getByLabelText('Value')).toHaveProperty('value', '1/2/2024');
    view.unmount();
    render(<XlsxViewer source={source} locale="en-US" defaultSelection={at(2, 0)} />);
    await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: data' })).toBeTruthy());
    expect(screen.getByLabelText('Value')).toHaveProperty('value', '1/2/2024 13:45');
  });

  it('the formula bar for .xlsx dates is unchanged: format 14 without a time, 22 with one', async () => {
    const bytes = await toUint8Array({ sheets: [{ name: 'X', rows: [[{ value: 45293, style: { numFmt: 14 } }, { value: 45293.5, style: { numFmt: 22 } }]] }] });
    const view = render(<XlsxViewer source={bytes} locale="en-US" defaultSelection={at(0, 0)} />);
    await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: X' })).toBeTruthy());
    expect(screen.getByLabelText('Value')).toHaveProperty('value', '1/2/2024');
    view.unmount();
    render(<XlsxViewer source={bytes} locale="en-US" defaultSelection={at(0, 1)} />);
    await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: X' })).toBeTruthy());
    expect(screen.getByLabelText('Value')).toHaveProperty('value', '1/2/2024 12:00');
  });

  it('copy gives the displayed text, as for .xlsx dates', async () => {
    render(<XlsxViewer source={csvFile(SEMI, 'semi.csv')} locale="en-US" defaultSelection={at(1, 1)} />);
    await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: semi' })).toBeTruthy());
    fireEvent.keyDown(active(), { key: 'ArrowRight', shiftKey: true });
    const data = new Map<string, string>();
    const event = new Event('copy', { bubbles: true, cancelable: true }) as ClipboardEvent;
    Object.defineProperty(event, 'clipboardData', { value: { setData: (t: string, v: string) => data.set(t, v) } });
    act(() => {
      active().dispatchEvent(event);
    });
    expect(data.get('text/plain')).toBe(`${cell(1, 1).textContent}\t1/2/2024`);
    expect(data.get('text/html')).toMatch(/<td[^>]*>1\/2\/2024<\/td><\/tr><\/table>$/);
  });

  it('a value with an explicit offset shows its UTC wall-clock time', async () => {
    const { workbook } = await load(csvFile('a,b\n2024-01-02T13:45Z,2024-01-02T18:45+05:00\n'));
    const row = (workbook.sheets[0]!.rows as Cell[][])[1]!;
    expect(row.map((c) => c.style?.numFmt)).toEqual([22, 22]);
    expect(row[0]!.value).toBeCloseTo(45293 + (13 * 60 + 45) / 1440, 9);
    expect(row[1]!.value).toBeCloseTo(45293 + (13 * 60 + 45) / 1440, 9);
  });

  it('number and text CSV cells are unchanged', async () => {
    render(<XlsxViewer source={csvFile('name,amount,when\r\nAda,1250.5,not a date\r\n')} locale="en-US" />);
    await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: data' })).toBeTruthy());
    expect(cell(1, 0).textContent).toBe('Ada');
    expect(cell(1, 1).textContent).toBe('1250.5');
    expect(cell(1, 2).textContent).toBe('not a date');
  });
});
