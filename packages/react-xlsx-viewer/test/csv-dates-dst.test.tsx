// XLV-38: in zones where local midnight does not exist on a DST day, a date
// alone in a CSV still shows as a date without a time, and a date-time keeps
// the time written in the file. Each case sets TZ for the process (Node reads
// a new TZ at once) and checks the zone took effect.
import { render, screen, waitFor } from '@testing-library/react';
import type { Cell } from 'javascript-excel';
import { XlsxViewer } from '../src/index';
import { loadWorkbook } from '../src/use-workbook';

const csvFile = (text: string) => new File([text], 'data.csv', { type: 'text/csv' });
const cell = (r: number, c: number): HTMLElement => document.querySelector<HTMLElement>(`[data-r="${r}"][data-c="${c}"]`)!;
const at = (row: number, col: number) => ({ ranges: [{ start: { row, col }, end: { row, col } }], active: { row, col } });

/** Days on which local midnight is skipped (clocks go from 00:00 to 01:00). */
const GAPS = [
  { zone: 'America/Santiago', date: '2024-09-08' },
  { zone: 'America/Havana', date: '2024-03-10' },
  { zone: 'Asia/Beirut', date: '2024-03-31' },
  { zone: 'America/Sao_Paulo', date: '2018-11-04' },
];

const serialOf = (iso: string) => Date.parse(`${iso}T00:00:00Z`) / 86_400_000 + 25_569;
const usDate = (iso: string) => {
  const [y, m, d] = iso.split('-').map(Number);
  return `${m}/${d}/${y}`;
};

const original = process.env['TZ'];
afterAll(() => {
  if (original === undefined) delete process.env['TZ'];
  else process.env['TZ'] = original;
});

describe('XLV-38: CSV dates on a day without local midnight', () => {
  for (const { zone, date } of GAPS) {
    it(`${zone} ${date}: date alone is format 14, date-time keeps its time`, async () => {
      process.env['TZ'] = zone;
      // The zone is in effect: local midnight of that day does not exist, so it resolves to 01:00.
      const [y, m, d] = date.split('-').map(Number);
      expect(new Date(y!, m! - 1, d!).getHours()).toBe(1);

      const source = csvFile(`When\n${date}\n${date}T13:45\n${date}T00:30\n`);
      const { workbook } = await loadWorkbook(source, {}, new AbortController().signal, () => {});
      const rows = workbook.sheets[0]!.rows as Cell[][];
      expect(rows[1]![0]).toEqual({ value: serialOf(date), style: { numFmt: 14 } });
      expect(rows[2]![0]!.style).toEqual({ numFmt: 22 });
      expect(rows[2]![0]!.value).toBeCloseTo(serialOf(date) + (13 * 60 + 45) / 1440, 9);
      expect(rows[3]![0]!.value).toBeCloseTo(serialOf(date) + 30 / 1440, 9);

      const view = render(<XlsxViewer source={source} locale="en-US" defaultSelection={at(1, 0)} />);
      await waitFor(() => expect(screen.getByRole('grid', { name: 'Sheet: data' })).toBeTruthy());
      expect(cell(1, 0).textContent).toBe(usDate(date));
      expect(cell(2, 0).textContent).toBe(`${usDate(date)} 13:45`);
      expect(cell(3, 0).textContent).toBe(`${usDate(date)} 0:30`);
      expect(screen.getByLabelText('Value')).toHaveProperty('value', usDate(date));
      view.unmount();
    });
  }
});
