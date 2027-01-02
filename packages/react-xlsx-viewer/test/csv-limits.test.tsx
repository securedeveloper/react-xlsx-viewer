// XLV-34: CSV and TSV files are read under the same limits as .xlsx files
// (readOptions.limits over javascript-excel's DEFAULT_READ_LIMITS), and the
// conversion of parsed rows into cells is chunked and abortable. Work is bounded
// by counters, never by wall-clock time.
import { act, render, screen, waitFor } from '@testing-library/react';
import { toUint8Array } from 'javascript-excel';
import { DEFAULT_LABELS, XlsxViewer } from '../src/index';
import { errorMessage } from '../src/labels';
import { csvCellProbe, loadWorkbook, type UseWorkbookOptions } from '../src/use-workbook';

const load = (source: Blob | Uint8Array, options: UseWorkbookOptions = {}, signal = new AbortController().signal) =>
  loadWorkbook(source, options, signal, () => {});

const failure = async (p: Promise<unknown>): Promise<{ name?: string; code?: string; details?: Record<string, unknown> }> =>
  p.then(
    () => {
      throw new Error('expected the load to fail');
    },
    (e: unknown) => e as { name?: string; code?: string; details?: Record<string, unknown> },
  );

const csvFile = (text: string, name = 'data.csv') => new File([text], name, { type: 'text/csv' });

/** 100 rows of 10 cells, 1,999 bytes: the file from the review's trigger. */
const tenByHundred = () => csvFile(Array.from({ length: 100 }, () => 'a,b,c,d,e,f,g,h,i,j').join('\n'));

beforeEach(() => {
  csvCellProbe.yields = 0;
  csvCellProbe.cells = 0;
  csvCellProbe.onYield = undefined;
});

describe('XLV-34: CSV read limits', () => {
  it('readOptions.limits apply to CSV: a 2 KB file over maxInputBytes 100 is refused like an .xlsx', async () => {
    const limits = { maxCells: 10, maxInputBytes: 100 };
    const csv = tenByHundred();
    expect(csv.size).toBe(1999);
    const csvError = await failure(load(csv, { readOptions: { limits } }));
    expect(csvError.name).toBe('LimitError');
    expect(csvError.code).toBe('LIMIT_EXCEEDED');
    expect(csvError.details?.['limit']).toBe('maxInputBytes');

    const xlsx = await toUint8Array({ sheets: [{ name: 'S', rows: Array.from({ length: 100 }, () => ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j']) }] });
    const xlsxError = await failure(load(xlsx, { readOptions: { limits } }));
    expect(xlsxError.code).toBe('LIMIT_EXCEEDED');
    expect(xlsxError.details?.['limit']).toBe('maxInputBytes');
    expect(errorMessage(csvError, DEFAULT_LABELS)).toEqual(errorMessage(xlsxError, DEFAULT_LABELS));
    expect(csvCellProbe.cells).toBe(0);
  });

  it('maxCells applies to CSV, before any cell object is built', async () => {
    const error = await failure(load(tenByHundred(), { readOptions: { limits: { maxCells: 10 } } }));
    expect(error.name).toBe('LimitError');
    expect(error.code).toBe('LIMIT_EXCEEDED');
    expect(error.details).toEqual({ limit: 'maxCells', value: 11, max: 10 });
    expect(csvCellProbe.cells).toBe(0);
  });

  it('a file of exactly maxCells cells opens', async () => {
    const { workbook } = await load(csvFile('a,b,c,d,e\nf,g,h,i,j'), { readOptions: { limits: { maxCells: 10 } } });
    expect(workbook.sheets[0]!.rows.map((r) => r?.length)).toEqual([5, 5]);
  });

  it('blank lines count as one cell each, so a file of empty rows stops at maxCells', async () => {
    const error = await failure(load(csvFile('\n'.repeat(50)), { readOptions: { limits: { maxCells: 10 } } }));
    expect(error.code).toBe('LIMIT_EXCEEDED');
    expect(error.details?.['limit']).toBe('maxCells');
  });

  it('the viewer shows its "too large" message, naming the limit, for a CSV over a limit', async () => {
    const onError = vi.fn();
    render(<XlsxViewer source={tenByHundred()} readOptions={{ limits: { maxCells: 10 } }} onError={onError} />);
    const alert = await screen.findByRole('alert');
    expect(alert.textContent).toContain(DEFAULT_LABELS.errors.tooLarge('maxCells'));
    expect(alert.textContent).toContain('LIMIT_EXCEEDED');
    // onError is called from an effect that runs after the commit that shows the alert,
    // so wait for the call itself; then let a task pass and check it was not called again.
    await waitFor(() => expect(onError).toHaveBeenCalledOnce());
    await act(() => new Promise((resolve) => setTimeout(resolve, 0)));
    expect(onError).toHaveBeenCalledOnce();
  });

  describe('at the default limits', () => {
    it('input over maxInputBytes (256 MiB) is refused from its size, before it is read', async () => {
      let reads = 0;
      class HugeFile extends File {
        override get size() {
          return 256 * 1024 * 1024 + 1;
        }
        override arrayBuffer() {
          reads++;
          return super.arrayBuffer();
        }
        override text() {
          reads++;
          return super.text();
        }
        override stream() {
          reads++;
          return super.stream();
        }
      }
      const error = await failure(load(new HugeFile(['a,b\n1,2'], 'huge.csv', { type: 'text/csv' })));
      expect(error.code).toBe('LIMIT_EXCEEDED');
      expect(error.details).toEqual({ limit: 'maxInputBytes', value: 268435457, max: 268435456 });
      expect(reads).toBe(0);
      expect(errorMessage(error, DEFAULT_LABELS).message).toBe(DEFAULT_LABELS.errors.tooLarge('maxInputBytes'));
    });

    it('cells over maxCells (10,000,000) are refused', { timeout: 120_000 }, async () => {
      // 611 rows of 16,384 empty fields: 10,010,624 cells in a 10 MB file.
      const row = ','.repeat(16_383);
      const error = await failure(load(csvFile(Array.from({ length: 611 }, () => row).join('\n'))));
      expect(error.code).toBe('LIMIT_EXCEEDED');
      expect(error.details?.['limit']).toBe('maxCells');
      expect(error.details?.['max']).toBe(10_000_000);
      expect(csvCellProbe.cells).toBe(0);
      expect(errorMessage(error, DEFAULT_LABELS).message).toBe(DEFAULT_LABELS.errors.tooLarge('maxCells'));
    });

    it('a field over 1 Mi characters is refused', async () => {
      const error = await failure(load(csvFile(`a,${'x'.repeat(1024 * 1024 + 1)}\n`)));
      expect(error.code).toBe('LIMIT_EXCEEDED');
      // Both the field's bytes and its characters are over; the CSV reader reports the bytes first.
      expect(['maxFieldBytes', 'maxCellTextLength']).toContain(error.details?.['limit']);
      expect(errorMessage(error, DEFAULT_LABELS).message).toBe(DEFAULT_LABELS.errors.tooLarge(String(error.details?.['limit'])));
    });

    it('a row wider than maxColumns (16,384, not the CSV reader\'s own 1,048,576) is refused', async () => {
      const error = await failure(load(csvFile(','.repeat(16_384))));
      expect(error.code).toBe('LIMIT_EXCEEDED');
      expect(error.details?.['limit']).toBe('maxColumns');
      expect(errorMessage(error, DEFAULT_LABELS).message).toBe(DEFAULT_LABELS.errors.tooLarge('maxColumns'));
    });

    it('a row of exactly 16,384 fields opens', async () => {
      const { workbook } = await load(csvFile(','.repeat(16_383)));
      expect(workbook.sheets[0]!.rows[0]).toHaveLength(16_384);
    });
  });

  it('maxCellTextLength set by the app applies to CSV fields', async () => {
    const error = await failure(load(csvFile(`a,${'x'.repeat(1001)}\n`), { readOptions: { limits: { maxCellTextLength: 1000 } } }));
    expect(error.details).toMatchObject({ limit: 'maxCellTextLength', max: 1000 });
  });

  it('maxColumns set by the app applies to CSV records', async () => {
    const error = await failure(load(csvFile('a,b,c,d\n'), { readOptions: { limits: { maxColumns: 3 } } }));
    expect(error.details).toMatchObject({ limit: 'maxColumns', max: 3 });
  });

  it('maxTotalTextLength reaches the CSV reader (which validates it; CSV takes each field once, so nothing is charged)', async () => {
    const error = await failure(load(csvFile('a,b\n'), { readOptions: { limits: { maxTotalTextLength: -1 } } }));
    expect(error.name).toBe('TypeError');
    expect(String((error as unknown as Error).message)).toContain('maxTotalTextLength');
  });

  it('a limit left undefined by the app keeps its default', async () => {
    const { workbook } = await load(csvFile('a,b\n1,2'), { readOptions: { limits: { maxCells: undefined as unknown as number } } });
    expect(workbook.sheets[0]!.rows).toHaveLength(2);
  });
});

describe('XLV-34: converting rows to cells is chunked and abortable', () => {
  // 100,000 rows of 10 numbers: 1,000,000 cells, within the default limits.
  const million = () => csvFile(Array.from({ length: 100_000 }, (_, r) => `${r},1,2,3,4,5,6,7,8,9`).join('\n'), 'million.csv');

  it('a 1,000,000-cell CSV opens, yielding at least once per 65,536 cells', { timeout: 120_000 }, async () => {
    const { workbook } = await load(million());
    const rows = workbook.sheets[0]!.rows;
    expect(rows).toHaveLength(100_000);
    expect(rows[99_999]![0]).toEqual({ value: 99_999 });
    expect(csvCellProbe.cells).toBe(1_000_000);
    expect(csvCellProbe.yields).toBeGreaterThanOrEqual(Math.floor(1_000_000 / 65_536));
  });

  it('an abort during the conversion stops it with AbortError', { timeout: 120_000 }, async () => {
    const ac = new AbortController();
    csvCellProbe.onYield = () => {
      if (csvCellProbe.yields === 2) ac.abort();
    };
    const error = await failure(load(million(), {}, ac.signal));
    expect(error.name).toBe('AbortError');
    expect(csvCellProbe.yields).toBe(2);
    expect(csvCellProbe.cells).toBeGreaterThan(0);
    expect(csvCellProbe.cells).toBeLessThan(1_000_000);
  });
});

describe('XLV-34: CSV that is not text', () => {
  const png = () => new File([new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0x0d, 0x49, 0x48, 0x44, 0x52])], 'photo.csv', { type: 'text/csv' });

  it('binary bytes renamed .csv are refused (CSV_BINARY_INPUT)', async () => {
    const error = await failure(load(png()));
    expect(error.name).toBe('FormatError');
    expect(error.code).toBe('CSV_BINARY_INPUT');
    expect(errorMessage(error, DEFAULT_LABELS).message).toBe(DEFAULT_LABELS.errors.notWorkbook);
  });

  it('the viewer shows its "not a workbook or CSV" message for them', async () => {
    render(<XlsxViewer source={png()} />);
    const alert = await screen.findByRole('alert');
    expect(alert.textContent).toContain(DEFAULT_LABELS.errors.notWorkbook);
    expect(alert.textContent).toContain('CSV_BINARY_INPUT');
  });

  it('bytes that are not text in any accepted encoding get the same message (CSV_INVALID_ENCODING)', async () => {
    const error = await failure(load(new File([new Uint8Array([0x61, 0x81, 0x2c, 0x62])], 'x.csv'), { csvOptions: { encoding: 'auto' } }));
    expect(error.code).toBe('CSV_INVALID_ENCODING');
    expect(errorMessage(error, DEFAULT_LABELS).message).toBe(DEFAULT_LABELS.errors.notWorkbook);
  });

  it('TSV with a tab and text with control characters allowed in text files still opens', async () => {
    const { workbook } = await load(csvFile('a\tb\r\n1\t\x1b[0m\f\n', 'data.tsv'));
    expect(workbook.sheets[0]!.rows[0]).toEqual([{ value: 'a' }, { value: 'b' }]);
    expect(workbook.sheets[0]!.rows[1]).toHaveLength(2);
  });
});
