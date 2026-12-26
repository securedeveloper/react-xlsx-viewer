// useWorkbook: the loading half of the viewer (docs/api.md §5.2, §6). Turns a
// File, Blob, ArrayBuffer, Uint8Array or an already-read Workbook into a
// Workbook<Cell>, through javascript-excel's reader, its CSV parser, or an
// app-owned worker. Aborts on unmount and when the source changes.
import { useCallback, useEffect, useRef, useState } from 'react';
import { dateToSerial, LimitError, type Cell, type CellInput, type CellValue, type ExcelWarning, type Progress, type Workbook } from 'javascript-excel';
import type { ReadLimits } from 'javascript-excel/read';
import { createWorkerClient, type WorkerLike } from 'javascript-excel/worker';

/** What the viewer can show: binary file content, or a workbook already read or built. */
export type WorkbookSource = File | Blob | ArrayBuffer | Uint8Array | Workbook<CellInput> | null | undefined;

export interface UseWorkbookOptions {
  /** 'auto' (default): a zip signature means a workbook; otherwise the File's name or type decides CSV/TSV. */
  format?: 'auto' | 'xlsx' | 'csv' | 'tsv' | undefined;
  /** A worker running javascript-excel's exposeWorker, or a factory for one. false (default): read on the main thread. */
  worker?: WorkerLike | (() => WorkerLike) | false | undefined;
  /** Passed to read(): limits and the sheets to parse. The limits also apply to CSV/TSV files. */
  readOptions?: { limits?: Partial<ReadLimits> | undefined; sheets?: Array<string | number> | undefined } | undefined;
  /** CSV only: the delimiter and the encoding of bytes without a BOM. */
  csvOptions?: { delimiter?: string | undefined; encoding?: string | undefined } | undefined;
}

export type WorkbookStatus = 'idle' | 'loading' | 'ready' | 'error';

export interface UseWorkbook {
  status: WorkbookStatus;
  workbook: Workbook<CellInput> | null;
  warnings: ExcelWarning[];
  /** An ExcelError (with `code`) or LimitError, or anything else the read threw. */
  error: unknown;
  progress: Progress | null;
  /** The file name, when the source is a File. */
  fileName: string | null;
  abort(): void;
}

const isWorkbook = (s: unknown): s is Workbook<CellInput> =>
  typeof s === 'object' && s !== null && !(s instanceof ArrayBuffer) && !ArrayBuffer.isView(s) && Array.isArray((s as { sheets?: unknown }).sheets);

const fileNameOf = (s: unknown): string | null => (typeof File !== 'undefined' && s instanceof File ? s.name : null);

function textFormat(source: unknown, format: UseWorkbookOptions['format']): 'csv' | 'tsv' | null {
  if (format === 'csv' || format === 'tsv') return format;
  const name = fileNameOf(source)?.toLowerCase() ?? '';
  const type = typeof Blob !== 'undefined' && source instanceof Blob ? source.type : '';
  if (name.endsWith('.tsv') || name.endsWith('.tab') || type === 'text/tab-separated-values') return 'tsv';
  if (name.endsWith('.csv') || name.endsWith('.txt') || type === 'text/csv') return 'csv';
  return null;
}

/** Cells converted between two yields to the event loop while CSV rows become cells. */
const CSV_CELLS_PER_CHUNK = 65_536;

/** Test probe (not exported from the package): yields and cells counted while CSV rows become cells. */
export const csvCellProbe: { yields: number; cells: number; onYield: (() => void) | undefined } = { yields: 0, cells: 0, onYield: undefined };

const throwIfAborted = (signal: AbortSignal): void => {
  if (signal.aborted) throw signal.reason ?? new DOMException('The read was aborted.', 'AbortError');
};

/**
 * Styles for the dates the CSV reader types: built-in format 14 (short date) for a date alone,
 * 22 (date and time) when it has a time, as an .xlsx date. One shared, frozen object per format.
 */
const CSV_DATE_STYLE: Cell['style'] = Object.freeze({ numFmt: 14 });
const CSV_DATE_TIME_STYLE: Cell['style'] = Object.freeze({ numFmt: 22 });

/**
 * A parsed CSV value as a cell. The CSV is read with dateZone 'utc', so a date's UTC fields are the
 * fields written in the file (a date alone is UTC midnight, whatever the local zone's DST rules).
 * A date becomes a serial number from those fields, as the .xlsx path reads dates as serials, so it
 * renders, shows in the formula bar and copies as an .xlsx date does.
 */
function csvCell(value: CellValue): Cell {
  if (!(value instanceof Date)) return { value };
  let serial: number;
  try {
    serial = dateToSerial(value, { dateZone: 'utc' });
  } catch {
    // Outside Excel's date range (before 1900 or after 9999): kept as the reader's Date.
    return { value };
  }
  return { value: serial, style: serial % 1 === 0 ? CSV_DATE_STYLE : CSV_DATE_TIME_STYLE };
}

/**
 * Wraps parsed CSV rows into cells. The cells are counted against `maxCells` first (a blank line
 * counts as one), so a file over the limit is refused before any cell object is built; then the
 * rows are converted in chunks that yield to the event loop and honour `signal`.
 */
async function csvRowsToCells(rows: CellValue[][], maxCells: number, signal: AbortSignal): Promise<Cell[][]> {
  let total = 0;
  for (const row of rows) {
    total += Math.max(1, row.length);
    if (total > maxCells) throw new LimitError('LIMIT_EXCEEDED', `The file has more than maxCells (${maxCells}) cells.`, { details: { limit: 'maxCells', value: maxCells + 1, max: maxCells } });
  }
  const out: Cell[][] = new Array(rows.length);
  let sinceYield = 0;
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r]!;
    const cells: Cell[] = new Array(row.length);
    for (let c = 0; c < row.length; c++) cells[c] = csvCell(row[c]!);
    out[r] = cells;
    csvCellProbe.cells += row.length;
    sinceYield += Math.max(1, row.length);
    if (sinceYield >= CSV_CELLS_PER_CHUNK) {
      sinceYield = 0;
      await new Promise<void>((resolve) => setTimeout(resolve, 0));
      csvCellProbe.yields++;
      csvCellProbe.onYield?.();
      throwIfAborted(signal);
    }
  }
  return out;
}

/** Reads a source into a workbook. Exported for tests; the hook wraps it. */
export async function loadWorkbook(
  source: Exclude<WorkbookSource, null | undefined>,
  options: UseWorkbookOptions,
  signal: AbortSignal,
  onProgress: (p: Progress) => void,
): Promise<{ workbook: Workbook<CellInput>; warnings: ExcelWarning[] }> {
  if (isWorkbook(source)) return { workbook: source, warnings: [] };
  const { DEFAULT_READ_LIMITS, detectFormat, read } = await import('javascript-excel/read');
  // The same limits for a workbook and for CSV: the app's readOptions.limits over the reader's defaults.
  const limits: ReadLimits = { ...DEFAULT_READ_LIMITS };
  for (const [key, value] of Object.entries(options.readOptions?.limits ?? {})) if (value !== undefined) (limits as unknown as Record<string, unknown>)[key] = value;
  // detectFormat reads the whole input, so the input size is checked first, as read() and readCsv() check it.
  const size = source instanceof ArrayBuffer || ArrayBuffer.isView(source) ? source.byteLength : (source as Blob).size;
  if (size > limits.maxInputBytes) throw new LimitError('LIMIT_EXCEEDED', `The input is larger than maxInputBytes (${limits.maxInputBytes}).`, { details: { limit: 'maxInputBytes', value: size, max: limits.maxInputBytes } });
  const detected = options.format === 'xlsx' ? 'xlsx' : await detectFormat(source);
  const isZip = detected !== 'unknown';
  const text = isZip ? null : textFormat(source, options.format);
  if (text) {
    const { readCsv } = await import('javascript-excel/csv');
    const delimiter = options.csvOptions?.delimiter ?? (text === 'tsv' ? '\t' : 'auto');
    const result = await readCsv(source, {
      delimiter,
      inferTypes: true,
      // ISO dates without an offset keep their written fields as UTC fields (see csvCell).
      dateZone: 'utc',
      signal,
      encoding: options.csvOptions?.encoding,
      rejectBinary: true,
      maxInputBytes: limits.maxInputBytes,
      maxColumns: limits.maxColumns,
      maxCellTextLength: limits.maxCellTextLength,
      maxTotalTextLength: limits.maxTotalTextLength,
      maxWarnings: limits.maxWarnings,
      // One row past maxCells is enough to know the file is over it (each row counts at least one cell).
      maxRows: limits.maxCells + 1,
    });
    throwIfAborted(signal);
    const base = fileNameOf(source)?.replace(/\.[^.]*$/, '') || 'Sheet1';
    const rows = await csvRowsToCells(result.rows, limits.maxCells, signal);
    return { workbook: { sheets: [{ name: base.slice(0, 31), rows }] }, warnings: result.warnings };
  }
  // A workbook, or something the reader turns into a precise error (UNSUPPORTED_FORMAT, NOT_XLSX, ...).
  const readOptions = { ...options.readOptions, dates: 'serial' as const, styles: true, formulas: true, richText: 'runs' as const, signal, onProgress };
  const worker = options.worker;
  if (typeof worker === 'function') {
    // A factory: a worker of the viewer's own for this read, terminated after it.
    const client = createWorkerClient(worker());
    try {
      return await client.read(source, readOptions);
    } finally {
      client.terminate();
    }
  }
  // The app's own worker: one client per worker for every load, so its listeners don't grow; each read has
  // its own AbortSignal. The viewer never terminates a worker it did not create.
  if (worker) return sharedClient(worker).read(source, readOptions);
  return read(source, readOptions);
}

/** One client per app-owned worker, created on its first load and kept for every later one. */
const sharedClients = new WeakMap<WorkerLike, ReturnType<typeof createWorkerClient>>();
function sharedClient(worker: WorkerLike): ReturnType<typeof createWorkerClient> {
  let client = sharedClients.get(worker);
  if (!client) {
    client = createWorkerClient(worker);
    sharedClients.set(worker, client);
  }
  return client;
}

/** Loads a workbook from a source (docs/api.md §5.2). */
export function useWorkbook(source: WorkbookSource, options: UseWorkbookOptions = {}): UseWorkbook {
  const [state, setState] = useState<Omit<UseWorkbook, 'abort'>>({ status: 'idle', workbook: null, warnings: [], error: null, progress: null, fileName: null });
  const controller = useRef<AbortController | null>(null);
  const opts = useRef(options);
  opts.current = options;

  // Cancel: stop the read and go back to "no workbook" (a cancelled read is not an error).
  const abort = useCallback(() => {
    const ac = controller.current;
    if (!ac || ac.signal.aborted) return;
    ac.abort();
    setState((s) => (s.status === 'loading' ? { status: 'idle', workbook: null, warnings: [], error: null, progress: null, fileName: s.fileName } : s));
  }, []);

  useEffect(() => {
    controller.current?.abort();
    if (source === null || source === undefined) {
      setState({ status: 'idle', workbook: null, warnings: [], error: null, progress: null, fileName: null });
      return undefined;
    }
    const ac = new AbortController();
    controller.current = ac;
    const fileName = fileNameOf(source);
    if (isWorkbook(source)) {
      setState({ status: 'ready', workbook: source, warnings: [], error: null, progress: null, fileName });
      return () => ac.abort();
    }
    setState({ status: 'loading', workbook: null, warnings: [], error: null, progress: null, fileName });
    let last = 0;
    loadWorkbook(source, opts.current, ac.signal, (p) => {
      // Progress arrives often; a render per 2 % is enough for a progress bar.
      if (p.ratio - last >= 0.02 || p.ratio === 1) {
        last = p.ratio;
        if (!ac.signal.aborted) setState((s) => ({ ...s, progress: p }));
      }
    }).then(
      ({ workbook, warnings }) => {
        if (!ac.signal.aborted) setState({ status: 'ready', workbook, warnings, error: null, progress: null, fileName });
      },
      (error: unknown) => {
        if (!ac.signal.aborted) setState({ status: 'error', workbook: null, warnings: [], error, progress: null, fileName });
      },
    );
    return () => ac.abort();
  }, [source]);

  return { ...state, abort };
}
