// <XlsxViewer>: the read-only workbook viewer (docs/api.md §5.1, docs/ux.md).
import {
  forwardRef,
  useCallback,
  useEffect,
  useId,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
  type CSSProperties,
  type ForwardRefExoticComponent,
  type KeyboardEvent as ReactKeyboardEvent,
  type ReactElement,
  type RefAttributes,
} from 'react';
import { decodeCell, decodeRange, isDateFormat, type Cell, type CellInput, type ExcelWarning, type Workbook } from 'javascript-excel';
import { formatCell, formatValue } from 'javascript-excel/format';
import {
  createRenderSheet,
  colLeft,
  lastUsedCell,
  rangeAsHtml,
  rangeAsTsv,
  rangeStats,
  renderCell,
  rowHeight,
  setRowHeights,
  sheetExtent,
  sheetSettings,
  type CellRef,
  type RenderHyperlink,
  type RenderSheet,
} from 'javascript-excel/render';
import { Grid, type GridHandle } from './grid';
import { DEFAULT_LABELS, errorMessage, type ViewerLabels } from './labels';
import { address, cellCount, equalSelection, single, type Selection } from './selection';
import { useWorkbook, type UseWorkbookOptions, type WorkbookSource } from './use-workbook';

/**
 * Above this many cells, copy refuses with a message. Set from the Performance harness (docs/api.md §9.1):
 * building TSV + HTML for 50,000 cells took 153 ms on a GitHub Actions runner (87 ms locally), under the
 * 200 ms "good" INP threshold; 100,000 cells took 249–302 ms there.
 */
export const COPY_LIMIT = 50_000;
/** The status-bar summary scans at most this many cells (docs/api.md §12 Q12); 1,000,000 cells took 19 ms in the harness. */
export const STATS_LIMIT = 1_000_000;
const ZOOM_STEPS = [10, 25, 50, 75, 90, 100, 110, 125, 150, 175, 200, 250, 300, 400];

export type { Selection } from './selection';

export interface XlsxViewerProps extends UseWorkbookOptions {
  /** What to show: a File, Blob, ArrayBuffer or Uint8Array is read; a Workbook is shown as is. */
  source: WorkbookSource;
  sheet?: number | undefined;
  defaultSheet?: number | undefined;
  onSheetChange?: ((index: number) => void) | undefined;
  selection?: Selection | undefined;
  defaultSelection?: Selection | undefined;
  onSelectionChange?: ((s: Selection) => void) | undefined;
  /** Percent, 10..400. Default: the sheet's zoom from the file. */
  zoom?: number | undefined;
  defaultZoom?: number | undefined;
  onZoomChange?: ((percent: number) => void) | undefined;
  showFormulaBar?: boolean | undefined;
  showSheetTabs?: boolean | undefined;
  showStatusBar?: boolean | undefined;
  /** Override the file's setting. */
  showGridLines?: boolean | undefined;
  showHeaders?: boolean | undefined;
  /** Show sheets whose state is 'hidden' (never 'veryHidden'). Default false. */
  showHiddenSheets?: boolean | undefined;
  /** Locale for number formats. Default: the browser's. */
  locale?: string | undefined;
  /** File font name → CSS font-family list, merged over DEFAULT_FONT_MAP. */
  fonts?: Readonly<Record<string, string>> | undefined;
  /** Hyperlink schemes that may be opened. Default ['http', 'https', 'mailto']. */
  hyperlinkSchemes?: readonly string[] | undefined;
  /** Called before a link opens; return false to stop it. */
  onHyperlink?: ((link: { kind: 'external'; href: string } | { kind: 'internal'; sheet: number; ref: string }) => boolean | void) | undefined;
  onLoad?: ((result: { workbook: Workbook<CellInput>; warnings: ExcelWarning[] }) => void) | undefined;
  onError?: ((error: unknown) => void) | undefined;
  onWarning?: ((w: ExcelWarning) => void) | undefined;
  /** UI strings, merged over the English defaults. */
  labels?: Partial<ViewerLabels> | undefined;
  'aria-label'?: string | undefined;
  className?: string | undefined;
  style?: CSSProperties | undefined;
}

export interface XlsxViewerHandle {
  /** 'B12', "'Sheet 2'!B12" or a cell reference on the current sheet. */
  scrollTo(cell: CellRef | string, options?: { select?: boolean }): void;
  select(selection: Selection): void;
  copy(): Promise<void>;
  focus(): void;
  getWorkbook(): Workbook<CellInput> | null;
}

// ---------------------------------------------------------------------------
// Controlled-or-uncontrolled state

/** The value, a setter that reports the change, and a quiet setter for the inner state only (a load's reset). */
function useControllable<T>(value: T | undefined, initial: () => T, onChange: ((v: T) => void) | undefined): [T, (v: T) => void, (v: T) => void] {
  const [inner, setInner] = useState(initial);
  const current = value === undefined ? inner : value;
  const set = useCallback(
    (v: T) => {
      if (value === undefined) setInner(v);
      onChange?.(v);
    },
    [value, onChange],
  );
  return [current, set, setInner];
}

const browserLocale = (): string => (typeof navigator !== 'undefined' && navigator.language) || 'en-US';

function visibleSheets(wb: Workbook<CellInput> | null, showHidden: boolean): number[] {
  if (!wb) return [];
  return wb.sheets.flatMap((s, i) => ((s.state ?? 'visible') === 'visible' || (showHidden && s.state === 'hidden') ? [i] : []));
}

/** Whether a Date has a local time of day other than 00:00:00.000. */
const hasTimeOfDay = (d: Date): boolean => d.getHours() !== 0 || d.getMinutes() !== 0 || d.getSeconds() !== 0 || d.getMilliseconds() !== 0;

/** The value "as entered", for the formula bar (docs/ux.md §5.1). */
function enteredValue(model: CellInput, locale: string): string {
  if (model === null || model === undefined) return '';
  const cell: Cell = typeof model === 'object' && !(model instanceof Date) && !('error' in model) && !('richText' in model) ? (model as Cell) : { value: model as Cell['value'] };
  const v = cell.value;
  if (v === null || v === undefined) return '';
  const fmt = cell.style?.numFmt;
  if (typeof v === 'number' && fmt !== undefined && isDateFormat(fmt)) {
    const hasDate = v >= 1;
    const hasTime = v % 1 !== 0;
    return formatValue(v, hasDate && hasTime ? 22 : hasDate ? 14 : 'h:mm:ss', { locale }).text;
  }
  if (typeof v === 'number') return String(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (v instanceof Date) {
    // As the numeric branch: the date alone (format 14) unless there is a time of day (format 22).
    return formatValue(v, hasTimeOfDay(v) ? 22 : 14, { locale }).text;
  }
  if (typeof v === 'object' && 'error' in v) return v.error;
  if (typeof v === 'object' && 'richText' in v) return v.richText.map((r) => r.text).join('');
  return String(v);
}

/** A link to a sheet the viewer doesn't show reads as a link to no sheet: blocked, its sheet never named. */
function shownLink<L extends RenderHyperlink | undefined>(link: L, sheets: readonly number[]): L {
  return link?.kind === 'internal' && link.sheet !== null && !sheets.includes(link.sheet) ? { ...link, sheet: null } : link;
}

/** An internal link's target as people read it: "Second sheet, A1" (the sheet's name, then the cell or name). */
function internalTarget(link: RenderHyperlink, wb: Workbook<CellInput> | null): string {
  if (link.kind !== 'internal') return '';
  const name = link.sheet === null ? undefined : wb?.sheets[link.sheet]?.name;
  return name ? `${name}, ${link.ref}` : link.ref;
}

function hostOf(href: string): string {
  try {
    return new URL(href).host || href;
  } catch {
    return href;
  }
}

function parseTarget(target: string, wb: Workbook<CellInput>, current: number): { sheet: number; cell: CellRef } | null {
  const bang = target.lastIndexOf('!');
  let sheet = current;
  let ref = target;
  if (bang !== -1) {
    let name = target.slice(0, bang);
    if (name.startsWith("'") && name.endsWith("'")) name = name.slice(1, -1).replace(/''/g, "'");
    sheet = wb.sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase());
    ref = target.slice(bang + 1);
    if (sheet < 0) return null;
  }
  try {
    return { sheet, cell: decodeCell(ref.replace(/\$/g, '').split(':')[0]!) };
  } catch {
    return null;
  }
}

// ---------------------------------------------------------------------------
// The viewer

interface SheetMemory {
  selection: Selection;
  scroll: { top: number; left: number };
  zoom: number;
}

export const XlsxViewer: ForwardRefExoticComponent<XlsxViewerProps & RefAttributes<XlsxViewerHandle>> = forwardRef<XlsxViewerHandle, XlsxViewerProps>(
  function XlsxViewer(props, ref): ReactElement {
    const labels = useMemo<ViewerLabels>(() => ({ ...DEFAULT_LABELS, ...props.labels }), [props.labels]);
    const loaded = useWorkbook(props.source, { format: props.format, worker: props.worker, readOptions: props.readOptions, csvOptions: props.csvOptions });
    const wb = loaded.workbook;
    const idBase = `xv${useId().replace(/[^a-zA-Z0-9_-]/g, '')}`;
    const locale = props.locale ?? browserLocale();
    const sheets = useMemo(() => visibleSheets(wb, props.showHiddenSheets === true), [wb, props.showHiddenSheets]);

    // Report load results once per workbook.
    const reported = useRef<unknown>(null);
    useEffect(() => {
      if (loaded.status === 'ready' && wb && reported.current !== wb) {
        reported.current = wb;
        props.onLoad?.({ workbook: wb, warnings: loaded.warnings });
        for (const w of loaded.warnings) props.onWarning?.(w);
      }
      if (loaded.status === 'error' && reported.current !== loaded.error) {
        reported.current = loaded.error;
        props.onError?.(loaded.error);
      }
    }, [loaded.status, wb, loaded.warnings, loaded.error, props]);

    const initialSheet = (): number => {
      const want = props.defaultSheet ?? wb?.activeSheet ?? 0;
      return sheets.includes(want) ? want : (sheets[0] ?? 0);
    };
    const [sheet, setSheetRaw, setSheetQuiet] = useControllable(props.sheet, initialSheet, props.onSheetChange);
    // A new workbook resets an uncontrolled sheet choice, without reporting it: onLoad reports the load.
    const lastWb = useRef(wb);
    // The sheet a load's reset is moving to: until it is shown, the view's reset stays quiet too.
    const loadSheet = useRef<number | null>(null);
    useEffect(() => {
      if (lastWb.current !== wb) {
        lastWb.current = wb;
        memory.current.clear();
        if (props.sheet === undefined && wb) {
          loadSheet.current = initialSheet();
          setSheetQuiet(loadSheet.current);
        }
      }
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [wb]);
    const sheetIndex = wb && sheets.includes(sheet) ? sheet : (sheets[0] ?? 0);

    const schemesKey = (props.hyperlinkSchemes ?? []).join(',');
    // Empty rows and columns after the used range: at least 50 rows and 30 columns (about 1,000 x 2,000 px at 100 %,
    // so most viewers never rebuild), and enough default-size rows and columns to fill the viewport at the current
    // zoom, so small sheets don't end inside the viewer (#17). It only grows, in steps of 10, so resizing doesn't
    // rebuild the sheet on every frame.
    const [viewSize, setViewSize] = useState({ width: 0, height: 0 });
    const [margin, setMargin] = useState({ rows: 50, cols: 30 });
    const built = useRef<{ rs: RenderSheet; wb: Workbook<CellInput> } | null>(null);
    const rs: RenderSheet | null = useMemo(
      () => {
        if (!wb || !wb.sheets[sheetIndex]) return null;
        const next = createRenderSheet(wb, sheetIndex, { format: formatCell, locale, hyperlinkSchemes: props.hyperlinkSchemes, margin });
        // A rebuild of the same sheet (a larger margin, another locale) keeps the rows auto-fit so far, so the view doesn't move.
        const prev = built.current;
        if (prev && prev.wb === wb && prev.rs.sheet === sheetIndex) {
          const rows = Math.min(sheetExtent(prev.rs).rows, sheetExtent(next).rows);
          const heights: Array<[number, number]> = [];
          for (let r = 0; r < rows; r++) {
            const h = rowHeight(prev.rs, r);
            if (h !== rowHeight(next, r)) heights.push([r, h]);
          }
          if (heights.length) setRowHeights(next, heights);
        }
        built.current = { rs: next, wb };
        return next;
      },
      // eslint-disable-next-line react-hooks/exhaustive-deps
      [wb, sheetIndex, locale, schemesKey, margin],
    );
    const settings = useMemo(() => (rs ? sheetSettings(rs) : null), [rs]);

    const memory = useRef(new Map<number, SheetMemory>());
    const initialSelection = (): Selection => {
      if (props.defaultSelection) return props.defaultSelection;
      if (!settings) return single({ row: 0, col: 0 });
      const a = settings.activeCell;
      return settings.selection ? { ranges: [settings.selection], active: a } : single(a);
    };
    const [selection, setSelectionRaw, setSelectionQuiet] = useControllable(props.selection, initialSelection, props.onSelectionChange);
    const [zoom, setZoomRaw, setZoomQuiet] = useControllable(props.zoom, () => props.defaultZoom ?? settings?.zoom ?? 100, props.onZoomChange);
    const clampZoom = (n: number): number => Math.min(400, Math.max(10, Math.round(n)));
    const setZoom = useCallback((n: number) => setZoomRaw(clampZoom(n)), [setZoomRaw]);
    useEffect(() => {
      if (!wb || !wb.sheets[sheetIndex] || viewSize.height === 0) return;
      const sh = wb.sheets[sheetIndex]!;
      const z = zoom / 100;
      const rowPx = ((sh.defaultRowHeight ?? 15) * 96) / 72;
      const colPx = Math.max(8, (sh.defaultColWidth ?? 8.43) * 7 + 5);
      const step = (n: number): number => Math.ceil(n / 10) * 10;
      const rows = step(viewSize.height / (rowPx * z) + 1);
      const cols = step(viewSize.width / (colPx * z) + 1);
      setMargin((m) => (rows > m.rows || cols > m.cols ? { rows: Math.max(m.rows, rows), cols: Math.max(m.cols, cols) } : m));
    }, [wb, sheetIndex, viewSize, zoom]);
    const setSelection = useCallback((s: Selection) => (equalSelection(s, selection) ? undefined : setSelectionRaw(s)), [selection, setSelectionRaw]);

    // Remember each sheet's view; restore it when the sheet comes back.
    const scrollPos = useRef({ top: 0, left: 0 });
    const lastRs = useRef<RenderSheet | null>(null);
    const lastRsWb = useRef<Workbook<CellInput> | null>(null);
    // Where a link or scrollTo on another sheet lands: applied when that sheet is shown, instead of its saved selection.
    const pending = useRef<{ sheet: number; selection: Selection } | null>(null);
    useEffect(() => {
      if (!rs || lastRs.current === rs) return;
      const prev = lastRs.current;
      const sameSheet = prev !== null && prev.sheet === rs.sheet && lastRsWb.current === wb;
      // The first sheet of a workbook, and the sheets shown until a load's reset is done, are set without callbacks.
      const load = prev === null || lastRsWb.current !== wb || loadSheet.current !== null;
      if (loadSheet.current === rs.sheet) loadSheet.current = null;
      lastRs.current = rs;
      lastRsWb.current = wb;
      // The same sheet rebuilt (margin, locale): keep the selection, zoom and scroll as they are.
      if (sameSheet) return;
      const target = !load && pending.current?.sheet === rs.sheet ? pending.current.selection : null;
      pending.current = null;
      if (prev && !load && prev.name !== undefined) memory.current.set(prev.sheet, { selection, scroll: scrollPos.current, zoom });
      const saved = memory.current.get(rs.sheet);
      if (target) setSelectionRaw(target);
      else if (props.selection === undefined) (load ? setSelectionQuiet : setSelectionRaw)(saved?.selection ?? initialSelection());
      if (props.zoom === undefined) (load ? setZoomQuiet : setZoomRaw)(saved?.zoom ?? props.defaultZoom ?? sheetSettings(rs).zoom);
      scrollPos.current = saved?.scroll ?? { top: 0, left: 0 };
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [rs]);
    // A pending target only belongs to the sheet change its own jump caused: if the render that follows the jump
    // doesn't show that sheet (a controlled `sheet` the app didn't change), it is dropped, so a later change can't land on it.
    const [jumps, setJumps] = useState(0);
    useEffect(() => {
      if (pending.current && pending.current.sheet !== rs?.sheet) pending.current = null;
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [jumps]);

    const grid = useRef<GridHandle>(null);
    const [announce, setAnnounce] = useState('');
    const [hint, setHint] = useState<string | null>(null);
    const [shortcutsOpen, setShortcutsOpen] = useState(false);
    const [noticeOpen, setNoticeOpen] = useState(true);
    const findHinted = useRef(false);

    const changeSheet = useCallback(
      (index: number) => {
        if (!wb || index === sheetIndex || !sheets.includes(index)) return;
        pending.current = null;
        setSheetRaw(index);
        setAnnounce(labels.sheet(wb.sheets[index]!.name));
      },
      [wb, sheets, sheetIndex, setSheetRaw, labels],
    );
    // Selects a cell (or only scrolls to it) on a shown sheet; on another sheet, the selection lands once it is shown.
    const jumpTo = useCallback(
      (target: number, cell: CellRef, select: boolean) => {
        if (!sheets.includes(target)) return;
        if (target === sheetIndex) {
          if (select) setSelectionRaw(single(cell));
        } else {
          changeSheet(target);
          if (select) {
            pending.current = { sheet: target, selection: single(cell) };
            setJumps((n) => n + 1);
          }
        }
        requestAnimationFrame(() => grid.current?.scrollToCell(cell));
      },
      [sheets, sheetIndex, changeSheet, setSelectionRaw],
    );
    const sheetStep = useCallback(
      (delta: 1 | -1) => {
        const i = sheets.indexOf(sheetIndex);
        const next = sheets[i + delta];
        if (next !== undefined) {
          changeSheet(next);
          requestAnimationFrame(() => grid.current?.focusActive());
        }
      },
      [sheets, sheetIndex, changeSheet],
    );

    // The sheet's autofilter range (issue #19), for its read-only header buttons.
    const autoFilterRef = wb?.sheets[sheetIndex]?.autoFilter;
    const autoFilter = useMemo(() => {
      if (!autoFilterRef) return undefined;
      try {
        const ref = autoFilterRef.replace(/\$/g, '');
        return ref.includes(':') ? decodeRange(ref) : { start: decodeCell(ref), end: decodeCell(ref) };
      } catch {
        return undefined;
      }
    }, [autoFilterRef]);

    // The active cell, its model cell and its render cell.
    const activeModel = wb && rs ? wb.sheets[sheetIndex]?.rows[selection.active.row]?.[selection.active.col] : undefined;
    const activeCell = rs ? renderCell(rs, selection.active.row, selection.active.col) : null;
    const link: RenderHyperlink | undefined = shownLink(activeCell?.hyperlink, sheets);

    const openLink = useCallback(() => {
      if (!link || !wb) return;
      if (link.kind === 'external') {
        if (!link.allowed) return;
        if (props.onHyperlink?.({ kind: 'external', href: link.href }) === false) return;
        window.open(link.href, '_blank', 'noopener,noreferrer');
      } else if (link.sheet !== null) {
        if (props.onHyperlink?.({ kind: 'internal', sheet: link.sheet, ref: link.ref }) === false) return;
        const target = parseTarget(link.ref, wb, link.sheet);
        if (!target) return;
        jumpTo(target.sheet, target.cell, true);
        requestAnimationFrame(() => grid.current?.focusActive());
      }
    }, [link, wb, props, jumpTo]);

    // Copy: TSV + HTML of the last range (docs/api.md §5.8.4 of javascript-excel; docs/ux.md §3.3).
    const lastCopy = useRef(0);
    const copy = useCallback(
      async (event: ClipboardEvent | null): Promise<void> => {
        if (!rs) return;
        const range = selection.ranges[selection.ranges.length - 1]!;
        const n = cellCount(range);
        if (n > COPY_LIMIT) {
          setHint(labels.copyTooLarge(n, COPY_LIMIT));
          return;
        }
        const text = rangeAsTsv(rs, range);
        const html = rangeAsHtml(rs, range);
        if (event?.clipboardData) {
          event.clipboardData.setData('text/plain', text);
          event.clipboardData.setData('text/html', html);
          event.preventDefault();
        } else if (Date.now() - lastCopy.current > 200 && typeof navigator !== 'undefined' && navigator.clipboard) {
          lastCopy.current = Date.now();
          try {
            if (typeof ClipboardItem !== 'undefined' && navigator.clipboard.write) {
              await navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob([text], { type: 'text/plain' }), 'text/html': new Blob([html], { type: 'text/html' }) })]);
            } else await navigator.clipboard.writeText(text);
          } catch {
            return; // The copy event (if it fires) still fills the clipboard.
          }
        }
        setAnnounce(labels.copied(n));
        setHint(labels.copied(n));
      },
      [rs, selection, labels],
    );

    useImperativeHandle(
      ref,
      () => ({
        scrollTo(target, options) {
          if (!wb) return;
          let at: { sheet: number; cell: CellRef } | null;
          if (typeof target === 'string') at = parseTarget(target, wb, sheetIndex);
          else at = { sheet: sheetIndex, cell: target };
          if (at) jumpTo(at.sheet, at.cell, options?.select !== false);
        },
        select: (s) => setSelectionRaw(s),
        copy: () => copy(null),
        focus: () => grid.current?.focusActive(),
        getWorkbook: () => wb,
      }),
      [wb, sheetIndex, jumpTo, setSelectionRaw, copy],
    );

    // Debounced status-bar announcement, so arrowing through cells doesn't flood screen readers.
    const stats = useMemo(() => {
      if (!rs) return null;
      if (selection.ranges.length === 1 && cellCount(selection.ranges[0]!) === 1) return null;
      let count = 0;
      let numeric = 0;
      let sum = 0;
      let truncated = false;
      let budget = STATS_LIMIT;
      for (const r of selection.ranges) {
        const s = rangeStats(rs, r, budget);
        count += s.count;
        numeric += s.numericCount;
        sum += s.sum;
        budget -= cellCount(r);
        if (s.truncated || budget <= 0) {
          truncated = true;
          break;
        }
      }
      return { count, numeric, sum, truncated, cells: selection.ranges.reduce((n, r) => n + cellCount(r), 0) };
    }, [rs, selection]);
    const numFmt = typeof activeModel === 'object' && activeModel !== null && !(activeModel instanceof Date) && 'style' in activeModel ? (activeModel as Cell).style?.numFmt : undefined;
    const fmtNumber = (n: number): string => formatValue(n, numFmt && !isDateFormat(numFmt) ? numFmt : undefined, { locale }).text;
    const summary = stats
      ? stats.truncated
        ? labels.tooManyForSum(STATS_LIMIT)
        : [labels.cells(stats.count), ...(stats.numeric ? [labels.sum(fmtNumber(stats.sum)), labels.average(fmtNumber(stats.sum / stats.numeric))] : [])].join(' · ')
      : '';
    useEffect(() => {
      if (!summary) return undefined;
      const t = setTimeout(() => setAnnounce(summary), 600);
      return () => clearTimeout(t);
    }, [summary]);
    useEffect(() => {
      if (!hint) return undefined;
      const t = setTimeout(() => setHint(null), 4000);
      return () => clearTimeout(t);
    }, [hint]);

    // An internal link's hover text, as the chip names it.
    const linkTarget = useCallback((h: RenderHyperlink) => internalTarget(shownLink(h, sheets), wb), [sheets, wb]);

    // Description of the active cell for screen readers: its formula and link.
    const description = [
      activeCell?.formula ? `${labels.formula}: ${activeCell.formula}` : '',
      activeCell?.noCachedValue ? labels.notCalculated : '',
      link ? (link.kind === 'external' ? (link.allowed ? labels.linkTo(hostOf(link.href)) : labels.linkBlocked) : link.sheet === null ? labels.linkBlocked : labels.linkTo(internalTarget(link, wb))) : '',
    ]
      .filter(Boolean)
      .join('. ');

    const notices = loaded.warnings.filter((w) => w.code === 'UNSUPPORTED_PART');
    const rootStyle: CSSProperties = { ...props.style };
    const showFormulaBar = props.showFormulaBar !== false;
    const showTabs = props.showSheetTabs !== false;
    const showStatus = props.showStatusBar !== false;

    let body: ReactElement;
    if (loaded.status === 'loading') {
      const pct = Math.round((loaded.progress?.ratio ?? 0) * 100);
      body = (
        <div className="xv-state" aria-busy="true">
          <p>{labels.loading(loaded.fileName)}</p>
          <div role="progressbar" aria-valuemin={0} aria-valuemax={100} aria-valuenow={pct} aria-label={labels.loading(loaded.fileName)} className="xv-progress">
            <div className="xv-progress-bar" style={{ width: `${pct}%` }} />
          </div>
          <button type="button" className="xv-button" onClick={loaded.abort}>
            {labels.cancel}
          </button>
        </div>
      );
    } else if (loaded.status === 'error') {
      const { message, code } = errorMessage(loaded.error, labels);
      body = (
        <div className="xv-state" role="alert">
          <p className="xv-error">{message}</p>
          {loaded.fileName ? <p className="xv-muted">{loaded.fileName}</p> : null}
          {code ? (
            <details>
              <summary>{labels.details}</summary>
              <code>{code}</code>
            </details>
          ) : null}
        </div>
      );
    } else if (!wb || !rs || !settings) {
      body = (
        <div className="xv-state">
          <p className="xv-muted">{labels.noWorkbook}</p>
        </div>
      );
    } else {
      body = (
        <Grid
          key={rs.sheet}
          ref={grid}
          rs={rs}
          settings={settings}
          zoom={zoom}
          selection={selection}
          onSelectionChange={setSelection}
          showGridLines={props.showGridLines ?? settings.showGridLines}
          showHeaders={props.showHeaders ?? settings.showHeaders}
          labels={labels}
          fonts={props.fonts}
          autoFilter={autoFilter}
          idBase={`${idBase}-${rs.sheet}`}
          activeDescription={description}
          linkTarget={linkTarget}
          onSheetStep={sheetStep}
          onCopy={(e) => void copy(e)}
          onOpenLink={openLink}
          onShortcuts={() => setShortcutsOpen(true)}
          onFindKey={() => {
            if (!findHinted.current) {
              findHinted.current = true;
              setHint(labels.findHint);
            }
          }}
          // A rebuild of the same sheet keeps the scroll position the grid already has.
          initialScroll={lastRs.current && lastRs.current !== rs && lastRs.current.sheet === rs.sheet && lastRsWb.current === wb ? undefined : memory.current.get(rs.sheet)?.scroll}
          onViewportChange={setViewSize}
          onScrollChange={(p) => {
            scrollPos.current = p;
          }}
          overlay={(g) =>
            link ? (
              <LinkChip link={link} target={link.kind === 'internal' ? internalTarget(link, wb) : ''} asButton={props.onHyperlink !== undefined} labels={labels} geometry={g} onOpen={openLink} onClose={() => grid.current?.focusActive()} />
            ) : null
          }
        />
      );
    }

    return (
      <div className={`xv-viewer${props.className ? ` ${props.className}` : ''}`} role="region" aria-label={props['aria-label'] ?? loaded.fileName ?? labels.viewer} style={rootStyle}>
        {showFormulaBar && rs && wb ? (
          <FormulaBar
            labels={labels}
            address={address(selection.active)}
            formula={activeCell?.formula ? (activeCell.arrayFormula ? `{${activeCell.formula}}` : activeCell.formula) : null}
            value={activeCell?.formula ? null : enteredValue(activeModel, locale)}
            result={activeCell?.formula ? (activeCell.noCachedValue ? labels.result(labels.notCalculated) : labels.result(activeCell.text)) : null}
          />
        ) : null}
        {notices.length && noticeOpen ? <Notices warnings={notices} labels={labels} onDismiss={() => setNoticeOpen(false)} /> : null}
        <div className="xv-body-area">{body}</div>
        {showTabs && wb && sheets.length ? <SheetTabs wb={wb} sheets={sheets} current={sheetIndex} labels={labels} onChange={changeSheet} /> : null}
        {showStatus && rs ? (
          <div className="xv-status">
            <span className="xv-status-text">{hint ?? summary}</span>
            <span className="xv-status-tools">
              <button type="button" className="xv-button xv-icon-button" aria-label={labels.zoomOut} onClick={() => setZoom([...ZOOM_STEPS].reverse().find((s) => s < zoom) ?? 10)}>
                <Icon kind="minus" />
              </button>
              <select
                className="xv-zoom"
                name="xv-zoom"
                aria-label={labels.zoom}
                value={ZOOM_STEPS.includes(zoom) ? String(zoom) : 'custom'}
                onChange={(e) => {
                  const v = e.target.value;
                  if (v === 'fit' && rs) {
                    const width = grid.current?.viewport().width ?? 800;
                    const used = colLeft(rs, lastUsedCell(rs).col + 1);
                    setZoom((width / Math.max(1, used)) * 100);
                  } else if (v !== 'custom') setZoom(Number(v));
                }}
              >
                {ZOOM_STEPS.includes(zoom) ? null : <option value="custom">{zoom} %</option>}
                {ZOOM_STEPS.map((s) => (
                  <option key={s} value={s}>
                    {s} %
                  </option>
                ))}
                <option value="fit">{labels.fitWidth}</option>
              </select>
              <button type="button" className="xv-button xv-icon-button" aria-label={labels.zoomIn} onClick={() => setZoom(ZOOM_STEPS.find((s) => s > zoom) ?? 400)}>
                <Icon kind="plus" />
              </button>
              <button type="button" className="xv-button xv-icon-button" aria-label={labels.shortcuts} onClick={() => setShortcutsOpen(true)}>
                ?
              </button>
            </span>
          </div>
        ) : null}
        <div className="xv-visually-hidden" role="status" aria-live="polite">
          {announce}
        </div>
        {shortcutsOpen ? <Shortcuts labels={labels} onClose={() => { setShortcutsOpen(false); grid.current?.focusActive(); }} /> : null}
      </div>
    );
  },
);

// ---------------------------------------------------------------------------
// Parts

function Icon({ kind }: { kind: 'minus' | 'plus' | 'left' | 'right' }): ReactElement {
  // Simple geometric icons drawn for this project (docs/ux.md §8.2).
  const d = { minus: 'M4 8h8', plus: 'M4 8h8M8 4v8', left: 'M10 3 5 8l5 5', right: 'M6 3l5 5-5 5' }[kind];
  return (
    <svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true" focusable="false">
      <path d={d} fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function FormulaBar(p: { labels: ViewerLabels; address: string; formula: string | null; value: string | null; result: string | null }): ReactElement {
  const isFormula = p.formula !== null;
  return (
    <div className="xv-formula-bar">
      <input className="xv-address" name="xv-address" readOnly value={p.address} aria-label={p.labels.cellAddress} />
      <span className="xv-equals" aria-hidden="true">
        =
      </span>
      <div className="xv-formula-field">
        <textarea name="xv-formula" className={`xv-formula${isFormula ? ' xv-mono' : ''}`} readOnly rows={1} value={isFormula ? p.formula! : (p.value ?? '')} aria-label={isFormula ? p.labels.formula : p.labels.value} />
        {p.result !== null ? <div className="xv-result">{p.result}</div> : null}
      </div>
    </div>
  );
}

function Notices(p: { warnings: ExcelWarning[]; labels: ViewerLabels; onDismiss: () => void }): ReactElement {
  const lines = [...new Set(p.warnings.map((w) => (/VBA|macro/i.test(w.message) ? p.labels.macrosNotRun : w.message)))];
  return (
    <div className="xv-notice" role="region" aria-label={p.labels.notShownTitle}>
      <div>
        <strong>{p.labels.notShownTitle}.</strong> {p.labels.notShownSummary}
        <details>
          <summary>{p.labels.details}</summary>
          <ul>
            {lines.map((l) => (
              <li key={l}>{l}</li>
            ))}
          </ul>
        </details>
      </div>
      <button type="button" className="xv-button" onClick={p.onDismiss}>
        {p.labels.dismiss}
      </button>
    </div>
  );
}

function LinkChip(p: { link: RenderHyperlink; target: string; asButton: boolean; labels: ViewerLabels; geometry: { x: number; y: number; width: number; height: number }; onOpen: () => void; onClose: () => void }): ReactElement {
  const style: CSSProperties = { insetInlineStart: p.geometry.x, top: p.geometry.y + p.geometry.height + 2 };
  const onKeyDown = (e: ReactKeyboardEvent): void => {
    if (e.key === 'Escape') {
      e.preventDefault();
      p.onClose();
    }
  };
  if (p.link.kind === 'external' && !p.link.allowed) {
    return (
      <div className="xv-link-chip xv-link-blocked" style={style}>
        {p.labels.linkBlocked}
      </div>
    );
  }
  if (p.link.kind === 'external') {
    const host = hostOf(p.link.href);
    const i = p.link.href.indexOf(host);
    return (
      <div className="xv-link-chip" style={style} onKeyDown={onKeyDown}>
        <span className="xv-link-url">
          {i >= 0 ? (
            <>
              {p.link.href.slice(0, i)}
              <strong>{host}</strong>
              {p.link.href.slice(i + host.length)}
            </>
          ) : (
            p.link.href
          )}
        </span>
        {p.asButton ? (
          // The app decides in onHyperlink: no href, so no middle click, context menu or drag opens it around that.
          <button type="button" className="xv-button" onClick={p.onOpen}>
            {p.labels.linkOpen}
          </button>
        ) : (
          <a
            className="xv-button"
            href={p.link.href}
            target="_blank"
            rel="noopener noreferrer"
            onClick={(e) => {
              e.preventDefault();
              p.onOpen();
            }}
            onAuxClick={(e) => {
              if (e.button !== 1) return;
              e.preventDefault();
              p.onOpen();
            }}
          >
            {p.labels.linkOpen}
          </a>
        )}
      </div>
    );
  }
  return (
    <div className="xv-link-chip" style={style} onKeyDown={onKeyDown}>
      <button type="button" className="xv-button" disabled={p.link.sheet === null} onClick={p.onOpen}>
        {p.link.sheet === null ? p.labels.linkBlocked : p.labels.linkGoTo(p.target)}
      </button>
    </div>
  );
}

function SheetTabs(p: { wb: Workbook<CellInput>; sheets: number[]; current: number; labels: ViewerLabels; onChange: (i: number) => void }): ReactElement {
  const [focused, setFocused] = useState(p.current);
  const strip = useRef<HTMLDivElement>(null);
  useEffect(() => setFocused(p.current), [p.current]);
  const onKeyDown = (e: ReactKeyboardEvent): void => {
    const i = p.sheets.indexOf(focused);
    let next: number | undefined;
    if (e.key === 'ArrowRight') next = p.sheets[Math.min(p.sheets.length - 1, i + 1)];
    else if (e.key === 'ArrowLeft') next = p.sheets[Math.max(0, i - 1)];
    else if (e.key === 'Home') next = p.sheets[0];
    else if (e.key === 'End') next = p.sheets[p.sheets.length - 1];
    else if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      p.onChange(focused);
      return;
    } else return;
    e.preventDefault();
    if (next !== undefined) {
      setFocused(next);
      strip.current?.querySelector<HTMLElement>(`[data-sheet="${next}"]`)?.focus();
    }
  };
  return (
    <div className="xv-tabs">
      <button type="button" className="xv-button xv-icon-button" aria-label={p.labels.scrollTabsBack} onClick={() => strip.current?.scrollBy({ left: -200 })}>
        <Icon kind="left" />
      </button>
      <button type="button" className="xv-button xv-icon-button" aria-label={p.labels.scrollTabsForward} onClick={() => strip.current?.scrollBy({ left: 200 })}>
        <Icon kind="right" />
      </button>
      <div className="xv-tablist" role="tablist" aria-label={p.labels.sheets} ref={strip} onKeyDown={onKeyDown}>
        {p.sheets.map((i) => {
          const s = p.wb.sheets[i]!;
          const color = s.tabColor ? tabColor(s.tabColor) : null;
          return (
            <button
              key={i}
              type="button"
              role="tab"
              data-sheet={i}
              aria-selected={i === p.current}
              tabIndex={i === focused ? 0 : -1}
              className="xv-tab"
              onClick={() => p.onChange(i)}
            >
              {color ? <span className="xv-tab-color" style={{ backgroundColor: color }} aria-hidden="true" /> : null}
              {s.name}
              {s.state === 'hidden' ? ` ${p.labels.hiddenSheet}` : ''}
            </button>
          );
        })}
      </div>
      {p.sheets.length > 1 ? (
        <select className="xv-all-sheets" name="xv-sheet" aria-label={p.labels.allSheets} value={String(p.current)} onChange={(e) => p.onChange(Number(e.target.value))}>
          {p.sheets.map((i) => (
            <option key={i} value={i}>
              {p.wb.sheets[i]!.name}
              {p.wb.sheets[i]!.state === 'hidden' ? ` ${p.labels.hiddenSheet}` : ''}
            </option>
          ))}
        </select>
      ) : null}
    </div>
  );
}

function tabColor(c: NonNullable<Workbook['sheets'][number]['tabColor']>): string | null {
  const s = typeof c === 'string' ? c : 'rgb' in c ? c.rgb : null;
  if (!s) return null;
  const hex = s.replace(/^#/, '');
  return /^[0-9a-f]{6}$/i.test(hex) ? `#${hex}` : /^[0-9a-f]{8}$/i.test(hex) ? `#${hex.slice(2)}` : null;
}

function Shortcuts(p: { labels: ViewerLabels; onClose: () => void }): ReactElement {
  const close = useRef<HTMLButtonElement>(null);
  const titleId = useId();
  useEffect(() => close.current?.focus(), []);
  return (
    <div
      className="xv-dialog-backdrop"
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.preventDefault();
          p.onClose();
        }
      }}
    >
      <div className="xv-dialog" role="dialog" aria-modal="true" aria-labelledby={titleId}>
        <h2 id={titleId}>{p.labels.shortcuts}</h2>
        <table>
          <tbody>
            {p.labels.shortcutList.map(([k, a]) => (
              <tr key={k}>
                <th scope="row">
                  <kbd>{k}</kbd>
                </th>
                <td>{a}</td>
              </tr>
            ))}
          </tbody>
        </table>
        <button ref={close} type="button" className="xv-button" onClick={p.onClose}>
          {p.labels.close}
        </button>
      </div>
    </div>
  );
}
