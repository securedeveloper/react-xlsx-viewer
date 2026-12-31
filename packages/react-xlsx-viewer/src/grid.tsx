// The virtualised, accessible sheet grid (docs/api.md §7, docs/ux.md §2–3).
// One scroll container; a role="grid" with row groups: the sticky top group
// holds the column headers and frozen rows, the body group the scrolling rows.
// Rows are flex rows, so frozen columns and row headers can be position:
// sticky. Only the visible window (plus overscan, the active cell and merge
// anchors reaching into the window) is rendered.
import {
  forwardRef,
  memo,
  useCallback,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type CSSProperties,
  type ForwardRefExoticComponent,
  type RefAttributes,
  type KeyboardEvent as ReactKeyboardEvent,
  type PointerEvent as ReactPointerEvent,
  type ReactElement,
  type ReactNode,
} from 'react';
import {
  colAt,
  colLeft,
  colWidth,
  edge,
  hasStoredRowHeight,
  isColHidden,
  isRowHidden,
  lastUsedCell,
  mergeAt,
  renderCell,
  rowAt,
  rowHeight,
  rowTop,
  setRowHeights,
  sheetExtent,
  step,
  type CellRef,
  type RangeRef,
  type RenderBorder,
  type RenderCell,
  type RenderDirection,
  type RenderSheet,
  type SheetSettings,
} from 'javascript-excel/render';
import { fontStack, numberMetrics } from './fonts';
import type { ViewerLabels } from './labels';
import { fileFontWidth, textWidth } from './measure';
import { cellCount, colName, contains, extendTo, focusOf, rangeOf, single, type Selection } from './selection';

const useIsoLayoutEffect = typeof window === 'undefined' ? useEffect : useLayoutEffect;

/** Rows and columns rendered beyond the viewport on each side. Set from the Performance harness (docs/api.md §9). */
export const OVERSCAN = { rows: 6, cols: 3 } as const;
/** Cells read, per rendered row, to the left of the window for text that spills into it (docs/ux.md §2). */
export const SPILL_LOOKBACK = 64;
/** Test hook: called for each cell the spill look-back reads. */
export const spillProbe: { read?: ((row: number) => void) | undefined } = {};
const HEADER_H = 20;

export interface GridHandle {
  focusActive(): void;
  scrollToCell(cell: CellRef): void;
  viewport(): { width: number; height: number };
}

export interface GridProps {
  rs: RenderSheet;
  settings: SheetSettings;
  zoom: number;
  selection: Selection;
  onSelectionChange: (s: Selection) => void;
  showGridLines: boolean;
  showHeaders: boolean;
  labels: ViewerLabels;
  fonts?: Readonly<Record<string, string>> | undefined;
  /** The sheet's autofilter range: its first row shows (read-only) filter buttons. */
  autoFilter?: RangeRef | undefined;
  idBase: string;
  /** Describes the active cell for screen readers (formula, link), rendered off screen. */
  activeDescription: string;
  onSheetStep: (delta: 1 | -1) => void;
  onCopy: (event: ClipboardEvent | null) => void;
  onOpenLink: () => void;
  onShortcuts: () => void;
  onFindKey: () => void;
  /** Extra content positioned in the scroll area, after the grid (the link chip). */
  overlay?: ((geometry: { x: number; y: number; width: number; height: number }) => ReactNode) | undefined;
  initialScroll?: { top: number; left: number } | undefined;
  /** The scroll area's size in CSS px, when it changes. */
  onViewportChange?: ((size: { width: number; height: number }) => void) | undefined;
  onScrollChange?: ((pos: { top: number; left: number }) => void) | undefined;
}

// ---------------------------------------------------------------------------
// Cell styles

const BORDER_CSS: Record<string, string> = {
  hair: '1px dotted', dotted: '1px dotted', dashDotDot: '1px dashed', dashDot: '1px dashed', dashed: '1px dashed', thin: '1px solid',
  mediumDashDotDot: '2px dashed', slantDashDot: '2px dashed', mediumDashDot: '2px dashed', mediumDashed: '2px dashed', medium: '2px solid',
  double: '3px double', thick: '3px solid',
};
const borderCss = (b: RenderBorder | undefined): string | undefined => (b ? `${BORDER_CSS[b.style] ?? '1px solid'} ${b.color}` : undefined);
/** SVG stroke for a diagonal border: width and dash pattern from the border style. */
function strokeOf(b: RenderBorder): { stroke: string; strokeWidth: number; strokeDasharray?: string } {
  const css = BORDER_CSS[b.style] ?? '1px solid';
  const width = Number.parseInt(css, 10) || 1;
  const dash = css.includes('dotted') ? '1 2' : css.includes('dashed') ? '4 2' : undefined;
  return dash ? { stroke: b.color, strokeWidth: width, strokeDasharray: dash } : { stroke: b.color, strokeWidth: width };
}

function backgroundCss(cell: RenderCell): CSSProperties {
  const bg = cell.style.background;
  if (bg.kind === 'solid') return { backgroundColor: bg.color };
  if (bg.kind === 'pattern') return patternCss(bg.pattern, bg.fg, bg.bg);
  if (bg.kind === 'gradient') {
    const stops = bg.stops.map((s) => `${s.color} ${Math.round(s.position * 100)}%`).join(', ');
    return { backgroundImage: bg.gradient === 'path' ? `radial-gradient(${stops})` : `linear-gradient(${bg.degree + 90}deg, ${stops})` };
  }
  return {};
}

/**
 * The 18 pattern fills as CSS gradients: stripes, grids, trellises and dot densities that look like
 * Excel's patterns at 100 % (approximations; no url(), so no img-src is needed under a strict CSP).
 */
export function patternCss(pattern: string, fg: string, bg: string): CSSProperties {
  // Straight stripes repeat every 4px; diagonal ones every 2√2px along the gradient, i.e. every 4px across, so they stay on the pixel grid.
  const stripes = (deg: number, w: number): string => {
    const diagonal = deg % 90 !== 0;
    const period = diagonal ? 2.83 : 4;
    const width = diagonal ? w * 0.71 : w;
    return `repeating-linear-gradient(${deg}deg, ${fg} 0 ${width}px, transparent ${width}px ${period}px)`;
  };
  const dots = (pct: number, size: number): { backgroundImage: string; backgroundSize: string } => ({
    backgroundImage: `radial-gradient(${fg} ${pct}%, transparent ${pct + 1}%)`,
    backgroundSize: `${size}px ${size}px`,
  });
  switch (pattern) {
    case 'darkHorizontal': return { backgroundColor: bg, backgroundImage: stripes(0, 2) };
    case 'lightHorizontal': return { backgroundColor: bg, backgroundImage: stripes(0, 1) };
    case 'darkVertical': return { backgroundColor: bg, backgroundImage: stripes(90, 2) };
    case 'lightVertical': return { backgroundColor: bg, backgroundImage: stripes(90, 1) };
    case 'darkDown': return { backgroundColor: bg, backgroundImage: stripes(45, 2) };
    case 'lightDown': return { backgroundColor: bg, backgroundImage: stripes(45, 1) };
    case 'darkUp': return { backgroundColor: bg, backgroundImage: stripes(-45, 2) };
    case 'lightUp': return { backgroundColor: bg, backgroundImage: stripes(-45, 1) };
    case 'darkGrid': return { backgroundColor: bg, backgroundImage: `${stripes(0, 2)}, ${stripes(90, 2)}` };
    case 'lightGrid': return { backgroundColor: bg, backgroundImage: `${stripes(0, 1)}, ${stripes(90, 1)}` };
    case 'darkTrellis': return { backgroundColor: bg, backgroundImage: `${stripes(45, 2)}, ${stripes(-45, 2)}` };
    case 'lightTrellis': return { backgroundColor: bg, backgroundImage: `${stripes(45, 1)}, ${stripes(-45, 1)}` };
    case 'darkGray': return { backgroundColor: fg, ...dots(30, 3), backgroundImage: `radial-gradient(${bg} 30%, transparent 31%)` }; // 75 %: background dots on foreground
    case 'mediumGray': return { backgroundColor: bg, ...dots(45, 3) }; // 50 %
    case 'lightGray': return { backgroundColor: bg, ...dots(30, 3) }; // 25 %
    case 'gray125': return { backgroundColor: bg, ...dots(25, 4) }; // 12.5 %
    case 'gray0625': return { backgroundColor: bg, ...dots(20, 6) }; // 6.25 %
    default: return { backgroundColor: bg };
  }
}

/** A link cell's hover text: the file's tooltip, else where it goes (Excel shows the address on hover). */
function linkTitle(cell: RenderCell | null): string | undefined {
  const h = cell?.hyperlink;
  if (!h) return undefined;
  if (h.tooltip) return h.tooltip;
  return h.kind === 'external' ? h.href : h.ref;
}

/** Text that may spill into empty neighbours: unwrapped, not shrunk, not merged, general- or left-aligned text. */
function spills(cell: RenderCell): boolean {
  const a = cell.style.align;
  return !cell.merge && !a.wrap && !a.shrink && (cell.type === 'string' || cell.type === 'richText') && cell.align === 'left' && a.direction !== 'rtl' && (a.horizontal === 'general' || a.horizontal === 'left');
}

/**
 * The part of a merge on the other side of a freeze line: the anchor's fill and outer borders, without its
 * content. `below` and `right` say which lines it is past (its top or left edge is then inside the merge).
 */
function continuationOf(cell: RenderCell, below: boolean, right: boolean): RenderCell {
  const { diagonalUp: _up, diagonalDown: _down, ...border } = cell.style.border;
  const edges: RenderCell['edges'] = {};
  if (!below && cell.edges.top) edges.top = cell.edges.top;
  if (!right && cell.edges.left) edges.left = cell.edges.left;
  return { text: '', value: null, type: cell.type, style: { ...cell.style, border }, edges, ...(cell.merge ? { merge: cell.merge } : {}), align: cell.align };
}

const H_ALIGN: Record<string, CSSProperties['justifyContent']> = { left: 'flex-start', center: 'center', right: 'flex-end' };
const V_ALIGN: Record<string, CSSProperties['alignItems']> = { top: 'flex-start', center: 'center', bottom: 'flex-end', justify: 'stretch', distributed: 'stretch' };

interface CellViewProps {
  cell: RenderCell | null;
  row: number;
  col: number;
  width: number;
  height: number;
  /** Width the text may spill into (empty neighbours to the right), in px. */
  spill: number;
  zoom: number;
  active: boolean;
  selected: boolean;
  /** Selection outline sides, as 'trbl' flags. */
  outline: string;
  sticky: number | null;
  gridLines: boolean;
  /** Divider sides between frozen and scrolling panes: 'b' (below the last frozen row), 'r' (after the last frozen column). */
  frozenEdge: string;
  /** The sheet is right-to-left: general-aligned text starts on the right. */
  rtl: boolean;
  fonts: Readonly<Record<string, string>> | undefined;
  id: string;
  describedBy: string | undefined;
  /** Autofilter buttons in this cell: each at the bottom-right corner of a header cell, as offsets in px from the cell's start and top. */
  filters: ReadonlyArray<{ x: number; y: number }> | undefined;
  filterLabel: string;
  /** Sides ('b', 'l', 'r') where a merge is cut at a freeze line: the active outline is not drawn there. */
  cut?: string | undefined;
  /** Drawn for the eye only (aria-hidden, not a grid cell): a merge's part past a freeze line, without content, or text spilling from left of the window. */
  decorative?: 'continuation' | 'spill' | undefined;
}

const CellView = memo(function CellView(p: CellViewProps): ReactElement {
  const { cell, zoom: z } = p;
  const style: CSSProperties = { width: p.width, minWidth: p.width, height: p.height };
  if (p.sticky !== null) Object.assign(style, { position: 'sticky', insetInlineStart: p.sticky, zIndex: 2 });
  // The active outline on ::after reaches past a cut side, where the cell clips it.
  if (p.active && p.cut) (style as Record<string, string>)['--xv-active-inset'] = `0 ${p.cut.includes('r') ? '-4px' : '0'} ${p.cut.includes('b') ? '-4px' : '0'} ${p.cut.includes('l') ? '-4px' : '0'}`;
  const shadows: string[] = [];
  if (p.outline) {
    const w = 2;
    if (p.outline.includes('t')) shadows.push(`inset 0 ${w}px 0 var(--xv-selection-line)`);
    if (p.outline.includes('b')) shadows.push(`inset 0 -${w}px 0 var(--xv-selection-line)`);
    if (p.outline.includes('l')) shadows.push(`inset ${w}px 0 0 var(--xv-selection-line)`);
    if (p.outline.includes('r')) shadows.push(`inset -${w}px 0 0 var(--xv-selection-line)`);
  }
  let content: ReactNode = null;
  let textStyle: CSSProperties | undefined;
  /** Font scale for shrink-to-fit, 1 when the text fits. */
  let shrink = 1;
  if (cell) {
    Object.assign(style, backgroundCss(cell));
    const f = cell.style.font;
    const a = cell.style.align;
    // General alignment follows the value type; with a right-to-left reading order, text starts on the right.
    const general = cell.align === 'left' && a.direction === 'rtl' ? 'right' : cell.align;
    const horizontal = a.horizontal === 'general' ? general : a.horizontal === 'centerContinuous' ? 'center' : a.horizontal === 'distributed' || a.horizontal === 'justify' || a.horizontal === 'fill' ? 'left' : a.horizontal;
    style.justifyContent = H_ALIGN[horizontal] ?? 'flex-start';
    style.alignItems = V_ALIGN[a.vertical] ?? 'flex-end';
    const fontSizePx = (f.sizePt * 96) / 72 * z;
    const family = fontStack(f.family, p.fonts);
    textStyle = {
      fontFamily: family,
      fontSize: fontSizePx,
      fontWeight: f.bold ? 700 : 400,
      fontStyle: f.italic ? 'italic' : 'normal',
      color: cell.color ?? f.color,
      textDecorationLine: [f.underline !== 'none' ? 'underline' : '', f.strike ? 'line-through' : ''].filter(Boolean).join(' ') || 'none',
      textDecorationStyle: f.underline === 'double' || f.underline === 'doubleAccounting' ? 'double' : 'solid',
      whiteSpace: a.wrap ? 'pre-wrap' : 'pre',
      paddingInlineStart: a.indent ? a.indent * 9 * z : undefined,
      textAlign: a.horizontal === 'justify' || a.horizontal === 'distributed' ? 'justify' : a.horizontal === 'general' && horizontal === 'left' && p.rtl ? 'right' : (horizontal as CSSProperties['textAlign']),
    };
    // Superscript/subscript for the whole cell: smaller and shifted (vertical-align has no effect on a flex item).
    if (f.vertAlign !== 'baseline') Object.assign(textStyle, { fontSize: fontSizePx * 0.75, position: 'relative', top: f.vertAlign === 'superscript' ? '-0.35em' : '0.25em' });
    if (a.rotation === 'vertical') Object.assign(textStyle, { writingMode: 'vertical-rl', textOrientation: 'upright' });
    else if (a.rotation) {
      // Rotated text keeps its full length (it is not clipped to the column before turning) and turns about the cell's centre,
      // so auto-fit can grow the row to the rotated box (issue #14).
      textStyle.transform = `rotate(${-a.rotation}deg)`;
      if (!a.wrap) Object.assign(textStyle, { maxWidth: 'none', flexShrink: 0 });
      style.justifyContent = 'center';
      style.alignItems = 'center';
    }
    // A spilling text keeps its full width: as a flex item it would otherwise shrink back to the cell.
    if (p.spill > 0) Object.assign(textStyle, { width: p.width + p.spill - 6 * z, flexShrink: 0, overflow: 'hidden' });
    let text = cell.text;
    const font = `${f.italic ? 'italic ' : ''}${f.bold ? '700 ' : ''}${fontSizePx}px ${family}`;
    if (a.shrink && !a.wrap && !a.rotation && text) {
      // Shrink to fit (#15): scale the font so the text fits the cell's width, when the text can be measured
      // (otherwise it clips). Rich text scales its runs by the same factor, measured in the cell's font.
      // Text width isn't proportional to the font size at small sizes (glyph advances round), so measure again at the
      // scaled size, a few times.
      const avail = p.width - 6 * z - (a.indent ? a.indent * 9 * z : 0);
      const at = (k: number): number | null => textWidth(text, `${f.italic ? 'italic ' : ''}${f.bold ? '700 ' : ''}${fontSizePx * k}px ${family}`);
      let w = at(1);
      for (let i = 0; i < 4 && w !== null && w > avail && avail > 0; i++) {
        shrink = Math.floor(shrink * (avail / w) * 100) / 100;
        w = at(shrink);
      }
    }
    if (shrink < 1) textStyle.fontSize = (textStyle.fontSize as number) * shrink;
    if ((cell.type === 'number' || cell.type === 'date') && !a.wrap && !a.shrink && text) {
      // Numbers that don't fit show as #### (Excel), when the text can be measured. The decision uses the
      // file font's metrics (issue #16): where a wider fallback font is drawn (Calibri and Carlito not
      // installed), a number that fits in the file's font is drawn slightly smaller instead of ####, and
      // one that doesn't fit there shows #### even if the fallback is narrower.
      const avail = p.width - 6 * z;
      const w = textWidth(text, font);
      if (w !== null) {
        const expected = fileFontWidth(text, numberMetrics(f.family, f.bold), fontSizePx, font) ?? w;
        if (expected > avail) {
          const hash = textWidth('#', font) ?? 1;
          text = '#'.repeat(Math.max(1, Math.floor(avail / hash)));
        } else if (w > avail && avail > 0) {
          const at = (k: number): number | null => textWidth(text, `${f.italic ? 'italic ' : ''}${f.bold ? '700 ' : ''}${fontSizePx * k}px ${family}`);
          let k = 1;
          let kw: number | null = w;
          for (let i = 0; i < 4 && kw !== null && kw > avail; i++) {
            k = Math.floor(k * (avail / kw) * 100) / 100;
            kw = at(k);
          }
          shrink = k;
          textStyle.fontSize = (textStyle.fontSize as number) * k;
        }
      }
    }
    if (a.horizontal === 'fill' && !a.wrap && text && !cell.runs) {
      // 'fill' alignment repeats the text across the cell (Excel), when the text can be measured.
      const one = textWidth(text, font);
      if (one) text = text.repeat(Math.max(1, Math.floor((p.width - 6 * z) / one)));
    }
    if (cell.fill && !a.wrap) {
      const free = p.width - 6 * z - (textWidth(text, font) ?? p.width);
      const one = textWidth(cell.fill.char, font);
      if (one && free > one) text = text.slice(0, cell.fill.at) + cell.fill.char.repeat(Math.floor(free / one)) + text.slice(cell.fill.at);
    }
    content = cell.runs ? (
      cell.runs.map((run, i) => (
        <span
          key={i}
          style={{
            fontWeight: run.font.bold ? 700 : 400,
            fontStyle: run.font.italic ? 'italic' : 'normal',
            color: run.font.color,
            fontSize: (run.font.sizePt * 96) / 72 * z * shrink,
            fontFamily: fontStack(run.font.family, p.fonts),
            textDecorationLine: [run.font.underline !== 'none' ? 'underline' : '', run.font.strike ? 'line-through' : ''].filter(Boolean).join(' ') || 'none',
            ...(run.font.vertAlign !== 'baseline' ? { verticalAlign: run.font.vertAlign === 'superscript' ? 'super' : 'sub', fontSize: ((run.font.sizePt * 96) / 72) * z * 0.75 * shrink } : {}),
          }}
        >
          {run.text}
        </span>
      ))
    ) : (
      text
    );
    if (cell.merge || p.spill > 0) style.zIndex = Math.max(Number(style.zIndex ?? 0), 1);
  }
  const filled = cell !== null && cell.style.background.kind !== 'none';
  if (p.gridLines && !filled) shadows.push('inset -1px -1px 0 var(--xv-gridline)');
  // The frozen-pane divider: a slightly heavier line, as spreadsheet programs draw it (docs/ux.md §2).
  if (p.frozenEdge.includes('b')) shadows.push('inset 0 -2px 0 var(--xv-frozen-line)');
  if (p.frozenEdge.includes('r')) shadows.push(`inset ${p.rtl ? '' : '-'}2px 0 0 var(--xv-frozen-line)`);
  if (shadows.length) style.boxShadow = shadows.join(', ');
  const edges = cell?.edges;
  const hasEdges = edges && (edges.top || edges.left || edges.right || edges.bottom);
  const diagUp = cell?.style.border.diagonalUp;
  const diagDown = cell?.style.border.diagonalDown;
  if (p.decorative === 'continuation') content = null;
  const a11y = p.decorative
    ? { 'aria-hidden': true }
    : {
        role: 'gridcell',
        id: p.id,
        'aria-colindex': p.col + 2,
        'aria-colspan': cell?.merge && cell.merge.cols > 1 ? cell.merge.cols : undefined,
        'aria-rowspan': cell?.merge && cell.merge.rows > 1 ? cell.merge.rows : undefined,
        'aria-selected': p.selected,
        // Chromium doesn't pass the grid's aria-readonly down to its cells (it reports them as editable), so each cell says it too.
        'aria-readonly': true,
        'aria-describedby': p.describedBy,
        tabIndex: p.active ? 0 : -1,
      };
  return (
    <div
      {...a11y}
      data-r={p.decorative === 'spill' ? undefined : p.row}
      data-c={p.decorative === 'spill' ? undefined : p.col}
      className={`xv-cell${p.active ? ' xv-active' : ''}${p.selected && !p.active ? ' xv-selected' : ''}${p.spill > 0 ? ' xv-spill' : ''}${cell?.noCachedValue ? ' xv-nocache' : ''}${cell?.hyperlink ? ' xv-link' : ''}`}
      title={linkTitle(cell)}
      style={style}
    >
      {hasEdges ? (
        <span
          className="xv-edges"
          aria-hidden="true"
          style={{ borderTop: borderCss(edges.top), borderLeft: borderCss(edges.left), borderRight: borderCss(edges.right), borderBottom: borderCss(edges.bottom) }}
        />
      ) : null}
      {diagUp || diagDown ? (
        // Diagonal borders as an inline SVG (no url(), so a strict CSP needs nothing extra).
        <svg className="xv-diagonals" aria-hidden="true" focusable="false" viewBox="0 0 100 100" preserveAspectRatio="none">
          {diagUp ? <line x1="0" y1="100" x2="100" y2="0" vectorEffect="non-scaling-stroke" {...strokeOf(diagUp)} /> : null}
          {diagDown ? <line x1="0" y1="0" x2="100" y2="100" vectorEffect="non-scaling-stroke" {...strokeOf(diagDown)} /> : null}
        </svg>
      ) : null}
      {content !== null ? (
        <span className="xv-text" dir={cell?.style.align.direction === 'auto' ? 'auto' : cell?.style.align.direction} style={textStyle}>
          {content}
        </span>
      ) : null}
      {p.filters?.map((b, i) => {
        // Excel's dropdown is about a row high; smaller in short rows.
        const size = Math.min(16 * z, b.y);
        return (
          // Read-only: a disabled button with an accessible name; clicks go through to the cell (pointer-events: none).
          <button
            key={i}
            type="button"
            className="xv-filter"
            disabled
            tabIndex={-1}
            aria-label={p.filterLabel}
            style={{ insetInlineStart: b.x - size, top: b.y - size, width: size, height: size }}
          >
            <svg viewBox="0 0 10 10" aria-hidden="true" focusable="false">
              <path d="M1.5 3h7L5 7.5z" fill="currentColor" />
            </svg>
          </button>
        );
      })}
    </div>
  );
});

// ---------------------------------------------------------------------------
// Rows: memoised, so scrolling only renders rows that enter the window.

interface RowViewProps {
  r: number;
  top: number;
  height: number;
  width: number;
  /** Changes when the row's columns change. */
  colsKey: string;
  /** Changes when the selection touches this row differently. */
  selKey: string;
  /** Changes when anything shared by all rows changes (sheet, zoom, options). */
  ctx: object;
  render: (r: number) => ReactNode[];
}

const RowView = memo(
  function RowView(p: RowViewProps): ReactElement {
    return (
      <div role="row" aria-rowindex={p.r + 2} className="xv-row" style={{ top: p.top, height: p.height, width: p.width }}>
        {p.render(p.r)}
      </div>
    );
  },
  (a, b) => a.r === b.r && a.top === b.top && a.height === b.height && a.width === b.width && a.colsKey === b.colsKey && a.selKey === b.selKey && a.ctx === b.ctx,
);

// ---------------------------------------------------------------------------
// Grid

interface Window {
  rows: number[];
  cols: number[];
  /** The first column of the scrolling range (before hidden columns are left out). */
  c0: number;
}

function visibleRange(offsetsAt: (px: number) => number, from: number, to: number, frozen: number, count: number, overscan: number): [number, number] {
  const a = Math.max(frozen, offsetsAt(from) - overscan);
  const b = Math.min(count - 1, offsetsAt(to) + overscan);
  return [a, Math.max(a, b)];
}

export const Grid: ForwardRefExoticComponent<GridProps & RefAttributes<GridHandle>> = forwardRef<GridHandle, GridProps>(function Grid(props, ref): ReactElement {
  const { rs, settings, zoom, selection, onSelectionChange, labels, idBase } = props;
  const z = zoom / 100;
  const scroller = useRef<HTMLDivElement>(null);
  const gridEl = useRef<HTMLDivElement>(null);
  const [scroll, setScroll] = useState(props.initialScroll ?? { top: 0, left: 0 });
  const [view, setView] = useState({ width: 800, height: 400 });
  const hadFocus = useRef(false);
  const dragging = useRef(false);

  const ext = sheetExtent(rs);
  const fr = Math.min(settings.freeze.rows, ext.rows);
  const fc = Math.min(settings.freeze.cols, ext.cols);
  const showHeaders = props.showHeaders;
  const headerW = showHeaders ? Math.max(32, String(ext.rows).length * 8 + 16) * z : 0;
  const headerH = showHeaders ? HEADER_H * z : 0;
  const totalW = headerW + colLeft(rs, ext.cols) * z;
  const totalH = headerH + rowTop(rs, ext.rows) * z;
  const frozenH = rowTop(rs, fr) * z;
  const frozenW = colLeft(rs, fc) * z;
  const rtl = settings.rightToLeft;

  // Viewport size and scroll position.
  useIsoLayoutEffect(() => {
    const el = scroller.current;
    if (!el) return undefined;
    const measure = (): void => setView((v) => (v.width === el.clientWidth && v.height === el.clientHeight ? v : { width: el.clientWidth || v.width, height: el.clientHeight || v.height }));
    measure();
    if (typeof ResizeObserver === 'undefined') return undefined;
    const ro = new ResizeObserver(measure);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);
  useIsoLayoutEffect(() => {
    const el = scroller.current;
    if (el && props.initialScroll) {
      el.scrollTop = props.initialScroll.top;
      el.scrollLeft = rtl ? -props.initialScroll.left : props.initialScroll.left;
    }
    // Only when the sheet changes.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [rs]);
  const onViewportChange = props.onViewportChange;
  useEffect(() => {
    onViewportChange?.(view);
  }, [view, onViewportChange]);
  const frame = useRef(0);
  const onScroll = useCallback(() => {
    if (frame.current) return;
    frame.current = requestAnimationFrame(() => {
      frame.current = 0;
      const el = scroller.current;
      if (!el) return;
      const pos = { top: el.scrollTop, left: Math.abs(el.scrollLeft) };
      setScroll((s) => (s.top === pos.top && s.left === pos.left ? s : pos));
      props.onScrollChange?.(pos);
    });
  }, [props]);
  useEffect(() => () => cancelAnimationFrame(frame.current), []);

  // Auto-fit (decision Q11, issue #14): after a render, measure the rendered cells of rows without a stored
  // height that haven't been measured, and grow those rows to their content (wrapped, larger, rotated or
  // stacked text). Merged cells are skipped, as in Excel. Heights go to the render model at zoom 100 %.
  // Without layout (jsdom, SSR) the measured sizes are 0 and nothing changes.
  const [geometry, setGeometry] = useState(0);
  const measured = useMemo(() => new Set<string>(), [rs]);
  // The row at the top of the scrolling pane and how far into it, kept in place while rows above it grow.
  const anchor = useRef<{ row: number; offset: number } | null>(null);
  useIsoLayoutEffect(() => {
    const el = scroller.current;
    const grid = gridEl.current;
    if (!el || !grid) return;
    if (anchor.current) {
      // The canvas has grown by now, so the new scroll position is reachable.
      const next = Math.round((rowTop(rs, anchor.current.row) + anchor.current.offset - rowTop(rs, fr)) * z);
      anchor.current = null;
      if (next !== el.scrollTop) {
        el.scrollTop = next;
        // Render the window at the new position now, not a frame later from the scroll event, so rows above it aren't measured in passing.
        const pos = { top: el.scrollTop, left: Math.abs(el.scrollLeft) };
        setScroll((sc) => (sc.top === pos.top && sc.left === pos.left ? sc : pos));
      }
    }
    const grow = new Map<number, number>();
    for (const cellEl of grid.querySelectorAll<HTMLElement>('.xv-cell[data-r]')) {
      const key = `${cellEl.dataset['r']}:${cellEl.dataset['c']}`;
      if (measured.has(key)) continue;
      measured.add(key);
      const r = Number(cellEl.dataset['r']);
      if (cellEl.hasAttribute('aria-rowspan') || cellEl.hasAttribute('aria-colspan') || hasStoredRowHeight(rs, r)) continue;
      const text = cellEl.querySelector<HTMLElement>('.xv-text');
      if (!text) continue;
      // The box after any rotation, or the content when it is stretched to the cell (vertical justify).
      const h = Math.max(text.getBoundingClientRect().height, text.scrollHeight) / z;
      if (h > rowHeight(rs, r) + 0.5) grow.set(r, Math.max(grow.get(r) ?? 0, Math.ceil(h)));
    }
    if (grow.size === 0) return;
    const y = el.scrollTop / z + rowTop(rs, fr);
    const top = rowAt(rs, y);
    const offset = y - rowTop(rs, top);
    if (setRowHeights(rs, [...grow])) {
      if (el.scrollTop > 0) anchor.current = { row: top, offset };
      setGeometry((g) => g + 1);
    }
  });

  const frozenCols = useMemo(() => Array.from({ length: fc }, (_, c) => c).filter((c) => !isColHidden(rs, c)), [rs, fc]);
  const frozenRows = useMemo(() => Array.from({ length: fr }, (_, r) => r).filter((r) => !isRowHidden(rs, r)), [rs, fr]);

  // The rendered window.
  const win: Window = useMemo(() => {
    const [r0, r1] = visibleRange((y) => rowAt(rs, y), (scroll.top + frozenH) / z, (scroll.top + view.height - headerH) / z, fr, ext.rows, OVERSCAN.rows);
    const [c0, c1] = visibleRange((x) => colAt(rs, x), (scroll.left + frozenW) / z, (scroll.left + view.width - headerW) / z, fc, ext.cols, OVERSCAN.cols);
    const rows = new Set<number>();
    for (let r = r0; r <= r1; r++) if (!isRowHidden(rs, r)) rows.add(r);
    const cols = new Set<number>();
    for (let c = c0; c <= c1; c++) if (!isColHidden(rs, c)) cols.add(c);
    // The active cell is always rendered, so focus never lands on a removed node.
    if (selection.active.row >= fr) rows.add(selection.active.row);
    if (selection.active.col >= fc) cols.add(selection.active.col);
    // Merges that start above or left of the window but reach into it. A merge from the frozen panes continues
    // past the freeze line from the first scrolling row or column (see renderRowCells).
    for (const c of [...frozenCols, ...cols]) {
      const m = mergeAt(rs, r0, c);
      const top = m ? Math.max(m.anchor.row, fr) : r0;
      if (top < r0) rows.add(top);
    }
    for (const r of [...frozenRows, ...rows]) {
      const m = mergeAt(rs, r, c0);
      const start = m ? Math.max(m.anchor.col, fc) : c0;
      if (start < c0) cols.add(start);
    }
    return { rows: [...rows].sort((a, b) => a - b), cols: [...cols].sort((a, b) => a - b), c0 };
  }, [rs, geometry, scroll, view, z, fr, fc, frozenH, frozenW, headerH, headerW, ext.rows, ext.cols, selection.active.row, selection.active.col, frozenCols, frozenRows]);

  // Selection helpers.
  const outlineOf = useCallback(
    (r: number, c: number, rows = 1, cols = 1): string => {
      let s = '';
      for (const range of selection.ranges) {
        if (!(r <= range.end.row && r + rows - 1 >= range.start.row && c <= range.end.col && c + cols - 1 >= range.start.col)) continue;
        if (r <= range.start.row) s += 't';
        if (r + rows - 1 >= range.end.row) s += 'b';
        if (c <= range.start.col) s += rtl ? 'r' : 'l';
        if (c + cols - 1 >= range.end.col) s += rtl ? 'l' : 'r';
      }
      return s;
    },
    [selection.ranges, rtl],
  );
  const multi = selection.ranges.length > 1 || cellCount(selection.ranges[0]!) > 1;

  // Scrolling a cell into view (keyboard moves, scrollTo).
  const scrollToCell = useCallback(
    (cell: CellRef) => {
      const el = scroller.current;
      if (!el) return;
      const top = headerH + rowTop(rs, cell.row) * z;
      const bottom = top + rowHeight(rs, cell.row) * z;
      const left = headerW + colLeft(rs, cell.col) * z;
      const right = left + colWidth(rs, cell.col) * z;
      if (cell.row >= fr) {
        if (top - headerH - frozenH < el.scrollTop) el.scrollTop = top - headerH - frozenH;
        else if (bottom > el.scrollTop + el.clientHeight) el.scrollTop = bottom - el.clientHeight;
      }
      if (cell.col >= fc) {
        const sl = Math.abs(el.scrollLeft);
        let next = sl;
        if (left - headerW - frozenW < sl) next = left - headerW - frozenW;
        else if (right > sl + el.clientWidth) next = right - el.clientWidth;
        if (next !== sl) el.scrollLeft = rtl ? -next : next;
      }
    },
    [rs, z, headerH, headerW, fr, fc, frozenH, frozenW, rtl],
  );

  const focusActive = useCallback(() => {
    const el = document.getElementById(`${idBase}-${selection.active.row}-${selection.active.col}`);
    el?.focus({ preventScroll: true });
  }, [idBase, selection.active.row, selection.active.col]);

  useImperativeHandle(ref, () => ({ focusActive, scrollToCell, viewport: () => ({ width: view.width - headerW, height: view.height - headerH }) }), [focusActive, scrollToCell, view, headerW, headerH]);

  // Keep focus on the active cell while the grid has focus.
  useIsoLayoutEffect(() => {
    if (hadFocus.current) focusActive();
  }, [selection.active.row, selection.active.col, focusActive]);

  const move = useCallback(
    (to: CellRef, extend: boolean) => {
      const next = extend ? extendTo(selection, to) : single(to);
      onSelectionChange(next);
      scrollToCell(extend ? to : next.active);
    },
    [selection, onSelectionChange, scrollToCell],
  );

  const pageRows = useCallback(
    (from: number, dir: 1 | -1): number => {
      const y = rowTop(rs, from) + (dir * (view.height - headerH - frozenH)) / z;
      return Math.max(fr, rowAt(rs, Math.max(0, y)));
    },
    [rs, view.height, headerH, frozenH, z, fr],
  );
  const pageCols = useCallback(
    (from: number, dir: 1 | -1): number => {
      const x = colLeft(rs, from) + (dir * (view.width - headerW - frozenW)) / z;
      return Math.max(fc, colAt(rs, Math.max(0, x)));
    },
    [rs, view.width, headerW, frozenW, z, fc],
  );

  const onKeyDown = useCallback(
    (e: ReactKeyboardEvent<HTMLDivElement>) => {
      const ctrl = e.ctrlKey || e.metaKey;
      const from = e.shiftKey ? focusOf(selection) : selection.active;
      const arrows: Record<string, RenderDirection> = rtl
        ? { ArrowUp: 'up', ArrowDown: 'down', ArrowLeft: 'right', ArrowRight: 'left' }
        : { ArrowUp: 'up', ArrowDown: 'down', ArrowLeft: 'left', ArrowRight: 'right' };
      const dir = arrows[e.key];
      let handled = true;
      if (dir) move(ctrl ? edge(rs, from, dir) : step(rs, from, dir), e.shiftKey);
      else if (e.key === 'Home') move(ctrl ? { row: fr, col: fc } : { row: from.row, col: fc }, e.shiftKey);
      else if (e.key === 'End' && ctrl) move(lastUsedCell(rs), e.shiftKey);
      else if (e.key === 'PageDown' || e.key === 'PageUp') {
        const d = e.key === 'PageDown' ? 1 : -1;
        if (ctrl) props.onSheetStep(d);
        else if (e.altKey) move({ row: from.row, col: pageCols(from.col, d) }, e.shiftKey);
        else move({ row: pageRows(from.row, d), col: from.col }, e.shiftKey);
      } else if (ctrl && (e.key === 'a' || e.key === 'A')) {
        const used = rangeOf({ row: 0, col: 0 }, lastUsedCell(rs));
        const r = selection.ranges[0]!;
        const isUsed = selection.ranges.length === 1 && r.start.row === 0 && r.start.col === 0 && r.end.row === used.end.row && r.end.col === used.end.col;
        const all = isUsed ? rangeOf({ row: 0, col: 0 }, { row: ext.rows - 1, col: ext.cols - 1 }) : used;
        onSelectionChange({ ranges: [all], active: selection.active });
      } else if (e.key === ' ' && (e.shiftKey || ctrl)) {
        const r = selection.ranges[selection.ranges.length - 1]!;
        const range: RangeRef = e.shiftKey && !ctrl ? { start: { row: r.start.row, col: 0 }, end: { row: r.end.row, col: ext.cols - 1 } } : { start: { row: 0, col: r.start.col }, end: { row: ext.rows - 1, col: r.end.col } };
        onSelectionChange({ ranges: [range], active: selection.active });
      } else if (ctrl && (e.key === 'c' || e.key === 'C')) {
        props.onCopy(null);
        handled = false; // let the native copy event fire too; onCopy below fills it
      } else if (ctrl && (e.key === 'f' || e.key === 'F')) {
        props.onFindKey();
        handled = false; // the browser's find still opens
      } else if (e.key === 'Enter' && e.altKey) props.onOpenLink();
      else if (e.key === 'Escape') onSelectionChange(single(selection.active));
      else if (e.key === '?' || (e.key === '/' && e.shiftKey)) props.onShortcuts();
      else handled = false;
      if (handled) e.preventDefault();
    },
    [selection, rs, rtl, fr, fc, ext.rows, ext.cols, move, pageRows, pageCols, onSelectionChange, props],
  );

  const cellFromEvent = (target: EventTarget | null): CellRef | null => {
    const el = (target as HTMLElement | null)?.closest?.('[data-r]') as HTMLElement | null;
    if (!el) return null;
    return { row: Number(el.dataset['r']), col: Number(el.dataset['c']) };
  };
  const onPointerDown = useCallback(
    (e: ReactPointerEvent<HTMLDivElement>) => {
      if (e.button !== 0) return;
      const at = cellFromEvent(e.target);
      if (!at) return;
      const anchor = mergeAt(rs, at.row, at.col)?.anchor ?? at;
      if (e.shiftKey) onSelectionChange(extendTo(selection, anchor));
      else if (e.ctrlKey || e.metaKey) onSelectionChange({ ranges: [...selection.ranges, rangeOf(anchor, anchor)], active: anchor });
      else onSelectionChange(single(anchor));
      hadFocus.current = true;
      dragging.current = true;
    },
    [rs, selection, onSelectionChange],
  );
  const onPointerOver = useCallback(
    (e: ReactPointerEvent<HTMLDivElement>) => {
      if (!dragging.current || e.buttons !== 1) return;
      const at = cellFromEvent(e.target);
      if (at) onSelectionChange(extendTo(selection, at));
    },
    [selection, onSelectionChange],
  );
  useEffect(() => {
    const up = (): void => {
      dragging.current = false;
    };
    window.addEventListener('pointerup', up);
    return () => window.removeEventListener('pointerup', up);
  }, []);

  const selectHeader = (kind: 'row' | 'col' | 'all', index: number, extend: boolean): void => {
    const range: RangeRef =
      kind === 'all'
        ? rangeOf({ row: 0, col: 0 }, { row: ext.rows - 1, col: ext.cols - 1 })
        : kind === 'row'
          ? rangeOf({ row: extend ? selection.active.row : index, col: 0 }, { row: index, col: ext.cols - 1 })
          : rangeOf({ row: 0, col: extend ? selection.active.col : index }, { row: ext.rows - 1, col: index });
    const active = extend ? selection.active : kind === 'col' ? { row: Math.max(fr, 0), col: index } : kind === 'row' ? { row: index, col: Math.max(fc, 0) } : selection.active;
    onSelectionChange({ ranges: [range], active });
    hadFocus.current = true;
  };

  // Autofilter buttons (issue #19): one per visible column of the filter range, at the bottom-right of its header
  // cell (the range's first row). A header cell inside a merge gets its button where that cell would be.
  const autoFilter = props.autoFilter;
  const filtersAt = (r: number, c: number, rows: number, cols: number): Array<{ x: number; y: number }> | undefined => {
    if (!autoFilter) return undefined;
    const hr = autoFilter.start.row;
    if (hr < r || hr >= r + rows || isRowHidden(rs, hr)) return undefined;
    const out: Array<{ x: number; y: number }> = [];
    for (let cc = Math.max(c, autoFilter.start.col); cc <= Math.min(c + cols - 1, autoFilter.end.col); cc++) {
      if (isColHidden(rs, cc)) continue;
      out.push({ x: (colLeft(rs, cc) + colWidth(rs, cc) - colLeft(rs, c)) * z, y: (rowTop(rs, hr) + rowHeight(rs, hr) - rowTop(rs, r)) * z });
    }
    return out.length ? out : undefined;
  };

  // Row content: [row header][frozen cells][text spilling from left of the window][spacer][window cells...].
  const renderRowCells = (r: number): ReactNode[] => {
    const out: ReactNode[] = [];
    const h = rowHeight(rs, r) * z;
    /** Width in px the text of cols[i] spills into: the empty cells after it in the list, passing over hidden columns. */
    const spillFrom = (row: number, cols: number[], i: number): number => {
      let spill = 0;
      for (let j = i + 1; j < cols.length && colLeft(rs, cols[j]!) === colLeft(rs, cols[j - 1]! + 1); j++) {
        const next = renderCell(rs, row, cols[j]!);
        if (next && (next.text !== '' || next.merge)) break;
        if (mergeAt(rs, row, cols[j]!)) break;
        spill += colWidth(rs, cols[j]!) * z;
      }
      return spill;
    };
    const pushCells = (cols: number[], sticky: boolean): void => {
      let x = sticky ? 0 : colLeft(rs, fc);
      for (let i = 0; i < cols.length; i++) {
        const c = cols[i]!;
        const left = colLeft(rs, c);
        if (left > x) out.push(<div key={`s${c}`} className="xv-spacer" aria-hidden="true" style={{ width: (left - x) * z, minWidth: (left - x) * z }} />);
        const m = mergeAt(rs, r, c);
        // A merge is drawn as one part per pane, clipped at the freeze lines: the part with the anchor carries the
        // content, a part past a line starts in the first scrolling row or column and continues the anchor's look.
        const top = m ? (r < fr ? m.anchor.row : Math.max(m.anchor.row, fr)) : r;
        const start = m ? (c < fc ? m.anchor.col : Math.max(m.anchor.col, fc)) : c;
        if (top !== r || start !== c) {
          // Covered: horizontally by a part in this row (already drawn), or vertically from above (leave the space).
          if (top !== r) out.push(<div key={`v${c}`} className="xv-spacer" aria-hidden="true" style={{ width: colWidth(rs, c) * z, minWidth: colWidth(rs, c) * z }} />);
          x = left + colWidth(rs, c);
          continue;
        }
        const continuation = m !== null && (m.anchor.row !== r || m.anchor.col !== c);
        const anchorCell = m && continuation ? renderCell(rs, m.anchor.row, m.anchor.col) : null;
        const cell = continuation ? (anchorCell && m ? continuationOf(anchorCell, m.anchor.row !== r, m.anchor.col !== c) : null) : renderCell(rs, r, c);
        let w = colWidth(rs, c);
        let hh = h;
        let rows = 1;
        let span = 1;
        let edgeB = r === fr - 1;
        let edgeR = c === fc - 1;
        // The merge is selected as one cell: each part shows the sides of the outline that are its own.
        const ar = m ? m.anchor.row : r;
        const ac = m ? m.anchor.col : c;
        const anchorActive = selection.active.row === ar && selection.active.col === ac;
        let outline = multi || anchorActive ? outlineOf(ar, ac, m ? m.range.end.row - ar + 1 : 1, m ? m.range.end.col - ac + 1 : 1) : '';
        let cut = '';
        if (m) {
          const endRow = r < fr ? Math.min(m.range.end.row, fr - 1) : m.range.end.row;
          const endCol = c < fc ? Math.min(m.range.end.col, fc - 1) : m.range.end.col;
          if (endRow < m.range.end.row) edgeB = true;
          if (endCol < m.range.end.col) edgeR = true;
          const sides = { t: r === ar, b: endRow === m.range.end.row, [rtl ? 'r' : 'l']: c === ac, [rtl ? 'l' : 'r']: endCol === m.range.end.col };
          outline = [...outline].filter((side) => sides[side]).join('');
          cut = `${sides['b'] ? '' : 'b'}${sides[rtl ? 'l' : 'r'] ? '' : rtl ? 'l' : 'r'}`;
          rows = endRow - r + 1;
          span = endCol - c + 1;
          w = colLeft(rs, endCol + 1) - left;
          hh = (rowTop(rs, endRow + 1) - rowTop(rs, r)) * z;
          // Skip the columns the part covers in this row.
          while (i + 1 < cols.length && cols[i + 1]! <= endCol) i++;
        }
        const spill = cell && spills(cell) ? spillFrom(r, cols, i) : 0;
        const isActive = !continuation && anchorActive;
        out.push(
          <CellView
            key={c}
            cell={cell}
            row={r}
            col={c}
            width={w * z}
            height={hh}
            spill={spill}
            zoom={z}
            active={isActive}
            // The active cell has no tint, nor have the other parts of an active merge.
            selected={!(continuation && anchorActive) && selection.ranges.some((rg) => contains(rg, ar, ac))}
            outline={outline}
            cut={cut}
            sticky={sticky ? headerW + left * z : null}
            gridLines={props.showGridLines}
            rtl={rtl}
            frozenEdge={`${edgeB ? 'b' : ''}${edgeR ? 'r' : ''}`}
            fonts={props.fonts}
            id={`${idBase}-${r}-${c}`}
            describedBy={isActive && props.activeDescription ? `${idBase}-desc` : undefined}
            filters={filtersAt(r, c, rows, span)}
            filterLabel={labels.filterButton}
            decorative={continuation ? 'continuation' : undefined}
          />,
        );
        x = left + w;
      }
    };
    // Text left of the window that spills into it: when the first scrolling column is empty, look back (through
    // hidden and frozen columns, at most SPILL_LOOKBACK cells) to the first cell that isn't empty. If that cell's
    // text spills, draw the text where the cell is, for the eye only; it passes under the frozen panes.
    const spillBack = (): ReactNode => {
      const first = win.cols.findIndex((c) => c >= win.c0);
      const c0 = win.cols[first];
      if (c0 === undefined || mergeAt(rs, r, c0) || renderCell(rs, r, c0)?.text) return null;
      for (let c = c0 - 1, n = 0; c >= 0 && n < SPILL_LOOKBACK; c--, n++) {
        spillProbe.read?.(r);
        if (isColHidden(rs, c)) continue;
        if (mergeAt(rs, r, c)) return null;
        const cell = renderCell(rs, r, c);
        if (!cell?.text) continue;
        if (!spills(cell)) return null;
        // The text reaches over the empty cells up to the window (all looked at), then on through the window.
        const spill = (colLeft(rs, c0) - colLeft(rs, c + 1)) * z + colWidth(rs, c0) * z + spillFrom(r, win.cols, first);
        return (
          <div key="spill" className="xv-spill-back" aria-hidden="true" style={{ insetInlineStart: headerW + colLeft(rs, c) * z, height: h }}>
            <CellView
              cell={cell}
              row={r}
              col={c}
              width={colWidth(rs, c) * z}
              height={h}
              spill={spill}
              zoom={z}
              active={false}
              selected={false}
              outline=""
              sticky={null}
              gridLines={false}
              rtl={rtl}
              frozenEdge=""
              fonts={props.fonts}
              id=""
              describedBy={undefined}
              filters={undefined}
              filterLabel=""
              decorative="spill"
            />
          </div>
        );
      }
      return null;
    };
    if (showHeaders) {
      const hiddenBefore = r > 0 && isRowHidden(rs, r - 1);
      let from = r - 1;
      while (from > 0 && isRowHidden(rs, from - 1)) from--;
      out.push(
        <div
          key="h"
          role="rowheader"
          aria-colindex={1}
          className={`xv-rowheader${hiddenBefore ? ' xv-hidden-before' : ''}${selection.ranges.some((rg) => r >= rg.start.row && r <= rg.end.row) ? ' xv-header-selected' : ''}`}
          title={hiddenBefore ? labels.rowsHidden(from + 1, r) : undefined}
          style={{ width: headerW, minWidth: headerW, height: h, insetInlineStart: 0 }}
          onPointerDown={(e) => {
            e.preventDefault();
            selectHeader('row', r, e.shiftKey);
          }}
        >
          {r + 1}
        </div>,
      );
    }
    pushCells(frozenCols, true);
    const back = spillBack();
    if (back) out.push(back);
    pushCells(win.cols, false);
    return out;
  };

  // What a row's rendering depends on besides its index: the shared context, its columns and its part of the selection.
  const ctx = useMemo(() => ({}), [rs, geometry, z, fr, fc, headerW, props.showGridLines, props.fonts, autoFilter, idBase, labels, props.activeDescription, multi, rtl, showHeaders]);
  const colsKey = `${win.c0}:${win.cols.join(',')}`;
  const selKey = (r: number): string => {
    let k = '';
    for (const rg of selection.ranges) if (r >= rg.start.row - 1 && r <= rg.end.row + 1) k += `${rg.start.row},${rg.start.col},${rg.end.row},${rg.end.col};`;
    if (selection.active.row === r) k += `a${selection.active.col}`;
    // Row fr holds the parts of merges from the frozen rows past the freeze line: they follow the whole selection.
    if (r === fr && fr > 0) k += `|${selection.active.row},${selection.active.col};${selection.ranges.map((rg) => `${rg.start.row},${rg.start.col},${rg.end.row},${rg.end.col}`).join(';')}`;
    return k;
  };
  const renderRow = (r: number, top: number): ReactElement => (
    <RowView key={r} r={r} top={top} height={rowHeight(rs, r) * z} width={totalW} colsKey={colsKey} selKey={selKey(r)} ctx={ctx} render={renderRowCells} />
  );

  // Column header row.
  const headerCells: ReactNode[] = [];
  if (showHeaders) {
    headerCells.push(
      <div
        key="corner"
        role="columnheader"
        aria-colindex={1}
        className="xv-corner"
        style={{ width: headerW, minWidth: headerW, height: headerH, insetInlineStart: 0 }}
        onPointerDown={(e) => {
          e.preventDefault();
          selectHeader('all', 0, false);
        }}
      >
        {/* Text content, not aria-label: a header needs a name that screen readers also find in browse mode (axe empty-table-header). */}
        <span className="xv-visually-hidden">{labels.selectAll}</span>
      </div>,
    );
    const pushHeaders = (cols: number[], sticky: boolean): void => {
      let x = sticky ? 0 : colLeft(rs, fc);
      for (const c of cols) {
        const left = colLeft(rs, c);
        if (left > x) headerCells.push(<div key={`s${c}`} className="xv-spacer" aria-hidden="true" style={{ width: (left - x) * z, minWidth: (left - x) * z }} />);
        const w = colWidth(rs, c) * z;
        const hiddenBefore = c > 0 && isColHidden(rs, c - 1);
        let from = c - 1;
        while (from > 0 && isColHidden(rs, from - 1)) from--;
        headerCells.push(
          <div
            key={c}
            role="columnheader"
            aria-colindex={c + 2}
            className={`xv-colheader${hiddenBefore ? ' xv-hidden-before' : ''}${selection.ranges.some((rg) => c >= rg.start.col && c <= rg.end.col) ? ' xv-header-selected' : ''}`}
            title={hiddenBefore ? labels.colsHidden(colName(from), colName(c - 1)) : undefined}
            style={{ width: w, minWidth: w, height: headerH, ...(sticky ? { position: 'sticky', insetInlineStart: headerW + left * z, zIndex: 3 } : {}) }}
            onPointerDown={(e) => {
              e.preventDefault();
              selectHeader('col', c, e.shiftKey);
            }}
          >
            {colName(c)}
          </div>,
        );
        x = left + colWidth(rs, c);
      }
    };
    pushHeaders(frozenCols, true);
    pushHeaders(win.cols, false);
  }

  const active = selection.active;
  const activeGeometry = {
    x: headerW + colLeft(rs, active.col) * z,
    y: headerH + rowTop(rs, active.row) * z,
    width: colWidth(rs, active.col) * z,
    height: rowHeight(rs, active.row) * z,
  };

  return (
    <div
      ref={scroller}
      className="xv-scroll"
      dir={rtl ? 'rtl' : 'ltr'}
      onScroll={onScroll}
      // The scroll area is not a tab stop; the grid's active cell is.
      tabIndex={-1}
    >
      <div className="xv-canvas" style={{ width: totalW, height: totalH }}>
        <div
          ref={gridEl}
          role="grid"
          aria-label={labels.sheet(props.rs.name)}
          aria-readonly="true"
          aria-multiselectable="true"
          aria-rowcount={ext.rows + 1}
          aria-colcount={ext.cols + 1}
          className="xv-grid"
          style={{ width: totalW, height: totalH }}
          onKeyDown={onKeyDown}
          onPointerDown={onPointerDown}
          onPointerOver={onPointerOver}
          onFocus={() => {
            hadFocus.current = true;
          }}
          onBlur={(e) => {
            if (!e.currentTarget.contains(e.relatedTarget as Node | null)) hadFocus.current = false;
          }}
          onCopy={(e) => {
            props.onCopy(e.nativeEvent);
          }}
        >
          <div role="rowgroup" className="xv-top" style={{ height: headerH + frozenH, width: totalW }}>
            {showHeaders ? (
              <div role="row" aria-rowindex={1} className="xv-row xv-header-row" style={{ top: 0, height: headerH, width: totalW }}>
                {headerCells}
              </div>
            ) : null}
            {frozenRows.map((r) => renderRow(r, headerH + rowTop(rs, r) * z))}
          </div>
          <div role="rowgroup" className="xv-body">
            {win.rows.map((r) => renderRow(r, headerH + rowTop(rs, r) * z))}
          </div>
        </div>
        {props.overlay?.(activeGeometry)}
      </div>
      <span id={`${idBase}-desc`} className="xv-visually-hidden">
        {props.activeDescription}
      </span>
    </div>
  );
});
