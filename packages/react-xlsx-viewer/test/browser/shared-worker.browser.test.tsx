// The `worker` prop with one Worker the app shares across loads (XLV-35, docs/api.md §6).
// A real module Worker running javascript-excel's exposeWorker (excel.worker.ts), no stand-ins. A counting
// wrapper around it records listeners and terminate() calls. Loads are bounded by counts, not by time.
import { createElement, StrictMode } from 'react';
import { flushSync } from 'react-dom';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { EnvironmentError, toUint8Array, type CellInput, type Workbook } from 'javascript-excel';
import type { WorkerLike } from 'javascript-excel/worker';
import { XlsxViewer } from '../../src/index';
import { loadWorkbook } from '../../src/use-workbook';
import { bigWorkbook } from './fixtures';
import '../../src/styles.css';

const LOADS = 50;

/** A real Worker, wrapped to count what the viewer does to it. */
interface Counted extends WorkerLike {
  readonly worker: Worker;
  /** Listeners added minus listeners removed. */
  listeners: number;
  terminated: number;
}

const spawned: Worker[] = [];
function counted(): Counted {
  const worker = new Worker(new URL('./excel.worker.ts', import.meta.url), { type: 'module' });
  spawned.push(worker);
  const c: Counted = {
    worker,
    listeners: 0,
    terminated: 0,
    postMessage: (message: unknown, transfer?: unknown[]) => worker.postMessage(message, (transfer ?? []) as Transferable[]),
    addEventListener(type: 'message' | 'error', listener: (event: { data: unknown }) => void) {
      c.listeners++;
      worker.addEventListener(type, listener as unknown as EventListener);
    },
    removeEventListener(type: 'message', listener: (event: { data: unknown }) => void) {
      c.listeners--;
      worker.removeEventListener(type, listener as unknown as EventListener);
    },
    terminate() {
      c.terminated++;
      worker.terminate();
    },
  };
  return c;
}

/** Distinct files: the same 2,000 x 8 report with its own marker in A1, big enough that a read takes several turns. */
let files: Uint8Array[] | null = null;
async function markedFiles(): Promise<Uint8Array[]> {
  if (files) return files;
  const wb: Workbook<CellInput> = bigWorkbook(2_000, 8);
  const out: Uint8Array[] = [];
  for (let i = 0; i < LOADS; i++) {
    wb.sheets[0]!.rows[0]![0] = { value: `file-${i}` };
    out.push(await toUint8Array(wb));
  }
  files = out;
  return out;
}
const marker = (wb: Workbook<CellInput>): unknown => {
  const a1 = wb.sheets[0]?.rows[0]?.[0];
  return a1 && typeof a1 === 'object' && 'value' in a1 ? a1.value : a1;
};

/** Lets the worker and the event loop run for `n` tasks (a count, not a duration). */
const turns = async (n: number): Promise<void> => {
  for (let i = 0; i < n; i++) await new Promise<void>((r) => setTimeout(r, 0));
};
const nextFrame = (): Promise<void> => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => r())));

let root: Root | null = null;
let host: HTMLElement | null = null;
function mount(): HTMLElement {
  host = document.createElement('div');
  host.style.cssText = 'width: 900px; height: 600px;';
  document.body.append(host);
  root = createRoot(host);
  return host;
}
afterEach(() => {
  root?.unmount();
  host?.remove();
  root = null;
  host = null;
  for (const w of spawned.splice(0)) w.terminate();
});

const a1Text = (el: HTMLElement): string | null => el.querySelector<HTMLElement>('[data-r="0"][data-c="0"]')?.textContent ?? null;
const isAbort = (e: unknown): boolean => e instanceof Error && e.name === 'AbortError';

describe('a Worker shared across loads', () => {
  it(`${LOADS} loads on one worker, most aborted mid-read: each load gets its own file or its own AbortError`, async () => {
    const bytes = await markedFiles();
    const shared = counted();
    const outcomes: Array<Promise<{ i: number; aborted: boolean; result: unknown; error: unknown }>> = [];
    let previous: AbortController | null = null;
    for (let i = 0; i < LOADS; i++) {
      previous?.abort();
      const ac = new AbortController();
      previous = ac;
      outcomes.push(
        loadWorkbook(bytes[i]!, { worker: shared }, ac.signal, () => undefined).then(
          ({ workbook }) => ({ i, aborted: ac.signal.aborted, result: marker(workbook), error: null }),
          (error: unknown) => ({ i, aborted: ac.signal.aborted, result: null, error }),
        ),
      );
      // 0 to 7 turns before the next file: some reads are cancelled before they start, most mid-read.
      await turns(i % 8);
    }
    const all = await Promise.all(outcomes);
    // Harm class 1: a load never resolves with another load's workbook, nor rejects with another load's abort.
    const foreign = all.filter((o) => (o.error === null ? o.result !== `file-${o.i}` : !(o.aborted && isAbort(o.error))));
    expect(foreign.map((o) => ({ i: o.i, result: o.result, error: String(o.error) }))).toEqual([]);
    expect(all[LOADS - 1]).toMatchObject({ result: `file-${LOADS - 1}`, error: null });
    // The run did cancel reads: some loads ended with their own AbortError.
    const cancelled = all.filter((o) => o.error !== null).length;
    console.log(`shared worker: ${LOADS} loads, ${cancelled} cancelled with their own AbortError, ${LOADS - cancelled} read`);
    expect(cancelled).toBeGreaterThan(0);
    // Harm class 2: the worker's listeners do not grow with the number of loads; the viewer never terminates it.
    expect(shared.listeners).toBe(2);
    expect(shared.terminated).toBe(0);
  });

  it(`switching the viewer's file ${LOADS} times under StrictMode ends on the last file with no error`, async () => {
    const bytes = await markedFiles();
    const shared = counted();
    const el = mount();
    const errors: unknown[] = [];
    const loaded: unknown[] = [];
    const show = (i: number): void =>
      flushSync(() =>
        root!.render(
          createElement(
            StrictMode,
            null,
            createElement(XlsxViewer, {
              style: { height: '100%' },
              locale: 'en-US',
              source: bytes[i]!,
              worker: shared,
              onLoad: ({ workbook }) => loaded.push(marker(workbook)),
              onError: (e) => errors.push(e),
            }),
          ),
        ),
      );
    for (let i = 0; i < LOADS; i++) {
      show(i);
      await turns(i % 8);
    }
    await vi.waitFor(() => {
      if (a1Text(el) !== `file-${LOADS - 1}` && !el.querySelector('[role="alert"]')) throw new Error('still loading');
    }, { timeout: 30_000, interval: 20 });
    await nextFrame();
    expect(errors.map(String)).toEqual([]);
    expect(el.querySelector('[role="alert"]')).toBeNull();
    expect(a1Text(el)).toBe(`file-${LOADS - 1}`);
    expect(loaded[loaded.length - 1]).toBe(`file-${LOADS - 1}`);
    expect(shared.listeners).toBe(2);
    expect(shared.terminated).toBe(0);
  });

  it('StrictMode: the first file loads through a shared worker', async () => {
    const bytes = await markedFiles();
    const shared = counted();
    const el = mount();
    const errors: unknown[] = [];
    flushSync(() =>
      root!.render(
        createElement(StrictMode, null, createElement(XlsxViewer, { style: { height: '100%' }, locale: 'en-US', source: bytes[0]!, worker: shared, onError: (e) => errors.push(e) })),
      ),
    );
    await vi.waitFor(() => {
      if (!el.querySelector('[role="grid"], [role="alert"]')) throw new Error('still loading');
    }, { timeout: 15_000, interval: 20 });
    await nextFrame();
    expect(errors.map(String)).toEqual([]);
    expect(a1Text(el)).toBe('file-0');
    expect(shared.listeners).toBe(2);
    expect(shared.terminated).toBe(0);
  });

  it('a worker error fails the load in flight; the next load on the same worker works', async () => {
    const bytes = await markedFiles();
    const shared = counted();
    shared.worker.postMessage({ boom: true });
    const failed = await loadWorkbook(bytes[0]!, { worker: shared }, new AbortController().signal, () => undefined).then(
      () => null,
      (e: unknown) => e,
    );
    expect(failed).toBeInstanceOf(EnvironmentError);
    const next = await loadWorkbook(bytes[1]!, { worker: shared }, new AbortController().signal, () => undefined);
    expect(marker(next.workbook)).toBe('file-1');
    expect(shared.listeners).toBe(2);
    expect(shared.terminated).toBe(0);
  });

  it('after the app terminates its worker and passes a new one, the new worker reads the next file', async () => {
    const bytes = await markedFiles();
    const first = counted();
    const ok = await loadWorkbook(bytes[0]!, { worker: first }, new AbortController().signal, () => undefined);
    expect(marker(ok.workbook)).toBe('file-0');
    first.terminate(); // the app's own call
    const second = counted();
    const next = await loadWorkbook(bytes[1]!, { worker: second }, new AbortController().signal, () => undefined);
    expect(marker(next.workbook)).toBe('file-1');
    expect(first.terminated).toBe(1);
    expect(second.listeners).toBe(2);
    expect(second.terminated).toBe(0);
  });
});

describe('a worker factory (unchanged)', () => {
  it('creates one worker per load and terminates each after it, aborted or not', async () => {
    const bytes = await markedFiles();
    const made: Counted[] = [];
    const factory = (): WorkerLike => {
      const c = counted();
      made.push(c);
      return c;
    };
    const results: unknown[] = [];
    for (let i = 0; i < 10; i++) {
      const ac = new AbortController();
      const p = loadWorkbook(bytes[i]!, { worker: factory }, ac.signal, () => undefined).then(
        ({ workbook }) => marker(workbook),
        (e: unknown) => (isAbort(e) ? 'aborted' : e),
      );
      if (i % 2 === 1) {
        await turns(1);
        ac.abort();
      }
      results.push(await p);
    }
    expect(made.length).toBe(10);
    expect(made.map((c) => c.terminated)).toEqual(Array(10).fill(1));
    expect(made.map((c) => c.listeners)).toEqual(Array(10).fill(2));
    for (let i = 0; i < 10; i += 2) expect(results[i]).toBe(`file-${i}`);
    for (let i = 1; i < 10; i += 2) expect([`file-${i}`, 'aborted']).toContain(results[i]);
  });
});
