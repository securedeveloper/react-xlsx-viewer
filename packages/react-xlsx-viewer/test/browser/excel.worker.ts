// The two-line worker file an app writes (docs/guide.md §4), for test/browser/shared-worker.browser.test.tsx.
// A message { boom: true } throws in the worker, so the page gets the worker's "error" event.
import { exposeWorker } from 'javascript-excel/worker';

exposeWorker();
self.addEventListener('message', (event: MessageEvent) => {
  if ((event.data as { boom?: unknown } | null)?.boom === true) throw new Error('boom');
});
