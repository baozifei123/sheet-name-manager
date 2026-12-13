import {
  DocxError,
  OoxmlError,
  analyzeDocx,
  analyzeWorkbook,
  readWorkbookNameValues,
  writeDocxChanges,
  writeWorkbookChanges,
  type DocxAnalysis,
  type DocxWritePlan,
  type DocxWriteResult,
  type WorkbookAnalysis,
  type WorkbookNameValuesResult,
  type WritePlan,
  type WriteResult,
} from '../core';

interface SerializedError {
  kind: 'OoxmlError' | 'DocxError' | 'Error';
  code?: string;
  message: string;
}

type WorkerResponse =
  | { id: number; ok: true; result: unknown }
  | { id: number; ok: false; error: SerializedError };

interface PendingCall {
  resolve: (value: unknown) => void;
  reject: (reason?: unknown) => void;
}

let workerInstance: Worker | null = null;
let nextRequestId = 1;
const pendingCalls = new Map<number, PendingCall>();

function reviveError(err: SerializedError): Error {
  if (err.kind === 'OoxmlError' && err.code) {
    return new OoxmlError(err.code as OoxmlError['code'], err.message);
  }
  if (err.kind === 'DocxError' && err.code) {
    return new DocxError(err.code as DocxError['code'], err.message);
  }
  return new Error(err.message);
}

function getWorker(): Worker | null {
  if (typeof Worker === 'undefined') return null;
  if (workerInstance) return workerInstance;
  try {
    const w = new Worker(new URL('./ooxml.worker.ts', import.meta.url), { type: 'module' });
    w.onmessage = (event: MessageEvent<WorkerResponse>) => {
      const msg = event.data;
      const pending = pendingCalls.get(msg.id);
      if (!pending) return;
      pendingCalls.delete(msg.id);
      if (msg.ok) {
        pending.resolve(msg.result);
      } else {
        pending.reject(reviveError(msg.error));
      }
    };
    w.onerror = (ev) => {
      const err = new Error(ev.message || 'OOXML worker crashed unexpectedly');
      for (const [, p] of pendingCalls) {
        p.reject(err);
      }
      pendingCalls.clear();
      workerInstance = null;
    };
    workerInstance = w;
    return w;
  } catch {
    return null;
  }
}

function callWorker<T>(payload: Record<string, unknown>, fallback: () => T): Promise<T> {
  const w = getWorker();
  if (!w) {
    try {
      return Promise.resolve(fallback());
    } catch (err) {
      return Promise.reject(err);
    }
  }
  const id = nextRequestId++;
  return new Promise<T>((resolve, reject) => {
    pendingCalls.set(id, {
      resolve: resolve as (v: unknown) => void,
      reject,
    });
    w.postMessage({ id, ...payload });
  });
}

export function analyzeWorkbookAsync(
  bytes: Uint8Array,
  fileName: string,
  filePath?: string,
): Promise<WorkbookAnalysis> {
  return callWorker(
    { op: 'analyzeWorkbook', bytes, fileName, filePath },
    () => analyzeWorkbook(bytes, fileName, filePath),
  );
}

export function readWorkbookNameValuesAsync(
  bytes: Uint8Array,
  fileName: string,
): Promise<WorkbookNameValuesResult> {
  return callWorker(
    { op: 'readWorkbookNameValues', bytes, fileName },
    () => readWorkbookNameValues(bytes, fileName),
  );
}

export function writeWorkbookChangesAsync(
  bytes: Uint8Array,
  plan: WritePlan,
): Promise<WriteResult> {
  return callWorker(
    { op: 'writeWorkbookChanges', bytes, plan },
    () => writeWorkbookChanges(bytes, plan),
  );
}

export function analyzeDocxAsync(
  bytes: Uint8Array,
  fileName: string,
  filePath?: string,
): Promise<DocxAnalysis> {
  return callWorker(
    { op: 'analyzeDocx', bytes, fileName, filePath },
    () => analyzeDocx(bytes, fileName, filePath),
  );
}

export function writeDocxChangesAsync(
  bytes: Uint8Array,
  plan: DocxWritePlan,
): Promise<DocxWriteResult> {
  return callWorker(
    { op: 'writeDocxChanges', bytes, plan },
    () => writeDocxChanges(bytes, plan),
  );
}
