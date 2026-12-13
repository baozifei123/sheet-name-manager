import {
  DocxError,
  OoxmlError,
  analyzeDocx,
  analyzeWorkbook,
  readWorkbookNameValues,
  writeDocxChanges,
  writeWorkbookChanges,
  type DocxWritePlan,
  type WritePlan,
} from '../core';

type WorkerRequest =
  | { id: number; op: 'analyzeWorkbook'; bytes: Uint8Array; fileName: string; filePath?: string }
  | { id: number; op: 'readWorkbookNameValues'; bytes: Uint8Array; fileName: string }
  | { id: number; op: 'writeWorkbookChanges'; bytes: Uint8Array; plan: WritePlan }
  | { id: number; op: 'analyzeDocx'; bytes: Uint8Array; fileName: string; filePath?: string }
  | { id: number; op: 'writeDocxChanges'; bytes: Uint8Array; plan: DocxWritePlan };

interface SerializedError {
  kind: 'OoxmlError' | 'DocxError' | 'Error';
  code?: string;
  message: string;
}

type WorkerResponse =
  | { id: number; ok: true; result: unknown }
  | { id: number; ok: false; error: SerializedError };

function serializeError(err: unknown): SerializedError {
  if (err instanceof OoxmlError) {
    return { kind: 'OoxmlError', code: err.code, message: err.message };
  }
  if (err instanceof DocxError) {
    return { kind: 'DocxError', code: err.code, message: err.message };
  }
  return {
    kind: 'Error',
    message: err instanceof Error ? err.message : String(err),
  };
}

const workerSelf = self as unknown as {
  onmessage: ((event: MessageEvent<WorkerRequest>) => void) | null;
  postMessage: (message: WorkerResponse, transfer?: Transferable[]) => void;
};

workerSelf.onmessage = (event: MessageEvent<WorkerRequest>) => {
  const req = event.data;
  try {
    if (req.op === 'analyzeWorkbook') {
      const result = analyzeWorkbook(req.bytes, req.fileName, req.filePath);
      workerSelf.postMessage({ id: req.id, ok: true, result });
      return;
    }
    if (req.op === 'readWorkbookNameValues') {
      const result = readWorkbookNameValues(req.bytes, req.fileName);
      workerSelf.postMessage({ id: req.id, ok: true, result });
      return;
    }
    if (req.op === 'writeWorkbookChanges') {
      const result = writeWorkbookChanges(req.bytes, req.plan);
      const transfer: Transferable[] =
        result.bytes.buffer instanceof ArrayBuffer ? [result.bytes.buffer] : [];
      workerSelf.postMessage({ id: req.id, ok: true, result }, transfer);
      return;
    }
    if (req.op === 'analyzeDocx') {
      const result = analyzeDocx(req.bytes, req.fileName, req.filePath);
      workerSelf.postMessage({ id: req.id, ok: true, result });
      return;
    }
    if (req.op === 'writeDocxChanges') {
      const result = writeDocxChanges(req.bytes, req.plan);
      const transfer: Transferable[] =
        result.bytes.buffer instanceof ArrayBuffer ? [result.bytes.buffer] : [];
      workerSelf.postMessage({ id: req.id, ok: true, result }, transfer);
      return;
    }
  } catch (err) {
    workerSelf.postMessage({ id: req.id, ok: false, error: serializeError(err) });
  }
};
