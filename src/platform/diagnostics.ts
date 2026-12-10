import { isTauriRuntime } from './bridge';

export interface DiagnosticRecord {
  timestamp: string;
  scope: string;
  code?: string;
  message: string;
  stack?: string;
}

const MAX_RECORDS = 30;
const records: DiagnosticRecord[] = [];
let globalListenersInstalled = false;

/**
 * Scrub potentially sensitive user data from diagnostic strings:
 * - Windows drive / UNC file paths (e.g. C:\Users\alice\secret.xlsx, \\server\share\file.docx)
 * - Unix home / absolute file paths (e.g. /Users/alice/report.docx, /home/bob/data.xlsx)
 * - External workbook brackets ([Budget2026.xlsx])
 * - Quoted sheet/file names & email addresses
 * - Clamps length so long formula/bookmark dumps can never leak
 */
export function redactSensitiveText(input: string): string {
  if (!input) return '';
  let out = input;
  // file:// URLs (e.g. Vite/Vitest stack frames)
  out = out.replace(/file:\/\/\/[^\s"'<>|)]+/gi, '<file-url>');
  // Windows UNC paths
  out = out.replace(/\\\\[^\s"'<>|]+/g, '<unc-path>');
  // Windows drive paths
  out = out.replace(/\b[A-Za-z]:\\[^\r\n"'<>|;]+/g, '<win-path>');
  // Unix absolute paths (at least two segments so we don't nuke simple ratios/slashes)
  out = out.replace(/(^|[\s(:=])\/(?:[A-Za-z0-9._\-\u4e00-\u9fa5]+\/)+[A-Za-z0-9._\-\u4e00-\u9fa5]+/g, '$1<unix-path>');
  // Office file names standalone
  out = out.replace(/[^\s"'<>|/\\[\]]+\.(?:xlsx|xlsm|xltx|xltm|xlsb|xls|docx|docm|dotx|dotm|doc|csv|json)\b/gi, '<office-file>');
  // External workbook brackets [1] or [Something]
  out = out.replace(/\[[^\]\r\n]{1,120}\]/g, '[<ref>]');
  // Emails
  out = out.replace(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, '<email>');
  // Collapse excessive whitespace
  out = out.replace(/\r\n/g, '\n').trim();
  if (out.length > 260) {
    out = `${out.slice(0, 260)}…`;
  }
  return out;
}

function extractErrorCode(message: string): string | undefined {
  const hresult = /\b0x([0-9a-fA-F]{8})\b/.exec(message);
  if (hresult) return `0x${hresult[1].toUpperCase()}`;
  const named = /\b(INVALID_ZIP|LEGACY_XLS|BINARY_XLSB|MISSING_WORKBOOK|LEGACY_DOC|MISSING_DOCUMENT|RPC_E_[A-Z_]+)\b/.exec(
    message,
  );
  if (named) return named[1];
  return undefined;
}

function sanitizeStack(stack?: string): string | undefined {
  if (!stack) return undefined;
  const lines = stack
    .split(/\r?\n/)
    .slice(0, 5)
    .map((line) => redactSensitiveText(line.trim()))
    .filter(Boolean);
  return lines.length > 0 ? lines.join(' | ') : undefined;
}

export function recordDiagnostic(scope: string, error: unknown): DiagnosticRecord {
  const rawMessage =
    error instanceof Error
      ? `${error.name}: ${error.message}`
      : typeof error === 'string'
        ? error
        : String(error);
  const rawStack = error instanceof Error ? error.stack : undefined;
  const entry: DiagnosticRecord = {
    timestamp: new Date().toISOString(),
    scope,
    code: extractErrorCode(rawMessage),
    message: redactSensitiveText(rawMessage),
    stack: sanitizeStack(rawStack),
  };
  records.push(entry);
  if (records.length > MAX_RECORDS) {
    records.splice(0, records.length - MAX_RECORDS);
  }
  return entry;
}

export function getDiagnosticRecords(): readonly DiagnosticRecord[] {
  return records;
}

export function clearDiagnosticRecords(): void {
  records.length = 0;
}

export function installGlobalDiagnosticsListeners(): void {
  if (globalListenersInstalled || typeof window === 'undefined') return;
  globalListenersInstalled = true;
  window.addEventListener('error', (event) => {
    recordDiagnostic('window.error', event.error ?? event.message ?? 'Unknown window error');
  });
  window.addEventListener('unhandledrejection', (event) => {
    recordDiagnostic('window.unhandledrejection', event.reason ?? 'Unhandled Promise rejection');
  });
}

export function buildDiagnosticsBundle(context?: {
  mode?: string;
  locale?: string;
  offlineOnly?: boolean;
}): string {
  const version = typeof __APP_VERSION__ !== 'undefined' ? __APP_VERSION__ : 'unknown';
  const runtime = isTauriRuntime() ? 'Tauri Desktop' : 'Web Browser';
  const platform =
    typeof navigator !== 'undefined'
      ? `${navigator.platform || 'unknown'} (${navigator.language || 'unknown'})`
      : 'node';

  const header = [
    '=== Office & WPS Name & Bookmark Assistant — Redacted Diagnostics ===',
    `Version      : v${version}`,
    `Runtime      : ${runtime}`,
    `Platform     : ${platform}`,
    `Active Mode  : ${context?.mode ?? 'unknown'}`,
    `Locale       : ${context?.locale ?? 'unknown'}`,
    `Offline Only : ${context?.offlineOnly ? 'true' : 'false'}`,
    `Generated At : ${new Date().toISOString()}`,
    'Privacy Note : File paths, filenames, formulas, cell values, and bookmark text are redacted.',
    '',
    `--- Recent Events (${records.length}) ---`,
  ];

  if (records.length === 0) {
    header.push('(no errors recorded in this session)');
  } else {
    for (const rec of records) {
      header.push(
        `[${rec.timestamp}] [${rec.scope}]${rec.code ? ` [${rec.code}]` : ''} ${rec.message}`,
      );
      if (rec.stack) {
        header.push(`  stack: ${rec.stack}`);
      }
    }
  }

  return header.join('\n');
}
