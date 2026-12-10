import { describe, expect, it, vi } from 'vitest';
import {
  buildDiagnosticsBundle,
  clearDiagnosticRecords,
  recordDiagnostic,
  redactSensitiveText,
} from '../src/platform/diagnostics';
import { checkForUpdates, compareSemver } from '../src/platform/updateChecker';

describe('Diagnostics Redaction & Bundle', () => {
  it('strips Windows paths, UNC paths, Unix paths, Office filenames, brackets, and emails', () => {
    const raw =
      'Failed to open C:\\Users\\alice\\秘密底稿\\2026审计.xlsx and \\\\fileserver\\audit\\report.docx or /Users/bob/docs/memo.docm referencing [Budget2026.xlsx] by alice@firm.com (0x800A03EC)';
    const scrubbed = redactSensitiveText(raw);
    expect(scrubbed).not.toContain('alice');
    expect(scrubbed).not.toContain('秘密底稿');
    expect(scrubbed).not.toContain('2026审计.xlsx');
    expect(scrubbed).not.toContain('fileserver');
    expect(scrubbed).not.toContain('Budget2026');
    expect(scrubbed).not.toContain('alice@firm.com');
    expect(scrubbed).toContain('0x800A03EC');
    expect(scrubbed).toContain('<win-path>');
    expect(scrubbed).toContain('<unc-path>');
    expect(scrubbed).toContain('<unix-path>');
    expect(scrubbed).toContain('<email>');
  });

  it('records redacted errors into a bounded diagnostic bundle', () => {
    clearDiagnosticRecords();
    recordDiagnostic('LiveCOM', new Error('COM call failed on D:\\Secret\\Book1.xlsm (0x80010001)'));
    const bundle = buildDiagnosticsBundle({ mode: 'live', locale: 'zh', offlineOnly: true });
    expect(bundle).toContain('Redacted Diagnostics');
    expect(bundle).toContain('Offline Only : true');
    expect(bundle).toContain('[0x80010001]');
    expect(bundle).not.toContain('Secret');
    expect(bundle).not.toContain('Book1.xlsm');
  });
});

describe('Optional Read-Only Update Checker', () => {
  it('compares semver strings accurately', () => {
    expect(compareSemver('v2.2.0', '2.1.2')).toBeGreaterThan(0);
    expect(compareSemver('2.1.2', 'v2.1.2')).toBe(0);
    expect(compareSemver('2.1.2', '2.2.0')).toBeLessThan(0);
    expect(compareSemver('2.10.0', '2.2.9')).toBeGreaterThan(0);
  });

  it('makes ZERO network requests when offlineOnly is true', async () => {
    const mockFetch = vi.fn();
    const res = await checkForUpdates({
      currentVersion: '2.1.2',
      offlineOnly: true,
      fetchImpl: mockFetch as unknown as typeof fetch,
    });
    expect(res.status).toBe('offline-disabled');
    expect(mockFetch).not.toHaveBeenCalled();
  });

  it('detects newer GitHub release when online', async () => {
    const mockFetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        tag_name: 'v2.2.0',
        html_url: 'https://github.com/baozifei123/sheet-name-manager/releases/tag/v2.2.0',
        published_at: '2026-12-11T00:00:00Z',
      }),
    });
    const res = await checkForUpdates({
      currentVersion: '2.1.2',
      offlineOnly: false,
      fetchImpl: mockFetch as unknown as typeof fetch,
    });
    expect(res.status).toBe('update-available');
    if (res.status === 'update-available') {
      expect(res.latestVersion).toBe('2.2.0');
      expect(res.releaseUrl).toContain('v2.2.0');
    }
  });
});
