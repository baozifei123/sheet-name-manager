import { loadPreferences } from './preferences';

export const GITHUB_REPO = 'baozifei123/sheet-name-manager';
export const RELEASES_API_URL = `https://api.github.com/repos/${GITHUB_REPO}/releases/latest`;
export const RELEASES_PAGE_URL = `https://github.com/${GITHUB_REPO}/releases`;
const FETCH_TIMEOUT_MS = 3000;

export type UpdateCheckResult =
  | {
      status: 'update-available';
      currentVersion: string;
      latestVersion: string;
      releaseUrl: string;
      publishedAt?: string;
    }
  | {
      status: 'up-to-date';
      currentVersion: string;
      latestVersion: string;
    }
  | {
      status: 'offline-disabled';
      currentVersion: string;
    }
  | {
      status: 'error';
      currentVersion: string;
      reason: string;
    };

/**
 * Compare two semver strings (e.g. "v2.2.0" vs "2.1.2").
 * Returns > 0 if `a > b`, < 0 if `a < b`, 0 if equal.
 */
export function compareSemver(a: string, b: string): number {
  const parse = (v: string): [number, number, number] => {
    const clean = v.trim().replace(/^v/i, '').split('-')[0];
    const parts = clean.split('.').map((p) => Number.parseInt(p, 10) || 0);
    return [parts[0] ?? 0, parts[1] ?? 0, parts[2] ?? 0];
  };
  const [aMaj, aMin, aPat] = parse(a);
  const [bMaj, bMin, bPat] = parse(b);
  if (aMaj !== bMaj) return aMaj - bMaj;
  if (aMin !== bMin) return aMin - bMin;
  return aPat - bPat;
}

/**
 * Non-blocking, strictly read-only, zero-telemetry GitHub Releases latest version check.
 * Guaranteed to make ZERO network requests when `preferences.offlineOnly` is enabled.
 */
export async function checkForUpdates(options?: {
  currentVersion?: string;
  offlineOnly?: boolean;
  fetchImpl?: typeof fetch;
}): Promise<UpdateCheckResult> {
  const currentVersion =
    options?.currentVersion ??
    (typeof __APP_VERSION__ !== 'undefined' ? __APP_VERSION__ : '0.0.0');
  const offlineOnly = options?.offlineOnly ?? loadPreferences().offlineOnly;

  if (offlineOnly) {
    return { status: 'offline-disabled', currentVersion };
  }

  const fetchFn = options?.fetchImpl ?? (typeof fetch !== 'undefined' ? fetch : undefined);
  if (!fetchFn) {
    return { status: 'error', currentVersion, reason: 'fetch unavailable' };
  }

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), FETCH_TIMEOUT_MS);

  try {
    const resp = await fetchFn(RELEASES_API_URL, {
      method: 'GET',
      headers: { Accept: 'application/vnd.github+json' },
      cache: 'no-store',
      signal: controller.signal,
    });
    if (!resp.ok) {
      return { status: 'error', currentVersion, reason: `HTTP ${resp.status}` };
    }
    const data = (await resp.json()) as {
      tag_name?: string;
      html_url?: string;
      published_at?: string;
    };
    const latestTag = (data.tag_name ?? '').trim();
    if (!latestTag) {
      return { status: 'error', currentVersion, reason: 'missing tag_name' };
    }
    const latestVersion = latestTag.replace(/^v/i, '');
    const releaseUrl =
      typeof data.html_url === 'string' && data.html_url.startsWith('https://')
        ? data.html_url
        : RELEASES_PAGE_URL;

    if (compareSemver(latestVersion, currentVersion) > 0) {
      return {
        status: 'update-available',
        currentVersion,
        latestVersion,
        releaseUrl,
        publishedAt: data.published_at,
      };
    }
    return { status: 'up-to-date', currentVersion, latestVersion };
  } catch (err) {
    const reason =
      err instanceof Error
        ? err.name === 'AbortError'
          ? 'timeout'
          : err.message
        : String(err);
    return { status: 'error', currentVersion, reason };
  } finally {
    clearTimeout(timer);
  }
}
