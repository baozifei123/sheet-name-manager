import {
  DEFAULT_CLEANUP_RULE,
  DEFAULT_DOCX_CLEANUP_RULE,
  type CleanupRule,
  type DocxCleanupRule,
} from '../core';
import type { Locale } from '../i18n';

const STORAGE_KEY = 'snm_preferences_v1';
const MAX_RECENT_FILES = 8;

export interface WindowBounds {
  width: number;
  height: number;
  x?: number;
  y?: number;
}

export interface RecentFileEntry {
  filePath: string;
  fileName: string;
  kind: 'spreadsheet' | 'document';
  openedAt: number;
}

export type ThemeMode = 'light' | 'dark';

export interface UserPreferences {
  locale?: Locale;
  theme?: ThemeMode;
  pinned: boolean;
  offlineOnly: boolean;
  createBackupOnOverwrite: boolean;
  sheetCleanRule: CleanupRule;
  docCleanRule: DocxCleanupRule;
  recentFiles: RecentFileEntry[];
  windowBounds?: WindowBounds;
}

const DEFAULT_PREFERENCES: UserPreferences = {
  pinned: false,
  offlineOnly: false,
  createBackupOnOverwrite: true,
  sheetCleanRule: DEFAULT_CLEANUP_RULE,
  docCleanRule: DEFAULT_DOCX_CLEANUP_RULE,
  recentFiles: [],
};

function getStorage(): Storage | null {
  try {
    return typeof window !== 'undefined' ? window.localStorage : null;
  } catch {
    return null;
  }
}

export function loadPreferences(): UserPreferences {
  const storage = getStorage();
  if (!storage) return { ...DEFAULT_PREFERENCES };
  try {
    const raw = storage.getItem(STORAGE_KEY);
    if (!raw) return { ...DEFAULT_PREFERENCES };
    const parsed = JSON.parse(raw) as Partial<UserPreferences>;
    return {
      ...DEFAULT_PREFERENCES,
      ...parsed,
      sheetCleanRule: {
        ...DEFAULT_CLEANUP_RULE,
        ...(parsed.sheetCleanRule ?? {}),
      },
      docCleanRule: {
        ...DEFAULT_DOCX_CLEANUP_RULE,
        ...(parsed.docCleanRule ?? {}),
      },
      recentFiles: Array.isArray(parsed.recentFiles)
        ? parsed.recentFiles.slice(0, MAX_RECENT_FILES)
        : [],
    };
  } catch {
    return { ...DEFAULT_PREFERENCES };
  }
}

export function savePreferences(patch: Partial<UserPreferences>): UserPreferences {
  const current = loadPreferences();
  const next: UserPreferences = {
    ...current,
    ...patch,
    sheetCleanRule: patch.sheetCleanRule
      ? { ...current.sheetCleanRule, ...patch.sheetCleanRule }
      : current.sheetCleanRule,
    docCleanRule: patch.docCleanRule
      ? { ...current.docCleanRule, ...patch.docCleanRule }
      : current.docCleanRule,
  };
  const storage = getStorage();
  if (storage) {
    try {
      storage.setItem(STORAGE_KEY, JSON.stringify(next));
    } catch {
      // Ignore quota / private-mode storage errors
    }
  }
  return next;
}

export function recordRecentFile(entry: Omit<RecentFileEntry, 'openedAt'>): RecentFileEntry[] {
  if (!entry.filePath) return loadPreferences().recentFiles;
  const current = loadPreferences().recentFiles;
  const normalized = entry.filePath.toLowerCase();
  const next: RecentFileEntry[] = [
    { ...entry, openedAt: Date.now() },
    ...current.filter((item) => item.filePath.toLowerCase() !== normalized),
  ].slice(0, MAX_RECENT_FILES);
  savePreferences({ recentFiles: next });
  return next;
}

export function clearRecentFiles(): void {
  savePreferences({ recentFiles: [] });
}
