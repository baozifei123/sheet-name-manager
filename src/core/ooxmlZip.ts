import { zipSync, type Zippable } from 'fflate';

const PRECOMPRESSED_EXT_REGEX =
  /\.(?:png|jpe?g|gif|webp|avif|heic|mp4|m4v|mov|mp3|m4a|ogg|zip|gz|7z|woff2|pdf)$/i;

/**
 * Determine whether a ZIP entry is already compressed and should be stored (level 0)
 * instead of wasting CPU re-deflating media assets during surgical OOXML write-back.
 */
export function isPrecompressedArchiveEntry(path: string): boolean {
  return PRECOMPRESSED_EXT_REGEX.test(path);
}

/**
 * Pack an OOXML archive preserving untouched entries byte-for-byte while storing
 * already-compressed media files at level 0 for significantly faster save times.
 */
export function zipOoxmlArchive(files: Record<string, Uint8Array>): Uint8Array {
  const entries: Zippable = {};
  for (const [path, data] of Object.entries(files)) {
    entries[path] = [data, { level: isPrecompressedArchiveEntry(path) ? 0 : 6 }];
  }
  return zipSync(entries);
}
