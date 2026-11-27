# Surgical DOCX Bookmark Editing and Cross-Structure Safety

We edit `.docx`/`.docm`/`.dotx`/`.dotm` archives directly at the ZIP/XML level (`fflate` + offset-based XML replacement) and enforce a strict structural boundary when modifying Bookmark text offline: only single-paragraph or empty Bookmarks without nested elements may have their text replaced offline; Cross-Structure Bookmarks (spanning multiple paragraphs, table cells, or drawings) are kept read-only for offline text replacement while still allowing preview, reverse reference lookup, safe rename, and deletion.

## Considered Options

- **Full-document libraries (`python-docx` / `docx` / DOM round-trip)**: Re-serializing entire WordprocessingML trees risks dropping custom styles, Chinese typography settings, WPS layout extensions, revisions, and VBA macros.
- **Unrestricted string slicing between `<w:bookmarkStart>` and `<w:bookmarkEnd>`**: Because Word Bookmarks are non-hierarchical milestones that can open inside one table cell or paragraph and close inside another, naive deletion of inner content breaks XML tag balance and corrupts the document.
- **Surgical milestone editing with single-paragraph safety guard (chosen)**: Untouched ZIP entries (`styles.xml`, `numbering.xml`, media, `vbaProject.bin`) are copied byte-for-byte; deleting a Bookmark removes only its start/end markers (never body text); replacing Bookmark text is restricted to same-paragraph runs and inherits the first run's `<w:rPr>` while keeping the start/end markers wrapped around the new text.

## Consequences

- Template value filling (single-value edits or CSV/JSON batch fill) preserves fonts, colors, sizes, and Bookmark wrappers for repeated updates.
- Cross-Structure Bookmarks remain safely inspectable, renameable, and removable offline, and can still be text-replaced in Live Link mode via Word/WPS's native `Range.Text` API.
- Renaming a Bookmark updates `<w:hyperlink w:anchor>`, `<w:fldSimple>`, and multi-run complex fields (`REF`, `PAGEREF`, `NOTEREF`, `HYPERLINK \l`) across body, headers, footers, footnotes, and endnotes, and writes `<w:updateFields w:val="true"/>` in `word/settings.xml`.
