import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import {
  DEFAULT_DOCX_CLEANUP_RULE,
  DocxError,
  analyzeDocx,
  bookmarkEntriesToDrafts,
  decodeUtf8,
  exportBookmarksToCsv,
  exportBookmarksToJson,
  parseFieldBookmarkRef,
  parseImportedBookmarkFills,
  rewriteFieldInstruction,
  selectBookmarksForCleanup,
  validateBookmarkName,
  writeDocxChanges,
} from '../src/core';

const enc = new TextEncoder();

function buildFixtureDocx(): Uint8Array {
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:r><w:t>客户名称：</w:t></w:r>
      <w:bookmarkStart w:id="1" w:name="ClientName"/>
      <w:r><w:rPr><w:b/><w:color w:val="1F4E79"/></w:rPr><w:t>示例科技有限公司</w:t></w:r>
      <w:bookmarkEnd w:id="1"/>
    </w:p>
    <w:p>
      <w:bookmarkStart w:id="2" w:name="_Toc10001"/>
      <w:r><w:t>第一章 审计意见</w:t></w:r>
      <w:bookmarkEnd w:id="2"/>
    </w:p>
    <w:p>
      <w:bookmarkStart w:id="3" w:name="_Hlk998877"/>
      <w:r><w:t>粘贴高亮残留正文</w:t></w:r>
      <w:bookmarkEnd w:id="3"/>
      <w:bookmarkStart w:id="4" w:name="OLE_LINK1"/>
      <w:r><w:t>表格粘贴残留</w:t></w:r>
      <w:bookmarkEnd w:id="4"/>
      <w:bookmarkStart w:id="5" w:name="EmptySlot"/>
      <w:bookmarkEnd w:id="5"/>
    </w:p>
    <w:p>
      <w:bookmarkStart w:id="6" w:name="CrossParaBlock"/>
      <w:r><w:t>第一段内容</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>第二段内容</w:t></w:r>
      <w:bookmarkEnd w:id="6"/>
    </w:p>
    <w:p>
      <w:hyperlink w:anchor="ClientName"><w:r><w:t>查看客户</w:t></w:r></w:hyperlink>
      <w:fldSimple w:instr=" PAGEREF _Toc10001 \\h "><w:r><w:t>2</w:t></w:r></w:fldSimple>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> REF </w:instrText></w:r>
      <w:r><w:instrText>ClientName</w:instrText></w:r>
      <w:r><w:instrText xml:space="preserve"> \\h </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>示例科技有限公司</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> REF GhostDeletedBookmark \\h </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>错误!未找到引用源。</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
    </w:p>
  </w:body>
</w:document>`;

  const header1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText xml:space="preserve"> HYPERLINK \\l "ClientName" </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:t>页眉客户引用</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
  </w:p>
</w:hdr>`;

  const settingsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:zoom w:percent="100"/></w:settings>`;

  return zipSync({
    'word/document.xml': enc.encode(documentXml),
    'word/header1.xml': enc.encode(header1Xml),
    'word/settings.xml': enc.encode(settingsXml),
    'word/styles.xml': enc.encode('<w:styles sentinel="keep-byte-exact"/>'),
    'word/vbaProject.bin': new Uint8Array([0x56, 0x42, 0x41, 0x21, 0xaa, 0xbb]),
  });
}

describe('docx bookmark validation & field parser', () => {
  it('validates Word/WPS bookmark naming rules', () => {
    const existing = new Set(['clientname']);
    expect(validateBookmarkName('客户名称_2026', existing).valid).toBe(true);
    expect(validateBookmarkName('ClientName', existing).errorCode).toBe('duplicate');
    expect(validateBookmarkName('123Bad', existing).errorCode).toBe('invalidStart');
    expect(validateBookmarkName('Has Space', existing).errorCode).toBe('invalidChars');
    expect(validateBookmarkName('Has-Dash', existing).errorCode).toBe('invalidChars');
    expect(validateBookmarkName('A'.repeat(41), existing).errorCode).toBe('tooLong');
  });

  it('parses REF, PAGEREF, NOTEREF, and HYPERLINK \\l field instructions', () => {
    expect(parseFieldBookmarkRef(' REF MyBook \\h ')?.targetName).toBe('MyBook');
    expect(parseFieldBookmarkRef(' PAGEREF "_Toc12345" \\h ')?.sourceType).toBe('pageref');
    expect(parseFieldBookmarkRef(' HYPERLINK \\l "Target_1" \\o "tip" ')?.targetName).toBe('Target_1');
    expect(parseFieldBookmarkRef(' HYPERLINK "https://example.com" ')).toBeNull();
  });
});

describe('docxParser & docxWriter end-to-end', () => {
  it('classifies protected vs junk bookmarks, cross-structure safety, header/complex field refs, and dangling refs', () => {
    const bytes = buildFixtureDocx();
    const analysis = analyzeDocx(bytes, 'audit-report.docm');

    expect(analysis.hasMacros).toBe(true);
    expect(analysis.bookmarks).toHaveLength(6);
    expect(analysis.danglingReferences).toHaveLength(1);
    expect(analysis.danglingReferences[0].missingBookmarkName).toBe('GhostDeletedBookmark');

    const get = (name: string) => analysis.bookmarks.find((b) => b.name === name)!;

    // ClientName referenced by: w:hyperlink, split multi-run REF complex field, and header HYPERLINK \l
    const client = get('ClientName');
    expect(client.fullText).toBe('示例科技有限公司');
    expect(client.isTextEditable).toBe(true);
    expect(client.references).toHaveLength(3);
    expect(client.references.map((r) => r.sourceType).sort()).toEqual([
      'hyperlink',
      'hyperlinkField',
      'ref',
    ]);

    // _Toc10001 protected; _Hlk998877 & OLE_LINK1 flagged as junk
    expect(get('_Toc10001').isProtected).toBe(true);
    expect(get('_Toc10001').isJunk).toBe(false);
    expect(get('_Hlk998877').isJunk).toBe(true);
    expect(get('OLE_LINK1').isJunk).toBe(true);

    // Cross-paragraph bookmark marked read-only for offline text fill
    const cross = get('CrossParaBlock');
    expect(cross.isCrossStructure).toBe(true);
    expect(cross.isTextEditable).toBe(false);
    expect(cross.fullText).toContain('第一段内容');
    expect(cross.fullText).toContain('第二段内容');

    // Empty bookmark is editable (template placeholder)
    expect(get('EmptySlot').isEmpty).toBe(true);
    expect(get('EmptySlot').isTextEditable).toBe(true);
  });

  it('surgically cleans junk without deleting text, renames across split fields/headers, fills text inheriting rPr, sets updateFields, and preserves VBA bytes', () => {
    const originalBytes = buildFixtureDocx();
    const analysis = analyzeDocx(originalBytes, 'audit-report.docm');

    // Default cleanup selects _Hlk998877 and OLE_LINK1 while protecting _Toc10001 and ClientName
    const junk = selectBookmarksForCleanup(analysis.bookmarks, DEFAULT_DOCX_CLEANUP_RULE);
    expect(junk.map((b) => b.name).sort()).toEqual(['OLE_LINK1', '_Hlk998877']);

    const removeIds = new Set(junk.map((b) => b.id));
    const drafts = bookmarkEntriesToDrafts(analysis.bookmarks.filter((b) => !removeIds.has(b.id)));

    // Rename ClientName -> CompanyName AND fill its value; fill EmptySlot too
    const clientDraft = drafts.find((d) => d.name === 'ClientName')!;
    clientDraft.name = 'CompanyName';
    clientDraft.text = '中汇精密制造股份有限公司';

    const emptyDraft = drafts.find((d) => d.name === 'EmptySlot')!;
    emptyDraft.text = '2026年11月27日';

    const result = writeDocxChanges(originalBytes, { drafts });
    expect(result.summary.removedCount).toBe(2);
    expect(result.summary.renamedCount).toBe(1);
    expect(result.summary.textFilledCount).toBe(2);
    expect(result.summary.rewrittenRefCount).toBe(3);
    expect(result.summary.setUpdateFields).toBe(true);

    const outFiles = unzipSync(result.bytes);
    const origFiles = unzipSync(originalBytes);

    // Untouched binary VBA & styles preserved byte-for-byte
    expect(outFiles['word/vbaProject.bin']).toEqual(origFiles['word/vbaProject.bin']);
    expect(outFiles['word/styles.xml']).toEqual(origFiles['word/styles.xml']);

    const outDoc = decodeUtf8(outFiles['word/document.xml']);
    const outHdr = decodeUtf8(outFiles['word/header1.xml']);
    const outSettings = decodeUtf8(outFiles['word/settings.xml']);

    // Junk bookmark markers gone, BUT body text preserved intact!
    expect(outDoc).not.toContain('_Hlk998877');
    expect(outDoc).not.toContain('OLE_LINK1');
    expect(outDoc).toContain('粘贴高亮残留正文');
    expect(outDoc).toContain('表格粘贴残留');

    // Renamed bookmark keeps wrapper + inherited bold/blue rPr + new text
    expect(outDoc).toContain('w:name="CompanyName"');
    expect(outDoc).toContain('<w:rPr><w:b/><w:color w:val="1F4E79"/></w:rPr><w:t xml:space="preserve">中汇精密制造股份有限公司</w:t>');
    expect(outDoc).toContain('<w:bookmarkStart w:id="5" w:name="EmptySlot"/><w:r><w:t xml:space="preserve">2026年11月27日</w:t></w:r><w:bookmarkEnd w:id="5"/>');

    // Hyperlink, split multi-run REF field, and header HYPERLINK \l all rewritten
    expect(outDoc).toContain('w:anchor="CompanyName"');
    expect(outDoc).toContain('<w:instrText xml:space="preserve"> REF CompanyName \\h </w:instrText>');
    expect(outHdr).toContain('HYPERLINK \\l "CompanyName"');
    expect(outSettings).toContain('<w:updateFields w:val="true"/>');

    // Re-analyze output cleanly
    const reAnalysis = analyzeDocx(result.bytes, 'audit-report_cleaned.docm');
    expect(reAnalysis.bookmarks).toHaveLength(4);
    expect(reAnalysis.bookmarks.find((b) => b.name === 'CompanyName')?.fullText).toBe(
      '中汇精密制造股份有限公司',
    );
    expect(reAnalysis.bookmarks.find((b) => b.name === 'CompanyName')?.references).toHaveLength(3);
  });

  it('rejects legacy binary .doc with friendly DocxError and round-trips CSV/JSON fill files', () => {
    const ole2 = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]);
    expect(() => analyzeDocx(ole2, 'old.doc')).toThrowError(DocxError);

    const analysis = analyzeDocx(buildFixtureDocx(), 'sample.docx');
    const rows = analysis.bookmarks.map((b) => ({
      name: b.name,
      partLabel: b.partLabel,
      text: b.fullText,
      isTextEditable: b.isTextEditable,
      isHidden: b.isHidden,
      isProtected: b.isProtected,
      referenceCount: b.references.length,
      categories: b.categories,
    }));

    const csv = exportBookmarksToCsv(rows);
    const json = exportBookmarksToJson('sample.docx', rows, analysis.summary);
    const fromCsv = parseImportedBookmarkFills(csv, 'csv');
    const fromJson = parseImportedBookmarkFills(json, 'json');

    expect(fromCsv).toHaveLength(6);
    expect(fromJson).toHaveLength(6);
    expect(fromCsv[0]).toMatchObject({ name: 'ClientName', text: '示例科技有限公司' });
  });

  it('matches shared TS<->Rust Word field golden parity fixture', () => {
    const raw = readFileSync(resolve(__dirname, 'fixtures/word-field-parity.json'), 'utf-8');
    const fixture = JSON.parse(raw) as {
      parseCases: Array<{
        instruction: string;
        expected: { sourceType: string; targetName: string } | null;
      }>;
      rewriteCases: Array<{
        instruction: string;
        oldName: string;
        newName: string;
        expected: string;
      }>;
    };

    for (const c of fixture.parseCases) {
      const actual = parseFieldBookmarkRef(c.instruction);
      if (c.expected === null) {
        expect(actual, c.instruction).toBeNull();
      } else {
        expect(actual, c.instruction).not.toBeNull();
        expect(actual?.sourceType, c.instruction).toBe(c.expected.sourceType);
        expect(actual?.targetName, c.instruction).toBe(c.expected.targetName);
      }
    }

    for (const c of fixture.rewriteCases) {
      const map = new Map([[c.oldName.toLowerCase(), c.newName]]);
      const res = rewriteFieldInstruction(c.instruction, map);
      expect(res.changed, c.instruction).toBe(true);
      expect(res.instruction, c.instruction).toBe(c.expected);
    }
  });

  it('hardens $ in fldSimple, empty bookmark outside <w:p>, <w:proofErr> rPr lookback, non-self-closing updateFields, and comments.xml', () => {
    const docXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:bookmarkStart w:id="10" w:name="OutsidePara"/><w:bookmarkEnd w:id="10"/>
    <w:p>
      <w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>金额：</w:t></w:r>
      <w:proofErr w:type="gramStart"/>
      <w:bookmarkStart w:id="11" w:name="Amount"/><w:bookmarkEnd w:id="11"/>
    </w:p>
    <w:p>
      <w:fldSimple w:instr='REF Amount \\# "$#,##0.00"'/>
    </w:p>
    <w:p>
      <w:bookmarkStart w:id="12" w:name="HasComment"/>
      <w:commentRangeStart w:id="1"/><w:r><w:t>带批注</w:t></w:r><w:commentRangeEnd w:id="1"/>
      <w:bookmarkEnd w:id="12"/>
    </w:p>
  </w:body>
</w:document>`;
    const commentsXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="1"><w:p><w:fldSimple w:instr="REF Amount\\h"/></w:p></w:comment>
</w:comments>`;
    const settingsXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:updateFields w:val="false"></w:updateFields>
</w:settings>`;

    const bytes = zipSync({
      'word/document.xml': enc.encode(docXml),
      'word/comments.xml': enc.encode(commentsXml),
      'word/settings.xml': enc.encode(settingsXml),
    });

    const analysis = analyzeDocx(bytes, 'hardened.docx');
    const outside = analysis.bookmarks.find((b) => b.name === 'OutsidePara');
    const amount = analysis.bookmarks.find((b) => b.name === 'Amount');
    const commented = analysis.bookmarks.find((b) => b.name === 'HasComment');

    // Empty bookmark directly under <w:body> MUST be read-only offline
    expect(outside?.isTextEditable).toBe(false);
    // Bookmark containing commentRangeStart MUST be read-only offline
    expect(commented?.isTextEditable).toBe(false);
    // Amount is inside <w:p> and referenced by both document.xml fldSimple AND comments.xml attached-switch REF
    expect(amount?.isTextEditable).toBe(true);
    expect(amount?.references).toHaveLength(2);

    const drafts = bookmarkEntriesToDrafts(analysis.bookmarks).map((d) =>
      d.name === 'Amount' ? { ...d, name: 'TotalAmt', text: '1,234.56' } : d,
    );
    const written = writeDocxChanges(bytes, { drafts });
    const outFiles = unzipSync(written.bytes);
    const outDoc = decodeUtf8(outFiles['word/document.xml']);
    const outComments = decodeUtf8(outFiles['word/comments.xml']);
    const outSettings = decodeUtf8(outFiles['word/settings.xml']);

    // Currency $ switch in <w:fldSimple> preserved verbatim (no JS String.replace $ corruption)
    expect(outDoc).toContain('w:instr="REF TotalAmt \\# &quot;$#,##0.00&quot;"');
    // Inherited <w:rPr> looked past <w:proofErr> back to the preceding run inside <w:p>
    expect(outDoc).toContain(
      '<w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t xml:space="preserve">1,234.56</w:t></w:r>',
    );
    // comments.xml attached switch updated too
    expect(outComments).toContain('REF TotalAmt\\h');
    // Non-self-closing <w:updateFields></w:updateFields> replaced cleanly without orphan closing tag
    expect(outSettings).toContain('<w:updateFields w:val="true"/>');
    expect(outSettings).not.toContain('</w:updateFields>');
  });

  it('handles 3,000+ bookmarks and preserves embedded media bytes at level 0', () => {
    const paras: string[] = [];
    for (let i = 0; i < 3000; i++) {
      paras.push(
        `<w:p><w:bookmarkStart w:id="${i}" w:name="BM_${i}"/><w:r><w:t>Val_${i}</w:t></w:r><w:bookmarkEnd w:id="${i}"/></w:p>`,
      );
    }
    const docXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>${paras.join('')}</w:body>
</w:document>`;
    const fakeJpg = new Uint8Array(32 * 1024);
    for (let i = 0; i < fakeJpg.length; i++) fakeJpg[i] = (i * 19) & 0xff;

    const bytes = zipSync({
      'word/document.xml': enc.encode(docXml),
      'word/media/photo1.jpg': [fakeJpg, { level: 0 }],
    });

    const t0 = performance.now();
    const analysis = analyzeDocx(bytes, 'heavy-3000.docx');
    const parseMs = performance.now() - t0;
    expect(analysis.bookmarks).toHaveLength(3000);
    expect(parseMs).toBeLessThan(3000);

    const drafts = bookmarkEntriesToDrafts(analysis.bookmarks);
    drafts[0].text = 'Updated_0';
    const written = writeDocxChanges(bytes, { drafts });
    const outFiles = unzipSync(written.bytes);
    expect(outFiles['word/media/photo1.jpg']).toEqual(fakeJpg);
    expect(decodeUtf8(outFiles['word/document.xml'])).toContain('Updated_0');
  });
});
