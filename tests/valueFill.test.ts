import { describe, expect, it } from 'vitest';
import { zipSync } from 'fflate';
import {
  DEFAULT_RECIPE_OPTIONS,
  buildCrossFillAuditCsv,
  buildCrossFillAuditMarkdown,
  buildCrossFillPreview,
  excelSerialToYmd,
  formatExcelValue,
  parseCrossFillRecipe,
  readWorkbookNameValues,
  roundFinancial,
  serializeCrossFillRecipe,
  type CrossFillRecipe,
  type ExcelNameValue,
  type TargetBookmarkDescriptor,
} from '../src/core';

const enc = new TextEncoder();

function buildValueFixtureWorkbook(opts?: { date1904?: boolean }): Uint8Array {
  const wbXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  ${opts?.date1904 ? '<workbookPr date1904="1"/>' : '<workbookPr/>'}
  <sheets>
    <sheet name="利润表" sheetId="1" r:id="rId1"/>
  </sheets>
  <definedNames>
    <definedName name="TotalRevenue">'利润表'!$B$2</definedName>
    <definedName name="ClientName">'利润表'!$B$3</definedName>
    <definedName name="InlineTitle">'利润表'!$B$4</definedName>
    <definedName name="BrokenMetric">'利润表'!$B$5</definedName>
    <definedName name="EmptyCell">'利润表'!$B$6</definedName>
    <definedName name="UncachedFormula">'利润表'!$B$7</definedName>
    <definedName name="MultiRange">'利润表'!$B$2:$B$5</definedName>
    <definedName name="ConstRate">0.18565</definedName>
    <definedName name="ConstCompany">"中汇会计师事务所"</definedName>
    <definedName name="FormulaOnlyName">SUM('利润表'!$B$2:$B$5)</definedName>
    <definedName name="AuditDate">'利润表'!$B$8</definedName>
  </definedNames>
</workbook>`;

  const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`;

  const sharedStringsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
  <si><r><t>杭州</t></r><r><t>智汇科技有限公司</t></r></si>
</sst>`;

  const sheet1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="2"><c r="B2"><v>12345678.90</v></c></row>
    <row r="3"><c r="B3" t="s"><v>0</v></c></row>
    <row r="4"><c r="B4" t="inlineStr"><is><t>2026年度审计报告</t></is></c></row>
    <row r="5"><c r="B5" t="e"><v>#DIV/0!</v></c></row>
    <row r="6"><c r="B6"/></row>
    <row r="7"><c r="B7"><f>SUM(B2:B5)</f></c></row>
    <row r="8"><c r="B8"><v>46387</v></c></row>
  </sheetData>
</worksheet>`;

  return zipSync({
    'xl/workbook.xml': enc.encode(wbXml),
    'xl/_rels/workbook.xml.rels': enc.encode(wbRels),
    'xl/sharedStrings.xml': enc.encode(sharedStringsXml),
    'xl/worksheets/sheet1.xml': enc.encode(sheet1Xml),
  });
}

describe('v2.3 Batch 2: Offline Excel Value Reader', () => {
  it('reads single-cell numeric, rich sharedString, inlineStr, error, empty, uncached formula, multiCell & constants', () => {
    const res = readWorkbookNameValues(buildValueFixtureWorkbook(), 'trial-balance.xlsx');
    expect(res.date1904).toBe(false);

    const byName = (name: string) => res.values.find((v) => v.name === name)!;
    expect(byName('TotalRevenue')).toMatchObject({
      kind: 'number',
      numericValue: 12345678.9,
      rawText: '12345678.90',
    });
    expect(byName('ClientName')).toMatchObject({
      kind: 'string',
      rawText: '杭州智汇科技有限公司',
    });
    expect(byName('InlineTitle')).toMatchObject({
      kind: 'string',
      rawText: '2026年度审计报告',
    });
    expect(byName('BrokenMetric')).toMatchObject({
      kind: 'error',
      rawText: '#DIV/0!',
    });
    expect(byName('EmptyCell').kind).toBe('empty');
    expect(byName('UncachedFormula').kind).toBe('formulaNoCache');
    expect(byName('MultiRange').kind).toBe('multiCell');
    expect(byName('ConstRate')).toMatchObject({ kind: 'number', numericValue: 0.18565 });
    expect(byName('ConstCompany')).toMatchObject({ kind: 'string', rawText: '中汇会计师事务所' });
    expect(byName('FormulaOnlyName').kind).toBe('formulaNoCache');
  });

  it('propagates workbookPr date1904 flag accurately', () => {
    const res = readWorkbookNameValues(buildValueFixtureWorkbook({ date1904: true }), 'mac.xlsx');
    expect(res.date1904).toBe(true);
    expect(res.values[0].date1904).toBe(true);
  });
});

describe('v2.3 Batch 2: Financial Value Formatter & Date Conversion', () => {
  it('avoids floating-point rounding bugs (half-away-from-zero)', () => {
    expect(roundFinancial(1.005, 2)).toBe(1.01);
    expect(roundFinancial(2.675, 2)).toBe(2.68);
    expect(roundFinancial(-1.005, 2)).toBe(-1.01);
    expect(roundFinancial(0, 2)).toBe(0);
  });

  it('formats numbers with 万元/亿元 scale, thousands separators, suffix, and accounting parentheses', () => {
    const src: ExcelNameValue = {
      id: '1',
      name: 'Revenue',
      scopeName: 'Workbook',
      refersTo: 'B2',
      kind: 'number',
      numericValue: 12345678.9,
      rawText: '12345678.9',
      displayText: '12,345,678.90',
    };
    expect(
      formatExcelValue(src, {
        kind: 'number',
        scale: 10000,
        decimals: 2,
        thousandsSep: true,
        suffix: '万元',
      }).text,
    ).toBe('1,234.57万元');

    const negSrc: ExcelNameValue = { ...src, numericValue: -1234567.89, rawText: '-1234567.89' };
    expect(
      formatExcelValue(negSrc, {
        kind: 'number',
        scale: 10000,
        decimals: 2,
        thousandsSep: true,
        negativeStyle: 'parens',
        suffix: '万元',
      }).text,
    ).toBe('(123.46万元)');

    const pctSrc: ExcelNameValue = { ...src, numericValue: 0.18565, rawText: '0.18565' };
    expect(formatExcelValue(pctSrc, { kind: 'percent', decimals: 2 }).text).toBe('18.57%');
  });

  it('converts Excel 1900 and 1904 serial dates accurately', () => {
    // 2026-12-31 in 1900 system = 46387
    expect(excelSerialToYmd(46387, false)).toEqual({ year: 2026, month: 12, day: 31 });
    expect(excelSerialToYmd(60, false)).toEqual({ year: 1900, month: 2, day: 29 });
    expect(excelSerialToYmd(1, false)).toEqual({ year: 1900, month: 1, day: 1 });
    // 1904 system: serial 0 = 1904-01-01
    expect(excelSerialToYmd(0, true)).toEqual({ year: 1904, month: 1, day: 1 });

    const dateSrc: ExcelNameValue = {
      id: 'd1',
      name: 'AuditDate',
      scopeName: 'Workbook',
      refersTo: 'B8',
      kind: 'number',
      numericValue: 46387,
      rawText: '46387',
      displayText: '46387',
      date1904: false,
    };
    expect(formatExcelValue(dateSrc, { kind: 'date', pattern: 'YYYY年MM月DD日' }).text).toBe(
      '2026年12月31日',
    );
  });
});

describe('v2.3 Batch 2: Cross-Fill Preview Gate, Recipe Round-Trip & Audit Trail', () => {
  it('blocks errors, empty values, multi-cell ranges, and cross-structure read-only bookmarks', () => {
    const excelValues = readWorkbookNameValues(buildValueFixtureWorkbook(), 'tb.xlsx').values;
    const bookmarks: TargetBookmarkDescriptor[] = [
      { name: 'TotalRevenue', currentText: '0.00', locationLabel: '正文', isTextEditable: true },
      { name: 'BrokenMetric', currentText: '100', locationLabel: '正文', isTextEditable: true },
      { name: 'EmptyCell', currentText: '待填', locationLabel: '正文', isTextEditable: true },
      { name: 'MultiRange', currentText: '旧值', locationLabel: '正文', isTextEditable: true },
      { name: 'ClientName', currentText: '跨表格', locationLabel: '正文', isTextEditable: false },
      {
        name: 'InlineTitle',
        currentText: '2026年度审计报告',
        locationLabel: '页眉',
        isTextEditable: true,
      },
    ];

    const manual = new Map([
      [
        'TotalRevenue',
        {
          sourceName: 'TotalRevenue',
          formatter: { kind: 'number' as const, scale: 10000, decimals: 2, suffix: '万元' },
        },
      ],
    ]);

    const rows = buildCrossFillPreview(bookmarks, excelValues, manual, DEFAULT_RECIPE_OPTIONS);
    const byBm = (n: string) => rows.find((r) => r.bookmarkName === n)!;

    expect(byBm('TotalRevenue')).toMatchObject({
      status: 'ready',
      formattedText: '1,234.57万元',
      defaultSelected: true,
    });
    expect(byBm('BrokenMetric')).toMatchObject({
      status: 'blocked-error',
      defaultSelected: false,
    });
    expect(byBm('EmptyCell')).toMatchObject({
      status: 'blocked-empty',
      defaultSelected: false,
    });
    expect(byBm('MultiRange')).toMatchObject({
      status: 'blocked-unavailable',
      defaultSelected: false,
    });
    expect(byBm('ClientName')).toMatchObject({
      status: 'blocked-readonly',
      defaultSelected: false,
    });
    expect(byBm('InlineTitle')).toMatchObject({
      status: 'unchanged',
      defaultSelected: false,
    });
  });

  it('round-trips .snm-map.json recipe and generates safe audit trail reports', () => {
    const recipe: CrossFillRecipe = {
      schemaVersion: 1,
      name: '2026年报填值配方',
      updatedAt: '2026-12-13T00:00:00Z',
      options: { autoMatchByName: true, blockErrorValues: true, blockEmptyValues: true },
      mappings: [
        {
          bookmarkName: 'TotalRevenue_Wan',
          sourceName: 'TotalRevenue',
          formatter: { kind: 'number', scale: 10000, decimals: 2, thousandsSep: true, suffix: '万元' },
        },
      ],
    };

    const json = serializeCrossFillRecipe(recipe);
    const parsed = parseCrossFillRecipe(json);
    expect(parsed.schemaVersion).toBe(1);
    expect(parsed.mappings).toHaveLength(1);
    expect(parsed.mappings[0].bookmarkName).toBe('TotalRevenue_Wan');
    expect(() => parseCrossFillRecipe('{"schemaVersion":99}')).toThrow(/Unsupported/);

    const csv = buildCrossFillAuditCsv(
      [
        {
          bookmarkName: 'TotalRevenue_Wan',
          sourceName: 'TotalRevenue',
          rawValue: '12345678.9',
          formatterLabel: '万元 · 2位小数',
          oldText: '=OLD',
          newText: '1,234.57万元',
          outcome: 'applied',
        },
      ],
      { sourceWorkbook: 'tb.xlsx', targetDocument: 'report.docx', channel: 'live' },
    );
    // Formula injection guard prefixes leading '=' with single quote
    expect(csv).toContain("'=OLD");
    expect(csv).toContain('1,234.57万元');

    const md = buildCrossFillAuditMarkdown(
      [
        {
          bookmarkName: 'TotalRevenue_Wan',
          sourceName: 'TotalRevenue',
          rawValue: '12345678.9',
          formatterLabel: '万元 · 2位小数',
          oldText: '0.00',
          newText: '1,234.57万元',
          outcome: 'applied',
        },
      ],
      { sourceWorkbook: 'tb.xlsx', targetDocument: 'report.docx', channel: 'offline' },
    );
    expect(md).toContain('底稿直填勾稽审计单');
    expect(md).toContain('TotalRevenue_Wan');
  });

  it('disambiguates duplicate short names across scopes via sourceId/sourceScope and preserves live cross-structure lock', () => {
    const excelValues = [
      {
        id: 'Revenue',
        name: 'Revenue',
        scopeName: 'Workbook',
        refersTo: "'利润表'!$B$2",
        kind: 'number' as const,
        numericValue: 1000000,
        rawText: '1000000',
        displayText: '1,000,000.00',
      },
      {
        id: "'母公司利润表'!Revenue",
        name: 'Revenue',
        scopeName: '母公司利润表',
        refersTo: "'母公司利润表'!$B$2",
        kind: 'number' as const,
        numericValue: 2500000,
        rawText: '2500000',
        displayText: '2,500,000.00',
      },
    ];
    const bookmarks: TargetBookmarkDescriptor[] = [
      { name: 'ParentRevenue', currentText: '0', locationLabel: 'P.3', isTextEditable: true },
      { name: 'ConsolRevenue', currentText: '0', locationLabel: 'P.2', isTextEditable: true },
      {
        name: 'WholeTableBm',
        currentText: '表1',
        locationLabel: 'P.4',
        isTextEditable: false,
        structureWarning: '跨结构书签（跨越多个表格单元格）',
      },
    ];

    // Manual selection targeting sheet-scoped "'母公司利润表'!Revenue" must NOT collapse to Workbook Revenue
    const manual = new Map([
      [
        'ParentRevenue',
        {
          sourceName: 'Revenue',
          sourceId: "'母公司利润表'!Revenue",
          sourceScope: '母公司利润表',
          formatter: { kind: 'number' as const, scale: 10000, decimals: 2, suffix: '万元' },
        },
      ],
      [
        'ConsolRevenue',
        {
          sourceName: 'Revenue',
          sourceScope: 'Workbook',
          formatter: { kind: 'number' as const, scale: 10000, decimals: 2, suffix: '万元' },
        },
      ],
    ]);

    const rows = buildCrossFillPreview(bookmarks, excelValues, manual, DEFAULT_RECIPE_OPTIONS);
    const parentRow = rows.find((r) => r.bookmarkName === 'ParentRevenue')!;
    const consolRow = rows.find((r) => r.bookmarkName === 'ConsolRevenue')!;
    const tableRow = rows.find((r) => r.bookmarkName === 'WholeTableBm')!;

    expect(parentRow.sourceValue?.id).toBe("'母公司利润表'!Revenue");
    expect(parentRow.formattedText).toBe('250.00万元');
    expect(consolRow.sourceValue?.id).toBe('Revenue');
    expect(consolRow.formattedText).toBe('100.00万元');
    expect(tableRow.status).toBe('blocked-readonly');
    expect(tableRow.reason).toContain('跨越多个表格单元格');

    // Recipe round-trip preserves both sourceId and sourceScope
    const recipeJson = serializeCrossFillRecipe({
      schemaVersion: 1,
      name: 'Scope Disambiguation',
      updatedAt: '2026-12-26T00:00:00Z',
      options: DEFAULT_RECIPE_OPTIONS,
      mappings: [
        {
          bookmarkName: 'ParentRevenue',
          sourceName: 'Revenue',
          sourceId: "'母公司利润表'!Revenue",
          sourceScope: '母公司利润表',
          formatter: { kind: 'raw' },
        },
      ],
    });
    const parsed = parseCrossFillRecipe(recipeJson);
    expect(parsed.mappings[0].sourceId).toBe("'母公司利润表'!Revenue");
    expect(parsed.mappings[0].sourceScope).toBe('母公司利润表');
  });
});
