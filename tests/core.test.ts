import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import {
  OoxmlError,
  analyzeWorkbook,
  applyTextReplacements,
  buildBatchReportCsv,
  buildBatchReportMarkdown,
  buildCleanedFileName,
  countA1RangeCells,
  decodeUtf8,
  decodeXmlEntities,
  entriesToDrafts,
  exportNamesToCsv,
  exportNamesToJson,
  findDefinedNamesInFormula,
  findElementsByLocalName,
  findIndirectNameRefsInFormula,
  formatExcelSheetPrefix,
  formatInlineExpression,
  isBuiltInName,
  isPrecompressedArchiveEntry,
  parseImportedNames,
  remapExternalLinkIndicesInFormula,
  rewriteFormulaDefinedNames,
  selectNamesForCleanup,
  validateDefinedName,
  writeWorkbookChanges,
  DEFAULT_CLEANUP_RULE,
} from '../src/core';

const enc = new TextEncoder();

function buildFixtureWorkbook(opts?: {
  includeMacros?: boolean;
  includeSecondUsedExternalLink?: boolean;
}): Uint8Array {
  const includeMacros = opts?.includeMacros ?? true;
  const includeSecondUsedExternalLink = opts?.includeSecondUsedExternalLink ?? true;

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
  ${
    includeSecondUsedExternalLink
      ? '<Override PartName="/xl/externalLinks/externalLink2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>'
      : ''
  }
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
  <Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>
</Types>`;

  const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
  ${
    includeSecondUsedExternalLink
      ? '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink2.xml"/>'
      : ''
  }
</Relationships>`;

  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="利润表" sheetId="1" r:id="rId1"/>
    <sheet name="Summary Sheet" sheetId="2" r:id="rId2"/>
  </sheets>
  <externalReferences>
    <externalReference r:id="rId3"/>
    ${includeSecondUsedExternalLink ? '<externalReference r:id="rId4"/>' : ''}
  </externalReferences>
  <definedNames>
    <definedName name="Revenue" comment="Core revenue range">'利润表'!$B$2:$B$10</definedName>
    <definedName name="RevenueTotal">SUM(Revenue)</definedName>
    <definedName name="TaxRate">0.13</definedName>
    <definedName name="TaxRate" localSheetId="1">0.06</definedName>
    <definedName name="BrokenLink">'利润表'!#REF!</definedName>
    <definedName name="GhostExternal" hidden="1">[1]Sheet1!$A$1:$A$5</definedName>
    <definedName name="UnusedNote">100</definedName>
    <definedName name="ChartSeriesRange">'利润表'!$C$2:$C$10</definedName>
    <definedName name="PivotDataSource">'利润表'!$A$1:$D$20</definedName>
    <definedName name="_xlnm.Print_Area" localSheetId="0">'利润表'!$A$1:$F$40</definedName>
  </definedNames>
  <calcPr calcId="191029"/>
</workbook>`;

  const sheet1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>SUM(Revenue)*TaxRate</f><v>130</v></c>
      <c r="B1"><f>IF(A1&gt;0,"Revenue",RevenueTotal)</f><v>100</v></c>
      <c r="C1"><f>'Summary Sheet'!TaxRate*100</f><v>6</v></c>
      ${
        includeSecondUsedExternalLink
          ? '<c r="D1"><f>[2]Budget!$A$1</f><v>999</v></c>'
          : ''
      }
    </row>
  </sheetData>
  <conditionalFormatting sqref="B2:B10">
    <cfRule type="expression" priority="1"><formula>B2&gt;AVERAGE(Revenue)</formula></cfRule>
  </conditionalFormatting>
  <dataValidations count="1">
    <dataValidation type="list" sqref="E2:E10"><formula1>=Revenue</formula1></dataValidation>
  </dataValidations>
</worksheet>`;

  const sheet2Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>TaxRate*200</f><v>12</v></c>
    </row>
  </sheetData>
</worksheet>`;

  const chart1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>ChartSeriesRange</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart>
</c:chartSpace>`;

  const pivotCacheXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cacheSource type="worksheet"><worksheetSource name="PivotDataSource"/></cacheSource>
</pivotCacheDefinition>`;

  const extLink1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>`;
  const extLink1Rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///C:/temp/OldGhostBook.xlsx" TargetMode="External"/></Relationships>`;

  const files: Record<string, Uint8Array> = {
    '[Content_Types].xml': enc.encode(contentTypes),
    'xl/workbook.xml': enc.encode(workbookXml),
    'xl/_rels/workbook.xml.rels': enc.encode(wbRels),
    'xl/worksheets/sheet1.xml': enc.encode(sheet1Xml),
    'xl/worksheets/sheet2.xml': enc.encode(sheet2Xml),
    'xl/charts/chart1.xml': enc.encode(chart1Xml),
    'xl/pivotCache/pivotCacheDefinition1.xml': enc.encode(pivotCacheXml),
    'xl/externalLinks/externalLink1.xml': enc.encode(extLink1Xml),
    'xl/externalLinks/_rels/externalLink1.xml.rels': enc.encode(extLink1Rels),
    'xl/styles.xml': enc.encode('<styleSheet custom-sentinel="preserve-bytes-123"/>'),
  };

  if (includeSecondUsedExternalLink) {
    files['xl/externalLinks/externalLink2.xml'] = enc.encode(extLink1Xml);
    files['xl/externalLinks/_rels/externalLink2.xml.rels'] = enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="ActiveBudget.xlsx" TargetMode="External"/></Relationships>`,
    );
  }

  if (includeMacros) {
    files['xl/vbaProject.bin'] = new Uint8Array([0xde, 0xad, 0xbe, 0xef, 0x01, 0x02, 0x03, 0x04]);
  }

  return zipSync(files);
}

describe('formulaTokenizer', () => {
  it('ignores string literals, similar prefixes, table structured refs, and respects scope shadowing', () => {
    const targets = [
      { id: 'rev', name: 'Revenue', localSheetId: null },
      { id: 'tax_wb', name: 'TaxRate', localSheetId: null },
      { id: 'tax_s2', name: 'TaxRate', localSheetId: 1 },
    ];
    const sheets = new Map([
      ['sheet1', 0],
      ['summary sheet', 1],
    ]);

    const formula = 'IF(Table1[Revenue]>0, "Revenue", Revenue + RevenueTotal + TaxRate + \'Summary Sheet\'!TaxRate)';
    const hitsOnSheet1 = findDefinedNamesInFormula(formula, targets, sheets, 0);
    expect(hitsOnSheet1.map((h) => h.targetId)).toEqual(['rev', 'tax_wb', 'tax_s2']);

    // On Sheet2 (index 1), unqualified TaxRate shadows workbook TaxRate
    const hitsOnSheet2 = findDefinedNamesInFormula('TaxRate * 2', targets, sheets, 1);
    expect(hitsOnSheet2.map((h) => h.targetId)).toEqual(['tax_s2']);

    // Rewrite only workbook TaxRate and Revenue without touching "Revenue" or RevenueTotal or Sheet2's TaxRate
    const rewritten = rewriteFormulaDefinedNames(
      formula,
      targets,
      new Map([
        ['rev', 'NetRevenue'],
        ['tax_wb', 'GlobalTaxRate'],
      ]),
      sheets,
      0,
    );
    expect(rewritten.count).toBe(2);
    expect(rewritten.formula).toBe(
      'IF(Table1[Revenue]>0, "Revenue", NetRevenue + RevenueTotal + GlobalTaxRate + \'Summary Sheet\'!TaxRate)',
    );
  });

  it('remaps external link indices safely without corrupting structured refs or strings', () => {
    const formula = 'SUM([2]Budget!$A$1, \'[2]Q1 Sheet\'!B2) + Table1[2] + "[2]"';
    const remapped = remapExternalLinkIndicesInFormula(formula, new Map([[2, 1]]));
    expect(remapped.count).toBe(2);
    expect(remapped.formula).toBe('SUM([1]Budget!$A$1, \'[1]Q1 Sheet\'!B2) + Table1[2] + "[2]"');
  });
});

describe('nameValidation', () => {
  it('validates Excel/WPS naming constraints accurately', () => {
    const existing = new Set(['__WB__:revenue']);
    expect(validateDefinedName('销售总额_2026', existing, null).valid).toBe(true);
    expect(validateDefinedName('Revenue', existing, null).errorCode).toBe('duplicate');
    expect(validateDefinedName('Revenue', existing, 0).valid).toBe(true); // different scope OK
    expect(validateDefinedName('A1', existing, null).errorCode).toBe('cellAddress');
    expect(validateDefinedName('XFD1048576', existing, null).errorCode).toBe('cellAddress');
    expect(validateDefinedName('R1C1', existing, null).errorCode).toBe('cellAddress');
    expect(validateDefinedName('C', existing, null).errorCode).toBe('reservedWord');
    expect(validateDefinedName('123Bad', existing, null).errorCode).toBe('invalidStart');
    expect(validateDefinedName('Has Space', existing, null).errorCode).toBe('invalidChars');
  });
});

describe('ooxmlParser & ooxmlWriter end-to-end', () => {
  it('detects all 5 diagnostic categories, built-in protection, and L1+L2 references', () => {
    const bytes = buildFixtureWorkbook();
    const analysis = analyzeWorkbook(bytes, 'report.xlsm');

    expect(analysis.hasMacros).toBe(true);
    expect(analysis.sheets).toHaveLength(2);
    expect(analysis.externalLinks).toHaveLength(2);
    expect(analysis.externalLinks[0].target).toContain('OldGhostBook.xlsx');
    expect(analysis.names).toHaveLength(10);

    const byKey = (name: string, scope?: number | null) =>
      analysis.names.find(
        (n) => n.name === name && (scope === undefined || n.localSheetId === scope),
      )!;

    // Revenue referenced by: cell A1, definedName RevenueTotal, conditionalFormatting, dataValidation (not "Revenue" string!)
    const rev = byKey('Revenue');
    expect(rev.references.map((r) => r.sourceType).sort()).toEqual([
      'cell',
      'conditionalFormatting',
      'dataValidation',
      'definedName',
    ]);
    expect(rev.categories).toEqual([]);

    // TaxRate conflict across scopes + scope shadowing
    const taxWb = byKey('TaxRate', null);
    const taxS2 = byKey('TaxRate', 1);
    expect(taxWb.categories).toContain('conflict');
    expect(taxS2.categories).toContain('conflict');
    expect(taxWb.references).toHaveLength(1); // 利润表!A1
    expect(taxS2.references).toHaveLength(2); // 利润表!C1 (qualified) + Summary Sheet!A1 (shadowed)

    // Diagnostics
    expect(byKey('BrokenLink').categories).toContain('error');
    expect(byKey('GhostExternal').categories).toEqual(expect.arrayContaining(['external', 'hidden', 'unused']));
    expect(byKey('UnusedNote').categories).toContain('unused');
    expect(byKey('_xlnm.Print_Area').isBuiltIn).toBe(true);
    expect(byKey('_xlnm.Print_Area').categories).toEqual(['builtin']);

    // L2 chart & pivot references prevent false "unused" diagnosis
    const chartName = byKey('ChartSeriesRange');
    expect(chartName.categories).not.toContain('unused');
    expect(chartName.references).toHaveLength(1);
    expect(chartName.references[0].sourceType).toBe('chart');
    expect(chartName.references[0].rewritable).toBe(true);

    const pivotName = byKey('PivotDataSource');
    expect(pivotName.categories).not.toContain('unused');
    expect(pivotName.references).toHaveLength(1);
    expect(pivotName.references[0].sourceType).toBe('pivotTable');
    expect(pivotName.references[0].rewritable).toBe(false);
  });

  it('surgically cleans names, renames L1+chart formulas, removes orphan externalLink1, remaps [2]->[1], sets fullCalcOnLoad, and preserves VBA bytes', () => {
    const originalBytes = buildFixtureWorkbook({
      includeMacros: true,
      includeSecondUsedExternalLink: true,
    });
    const analysis = analyzeWorkbook(originalBytes, 'report.xlsm');

    // Remove BrokenLink and GhostExternal via default cleanup rule
    const toRemove = selectNamesForCleanup(analysis.names, DEFAULT_CLEANUP_RULE);
    expect(toRemove.map((n) => n.name).sort()).toEqual(['BrokenLink', 'GhostExternal']);

    const removeIds = new Set(toRemove.map((n) => n.id));
    const drafts = entriesToDrafts(analysis.names.filter((n) => !removeIds.has(n.id)));

    // Rename Revenue -> GrossRevenue, ChartSeriesRange -> SalesChartData, PivotDataSource -> NewPivotData
    for (const d of drafts) {
      if (d.name === 'Revenue') d.name = 'GrossRevenue';
      if (d.name === 'ChartSeriesRange') d.name = 'SalesChartData';
      if (d.name === 'PivotDataSource') d.name = 'NewPivotData';
    }

    const result = writeWorkbookChanges(originalBytes, {
      drafts,
      removeOrphanExternalLinks: true,
    });

    expect(result.summary.removedCount).toBe(2);
    expect(result.summary.renamedCount).toBe(3);
    expect(result.summary.removedExternalLinkCount).toBe(1);
    expect(result.summary.remappedExternalLinkCount).toBe(1);
    expect(result.summary.setFullCalcOnLoad).toBe(true);
    expect(result.summary.pivotWarnings).toHaveLength(1);
    expect(result.summary.pivotWarnings[0].oldName).toBe('PivotDataSource');

    // Inspect resulting ZIP byte-for-byte
    const outFiles = unzipSync(result.bytes);
    const origFiles = unzipSync(originalBytes);

    // Untouched binary VBA & styles preserved byte-for-byte
    expect(outFiles['xl/vbaProject.bin']).toEqual(origFiles['xl/vbaProject.bin']);
    expect(outFiles['xl/styles.xml']).toEqual(origFiles['xl/styles.xml']);

    // Orphan externalLink1 removed; externalLink2 remains
    expect(outFiles['xl/externalLinks/externalLink1.xml']).toBeUndefined();
    expect(outFiles['xl/externalLinks/_rels/externalLink1.xml.rels']).toBeUndefined();
    expect(outFiles['xl/externalLinks/externalLink2.xml']).toBeDefined();

    // Workbook XML has fullCalcOnLoad="1" and only rId4 externalReference
    const outWbXml = decodeUtf8(outFiles['xl/workbook.xml']);
    expect(outWbXml).toContain('fullCalcOnLoad="1"');
    expect(outWbXml).not.toContain('rId3');
    expect(outWbXml).toContain('rId4');
    expect(outWbXml).toContain('SUM(GrossRevenue)');

    // Sheet1 formulas rewritten accurately & [2] remapped to [1]
    const outSheet1 = decodeUtf8(outFiles['xl/worksheets/sheet1.xml']);
    expect(outSheet1).toContain('<f>SUM(GrossRevenue)*TaxRate</f>');
    expect(outSheet1).toContain('<f>IF(A1&gt;0,"Revenue",RevenueTotal)</f>');
    expect(outSheet1).toContain('<f>[1]Budget!$A$1</f>');
    expect(outSheet1).toContain('<formula>B2&gt;AVERAGE(GrossRevenue)</formula>');
    expect(outSheet1).toContain('<formula1>=GrossRevenue</formula1>');

    // Chart formula rewritten
    const outChart1 = decodeUtf8(outFiles['xl/charts/chart1.xml']);
    expect(outChart1).toContain('<c:f>SalesChartData</c:f>');

    // Re-analyze output file cleanly
    const reAnalysis = analyzeWorkbook(result.bytes, 'report_cleaned.xlsm');
    expect(reAnalysis.names).toHaveLength(8);
    expect(reAnalysis.externalLinks).toHaveLength(1);
    expect(reAnalysis.externalLinks[0].target).toContain('ActiveBudget.xlsx');
    expect(reAnalysis.summary.error).toBe(0);
    expect(reAnalysis.summary.external).toBe(0);
  });

  it('throws friendly OoxmlError on legacy .xls and binary .xlsb files', () => {
    const ole2Header = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]);
    expect(() => analyzeWorkbook(ole2Header, 'legacy.xls')).toThrowError(OoxmlError);
    try {
      analyzeWorkbook(ole2Header, 'legacy.xls');
    } catch (err) {
      expect((err as OoxmlError).code).toBe('LEGACY_XLS_OR_ENCRYPTED');
    }

    const fakeXlsb = zipSync({ 'xl/workbook.bin': new Uint8Array([1, 2, 3]) });
    try {
      analyzeWorkbook(fakeXlsb, 'binary.xlsb');
    } catch (err) {
      expect((err as OoxmlError).code).toBe('BINARY_XLSB');
    }
  });

  it('tracks shared formula ranges, upstream dependencies, out-of-range localSheetId, and rewrites cross-sheet formulas when narrowing scope', () => {
    const wbXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="利润表" sheetId="1" r:id="rId1"/>
    <sheet name="Summary Sheet" sheetId="2" r:id="rId2"/>
  </sheets>
  <definedNames>
    <definedName name="BasePrice">100</definedName>
    <definedName name="NetPrice">BasePrice*0.9</definedName>
    <definedName name="BadScope" localSheetId="9">123</definedName>
  </definedNames>
</workbook>`;
    const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>`;
    const sheet1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="2"><c r="B2"><f t="shared" ref="B2:B50" si="0">BasePrice*A2</f></c></row>
    <row r="3"><c r="B3"><f t="shared" si="0"/></c></row>
  </sheetData>
</worksheet>`;
    const sheet2Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><f>BasePrice+1</f></c></row>
  </sheetData>
</worksheet>`;

    const zipBytes = zipSync({
      'xl/workbook.xml': enc.encode(wbXml),
      'xl/_rels/workbook.xml.rels': enc.encode(wbRels),
      'xl/worksheets/sheet1.xml': enc.encode(sheet1Xml),
      'xl/worksheets/sheet2.xml': enc.encode(sheet2Xml),
    });

    const analysis = analyzeWorkbook(zipBytes, 'scope-test.xlsx');
    const basePrice = analysis.names.find((n) => n.name === 'BasePrice')!;
    const netPrice = analysis.names.find((n) => n.name === 'NetPrice')!;
    const badScope = analysis.names.find((n) => n.name === 'BadScope')!;

    // Shared formula range preserved in location
    expect(basePrice.references.some((r) => r.location === 'B2 (shared B2:B50)')).toBe(true);
    // Upstream dependency tracked
    expect(netPrice.dependencies.map((d) => d.targetName)).toEqual(['BasePrice']);
    // Out-of-range localSheetId flagged as error
    expect(badScope.categories).toContain('error');
    expect(badScope.errorTokens).toContain('#INVALID_SCOPE');

    // Narrow BasePrice from Workbook scope to "Summary Sheet" (index 1)
    const drafts = entriesToDrafts(analysis.names);
    const bpDraft = drafts.find((d) => d.name === 'BasePrice')!;
    bpDraft.localSheetId = 1;

    const written = writeWorkbookChanges(zipBytes, {
      drafts,
      removeOrphanExternalLinks: false,
    });
    const outFiles = unzipSync(written.bytes);
    const outSheet1 = decodeUtf8(outFiles['xl/worksheets/sheet1.xml']);
    const outSheet2 = decodeUtf8(outFiles['xl/worksheets/sheet2.xml']);
    const outWb = decodeUtf8(outFiles['xl/workbook.xml']);

    // Sheet1 (different sheet) gets 'Summary Sheet'!BasePrice prefix
    expect(outSheet1).toContain("'Summary Sheet'!BasePrice*A2");
    // Sheet2 (same sheet as new scope) stays unqualified BasePrice
    expect(outSheet2).toContain('<f>BasePrice+1</f>');
    // Workbook-level NetPrice also gets qualified prefix
    expect(outWb).toContain("'Summary Sheet'!BasePrice*0.9");
  });

  it('detects and safely rewrites x14 dataValidation/sparklines, chartEx, form controls, drawings, queryTables, and 3-way scope moves', () => {
    const wbXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="SheetA" sheetId="1" r:id="rId1"/>
    <sheet name="Sheet B" sheetId="2" r:id="rId2"/>
  </sheets>
  <definedNames>
    <definedName name="DropList">SheetA!$A$1:$A$5</definedName>
    <definedName name="SparkData">SheetA!$B$1:$B$5</definedName>
    <definedName name="ExChartVal">SheetA!$C$1:$C$5</definedName>
    <definedName name="CtrlRange">SheetA!$D$1:$D$5</definedName>
    <definedName name="ShapeRef">SheetA!$E$1</definedName>
    <definedName name="PowerQueryTbl">SheetA!$F$1:$G$10</definedName>
    <definedName name="LocalA" localSheetId="0">10</definedName>
    <definedName name="MoveMe" localSheetId="0">20</definedName>
  </definedNames>
</workbook>`;
    const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>`;
    const sheet1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><f>LocalA + MoveMe</f></c></row>
  </sheetData>
  <extLst>
    <ext><x14:dataValidations><x14:dataValidation type="list"><x14:formula1><xm:f>DropList</xm:f></x14:formula1><xm:sqref>H1:H10</xm:sqref></x14:dataValidation></x14:dataValidations></ext>
    <ext><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>SparkData</xm:f><xm:sqref>I1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>
  </extLst>
</worksheet>`;
    const sheet2Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><f>SheetA!LocalA + SheetA!MoveMe</f></c></row>
  </sheetData>
</worksheet>`;
    const chartExXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
  <cx:chartData><cx:data><cx:numDim><cx:f>ExChartVal</cx:f></cx:numDim></cx:data></cx:chartData>
</cx:chartSpace>`;
    const ctrlPropXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="Drop" fmlaRange="CtrlRange"/>`;
    const drawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">
  <xdr:twoCellAnchor><xdr:sp textlink="=ShapeRef"/></xdr:twoCellAnchor>
</xdr:wsDr>`;
    const queryTableXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PowerQueryTbl"/>`;

    const bytes = zipSync({
      'xl/workbook.xml': enc.encode(wbXml),
      'xl/_rels/workbook.xml.rels': enc.encode(wbRels),
      'xl/worksheets/sheet1.xml': enc.encode(sheet1Xml),
      'xl/worksheets/sheet2.xml': enc.encode(sheet2Xml),
      'xl/charts/chartEx1.xml': enc.encode(chartExXml),
      'xl/ctrlProps/ctrlProp1.xml': enc.encode(ctrlPropXml),
      'xl/drawings/drawing1.xml': enc.encode(drawingXml),
      'xl/queryTables/queryTable1.xml': enc.encode(queryTableXml),
    });

    const analysis = analyzeWorkbook(bytes, 'modern-excel.xlsx');
    const get = (name: string) => analysis.names.find((n) => n.name === name)!;

    // None of these modern references should be misclassified as unused!
    expect(get('DropList').categories).not.toContain('unused');
    expect(get('DropList').references[0].sourceType).toBe('dataValidation');
    expect(get('SparkData').categories).not.toContain('unused');
    expect(get('SparkData').references[0].sourceType).toBe('sparkline');
    expect(get('ExChartVal').categories).not.toContain('unused');
    expect(get('ExChartVal').references[0].sourceType).toBe('chart');
    expect(get('CtrlRange').categories).not.toContain('unused');
    expect(get('CtrlRange').references[0].sourceType).toBe('control');
    expect(get('ShapeRef').categories).not.toContain('unused');
    expect(get('ShapeRef').references[0].sourceType).toBe('control');
    expect(get('PowerQueryTbl').categories).not.toContain('unused');
    expect(get('PowerQueryTbl').references[0].sourceType).toBe('queryTable');

    // Rename DropList + ExChartVal; widen LocalA (SheetA -> Workbook); move MoveMe (SheetA -> Sheet B)
    const drafts = entriesToDrafts(analysis.names);
    drafts.find((d) => d.name === 'DropList')!.name = 'NewDropList';
    drafts.find((d) => d.name === 'ExChartVal')!.name = 'NewExChartVal';
    drafts.find((d) => d.name === 'LocalA')!.localSheetId = null;
    drafts.find((d) => d.name === 'MoveMe')!.localSheetId = 1;

    const written = writeWorkbookChanges(bytes, { drafts, removeOrphanExternalLinks: false });
    const outFiles = unzipSync(written.bytes);
    const outS1 = decodeUtf8(outFiles['xl/worksheets/sheet1.xml']);
    const outS2 = decodeUtf8(outFiles['xl/worksheets/sheet2.xml']);
    const outEx = decodeUtf8(outFiles['xl/charts/chartEx1.xml']);

    // x14:formula1><xm:f> wrapper must remain intact (not entity-escaped!)
    expect(outS1).toContain('<x14:formula1><xm:f>NewDropList</xm:f></x14:formula1>');
    expect(outEx).toContain('<cx:f>NewExChartVal</cx:f>');

    // 3-way scope transitions:
    // SheetA: LocalA stays LocalA (now workbook); MoveMe becomes 'Sheet B'!MoveMe
    expect(outS1).toContain("<f>LocalA + 'Sheet B'!MoveMe</f>");
    // Sheet B: SheetA!LocalA stripped to LocalA; SheetA!MoveMe stripped to MoveMe (now local to Sheet B!)
    expect(outS2).toContain('<f>LocalA + MoveMe</f>');
  });

  it('inlines referenced defined names safely with smart parenthesization before deleting them', () => {
    const wbXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="利润表" sheetId="1" r:id="rId1"/>
    <sheet name="Summary Sheet" sheetId="2" r:id="rId2"/>
  </sheets>
  <definedNames>
    <definedName name="Revenue">'利润表'!$B$2:$B$10</definedName>
    <definedName name="TotalCost">'利润表'!$C$2+'利润表'!$D$2</definedName>
    <definedName name="LocalTax" localSheetId="1">0.06</definedName>
  </definedNames>
</workbook>`;
    const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>`;
    const sheet1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>SUM(Revenue)</f></c>
      <c r="B1"><f>2*TotalCost</f></c>
      <c r="C1"><f>'Summary Sheet'!LocalTax*100</f></c>
    </row>
  </sheetData>
</worksheet>`;
    const sheet2Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`;

    const bytes = zipSync({
      'xl/workbook.xml': enc.encode(wbXml),
      'xl/_rels/workbook.xml.rels': enc.encode(wbRels),
      'xl/worksheets/sheet1.xml': enc.encode(sheet1Xml),
      'xl/worksheets/sheet2.xml': enc.encode(sheet2Xml),
    });

    const analysis = analyzeWorkbook(bytes, 'inline-test.xlsx');
    const inlineIds = analysis.names.map((n) => n.id);
    const written = writeWorkbookChanges(bytes, {
      drafts: [],
      inlineDeletedIds: inlineIds,
      removeOrphanExternalLinks: false,
    });

    expect(written.summary.inlinedCount).toBe(3);
    expect(written.summary.removedCount).toBe(3);
    expect(written.summary.rewrittenFormulaCount).toBe(3);
    expect(written.summary.setFullCalcOnLoad).toBe(true);

    const outFiles = unzipSync(written.bytes);
    const outS1 = decodeUtf8(outFiles['xl/worksheets/sheet1.xml']);
    // Atomic range stays clean without extra parens
    expect(outS1).toContain("<f>SUM('利润表'!$B$2:$B$10)</f>");
    // Compound expression gets wrapped in parens to preserve operator precedence!
    expect(outS1).toContain("<f>2*('利润表'!$C$2+'利润表'!$D$2)</f>");
    // Qualified sheet prefix stripped cleanly on inline
    expect(outS1).toContain('<f>0.06*100</f>');
  });
});

describe('ioFormat CSV/JSON export & import + batch reports', () => {
  it('round-trips CSV and JSON exports cleanly', () => {
    const analysis = analyzeWorkbook(buildFixtureWorkbook(), 'sample.xlsx');
    const csv = exportNamesToCsv(analysis);
    const json = exportNamesToJson(analysis);

    const fromCsv = parseImportedNames(csv, 'csv');
    const fromJson = parseImportedNames(json, 'json');

    expect(fromCsv).toHaveLength(analysis.names.length);
    expect(fromJson).toHaveLength(analysis.names.length);
    expect(fromCsv[0].name).toBe('Revenue');
    expect(fromCsv[0].refersTo).toBe("'利润表'!$B$2:$B$10");
    expect(fromJson[0].comment).toBe('Core revenue range');
  });

  it('generates safe cleaned filenames and batch reports', () => {
    expect(buildCleanedFileName('2026年报底稿.xlsm')).toBe('2026年报底稿_cleaned.xlsm');
    const md = buildBatchReportMarkdown([
      { fileName: 'a.xlsx', status: 'cleaned', healthScoreBefore: 60 },
      { fileName: 'b.xls', status: 'error', errorMessage: 'Unsupported' },
    ]);
    const csv = buildBatchReportCsv([
      { fileName: 'a.xlsx', status: 'cleaned', healthScoreBefore: 60 },
    ]);
    expect(md).toContain('a.xlsx');
    expect(md).toContain('b.xls');
    expect(csv).toContain('FileName,Status');
  });
});

describe('v2.2 Batch 1: Golden Parity & Core OOXML Hardening', () => {
  it('matches shared TS<->Rust Excel formula golden parity fixture', () => {
    const raw = readFileSync(
      resolve(__dirname, 'fixtures/excel-formula-parity.json'),
      'utf-8',
    );
    const fixture = JSON.parse(raw) as {
      sheetPrefixCases: Array<{ sheet: string; expected: string }>;
      inlineExpressionCases: Array<{ refersTo: string; expected: string }>;
      rewriteCases: Array<{
        label: string;
        formula: string;
        oldName: string;
        newName: string;
        oldScopeSheet: string | null;
        newScopeSheet: string | null;
        currentSheet: string;
        shadowingSheets: string[];
        expectedFormula: string;
        expectedCount: number;
      }>;
      indirectCases: Array<{
        label: string;
        formula: string;
        candidates: string[];
        currentSheet: string;
        expectedNames: string[];
      }>;
    };

    for (const c of fixture.sheetPrefixCases) {
      expect(formatExcelSheetPrefix(c.sheet), c.sheet).toBe(c.expected);
    }

    for (const c of fixture.inlineExpressionCases) {
      expect(formatInlineExpression(c.refersTo), c.refersTo).toBe(c.expected);
    }

    for (const c of fixture.rewriteCases) {
      const sheetNames = Array.from(
        new Set(
          [
            'Sheet1',
            'Sheet3',
            'Summary Sheet',
            '利润表',
            'FY2026',
            c.currentSheet,
            ...(c.oldScopeSheet ? [c.oldScopeSheet] : []),
            ...(c.newScopeSheet ? [c.newScopeSheet] : []),
            ...c.shadowingSheets,
          ],
        ),
      );
      const sheetNameToIndex = new Map<string, number>();
      const sheetIndexToName = new Map<number, string>();
      sheetNames.forEach((s, idx) => {
        sheetNameToIndex.set(s.toLowerCase(), idx);
        sheetIndexToName.set(idx, s);
      });

      const oldScopeIdx =
        c.oldScopeSheet !== null ? sheetNameToIndex.get(c.oldScopeSheet.toLowerCase())! : null;
      const newScopeIdx =
        c.newScopeSheet !== null ? sheetNameToIndex.get(c.newScopeSheet.toLowerCase())! : null;
      const curSheetIdx = sheetNameToIndex.get(c.currentSheet.toLowerCase())!;

      const targets = [
        { id: 'target', name: c.oldName, localSheetId: oldScopeIdx },
        ...c.shadowingSheets.map((sh, i) => ({
          id: `shadow_${i}`,
          name: c.oldName,
          localSheetId: sheetNameToIndex.get(sh.toLowerCase())!,
        })),
      ];

      const scopeChanged = oldScopeIdx !== newScopeIdx;
      const renameMap = new Map([
        [
          'target',
          {
            newName: c.newName,
            scopeChanged,
            oldLocalSheetId: oldScopeIdx,
            newLocalSheetId: newScopeIdx,
          },
        ],
      ]);

      const res = rewriteFormulaDefinedNames(
        c.formula,
        targets,
        renameMap,
        sheetNameToIndex,
        curSheetIdx,
        sheetIndexToName,
      );
      expect(res.formula, c.label).toBe(c.expectedFormula);
      expect(res.count, c.label).toBe(c.expectedCount);
    }

    for (const c of fixture.indirectCases) {
      const sheetMap = new Map<string, number>([[c.currentSheet.toLowerCase(), 0]]);
      const targets = c.candidates.map((name, idx) => ({
        id: `n_${idx}`,
        name,
        localSheetId: null,
      }));
      const hits = findIndirectNameRefsInFormula(c.formula, targets, sheetMap, 0);
      const matchedNames = hits
        .map((h) => targets.find((t) => t.id === h.targetId)!.name)
        .sort();
      expect(matchedNames, c.label).toEqual([...c.expectedNames].sort());
    }
  });

  it('handles XML edge cases: > inside attribute values, out-of-range numeric entities, overlapping guard', () => {
    const xml = `<workbook><definedNames><definedName name="Cond" comment="val > 0">1</definedName></definedNames></workbook>`;
    const els = findElementsByLocalName(xml, 'definedName');
    expect(els).toHaveLength(1);
    expect(els[0].attrs['comment']).toBe('val > 0');
    expect(els[0].innerXml).toBe('1');

    expect(decodeXmlEntities('ok &#x110000; &#99999999; &amp;')).toBe(
      'ok &#x110000; &#99999999; &',
    );
    expect(() =>
      applyTextReplacements('abcdef', [
        { start: 1, end: 4, replacement: 'X' },
        { start: 3, end: 5, replacement: 'Y' },
      ]),
    ).toThrow(/Overlapping/);

    // Built-in parity with Rust COM
    expect(isBuiltInName('Print_Area')).toBe(true);
    expect(isBuiltInName('_FilterDatabase')).toBe(true);
    expect(isBuiltInName('Database')).toBe(true);
  });

  it('keeps externalLink when an inline-deleted name injects [1] into a worksheet & expands chained inlines', () => {
    const contentTypes = `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>`;
    const wbRels = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>`;
    const wbXml = `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId2"/></externalReferences>
  <definedNames>
    <definedName name="BaseExt">[1]Budget!$A$1</definedName>
    <definedName name="DerivedExt">BaseExt+10</definedName>
  </definedNames>
</workbook>`;
    const sheet1Xml = `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><f>2*DerivedExt</f></c></row></sheetData>
</worksheet>`;

    const bytes = zipSync({
      '[Content_Types].xml': enc.encode(contentTypes),
      'xl/workbook.xml': enc.encode(wbXml),
      'xl/_rels/workbook.xml.rels': enc.encode(wbRels),
      'xl/worksheets/sheet1.xml': enc.encode(sheet1Xml),
      'xl/externalLinks/externalLink1.xml': enc.encode('<externalLink/>'),
    });

    const analysis = analyzeWorkbook(bytes, 'chained-ext.xlsx');
    const written = writeWorkbookChanges(bytes, {
      drafts: [],
      inlineDeletedIds: analysis.names.map((n) => n.id),
      removeOrphanExternalLinks: true,
    });

    const outFiles = unzipSync(written.bytes);
    const outS1 = decodeUtf8(outFiles['xl/worksheets/sheet1.xml']);
    // Chained inline expanded BaseExt inside DerivedExt AND kept externalLink1 alive!
    expect(outS1).toContain('<f>2*([1]Budget!$A$1+10)</f>');
    expect(written.summary.removedExternalLinkCount).toBe(0);
    expect(outFiles['xl/externalLinks/externalLink1.xml']).toBeDefined();
  });

  it('scans and rewrites Excel Table calculatedColumnFormula & totalsRowFormula and handles prefixed <x:workbook>', () => {
    const wbRels = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`;
    const s1Rels = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdT1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>`;
    const wbXml = `<?xml version="1.0" encoding="UTF-8"?>
<x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <x:sheets><x:sheet name="Sales" sheetId="1" r:id="rId1"/></x:sheets>
  <x:definedNames>
    <x:definedName name="VatRate" localSheetId="0">0.13</x:definedName>
  </x:definedNames>
</x:workbook>`;
    const sheet1Xml = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`;
    const table1Xml = `<?xml version="1.0" encoding="UTF-8"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="SalesTable" displayName="SalesTable" ref="A1:C5">
  <tableColumns count="2">
    <tableColumn id="1" name="Amount"/>
    <tableColumn id="2" name="Tax">
      <calculatedColumnFormula>SalesTable[[#This Row],[Amount]]*VatRate</calculatedColumnFormula>
      <totalsRowFormula>SUM([Amount])*VatRate</totalsRowFormula>
    </tableColumn>
  </tableColumns>
</table>`;

    const bytes = zipSync({
      'xl/workbook.xml': enc.encode(wbXml),
      'xl/_rels/workbook.xml.rels': enc.encode(wbRels),
      'xl/worksheets/sheet1.xml': enc.encode(sheet1Xml),
      'xl/worksheets/_rels/sheet1.xml.rels': enc.encode(s1Rels),
      'xl/tables/table1.xml': enc.encode(table1Xml),
    });

    const analysis = analyzeWorkbook(bytes, 'table-prefixed.xlsx');
    const vat = analysis.names.find((n) => n.name === 'VatRate');
    expect(vat).toBeDefined();
    expect(vat?.categories).not.toContain('unused');
    expect(vat?.references).toHaveLength(2);
    expect(vat?.references[0].sourceType).toBe('table');

    const drafts = entriesToDrafts(analysis.names);
    drafts[0].name = 'TaxPct';
    const written = writeWorkbookChanges(bytes, {
      drafts,
      removeOrphanExternalLinks: false,
    });

    const outFiles = unzipSync(written.bytes);
    const outWb = decodeUtf8(outFiles['xl/workbook.xml']);
    const outTable = decodeUtf8(outFiles['xl/tables/table1.xml']);
    expect(outWb).toContain('<x:definedName name="TaxPct" localSheetId="0">0.13</x:definedName>');
    expect(outWb).toContain('<x:calcPr fullCalcOnLoad="1"/>');
    expect(outTable).toContain(
      '<calculatedColumnFormula>SalesTable[[#This Row],[Amount]]*TaxPct</calculatedColumnFormula>',
    );
    expect(outTable).toContain('<totalsRowFormula>SUM([Amount])*TaxPct</totalsRowFormula>');
  });

  it('emits pivotWarnings when a PivotTable-referenced name is deleted or scope-changed', () => {
    const bytes = buildFixtureWorkbook();
    const analysis = analyzeWorkbook(bytes, 'pivot-warn.xlsx');
    const drafts = entriesToDrafts(analysis.names).filter((d) => d.name !== 'PivotDataSource');
    const written = writeWorkbookChanges(bytes, {
      drafts,
      removeOrphanExternalLinks: false,
    });
    expect(written.summary.pivotWarnings).toHaveLength(1);
    expect(written.summary.pivotWarnings[0]).toMatchObject({
      oldName: 'PivotDataSource',
      newName: '',
    });
  });

  it('handles 3,000+ defined names, 10,000 value cells, and stores pre-compressed media at level 0', () => {
    const namesXml: string[] = [];
    for (let i = 0; i < 3000; i++) {
      namesXml.push(`<definedName name="Metric_${i}">Sheet1!$A$${i + 1}</definedName>`);
    }
    const cellsXml: string[] = [];
    for (let r = 1; r <= 10000; r++) {
      if (r <= 100) {
        cellsXml.push(`<row r="${r}"><c r="A${r}"><f>Metric_${r - 1}*2</f><v>${r}</v></c></row>`);
      } else {
        cellsXml.push(`<row r="${r}"><c r="A${r}"><v>${r}</v></c></row>`);
      }
    }
    const wbXml = `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <definedNames>${namesXml.join('')}</definedNames>
</workbook>`;
    const wbRels = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`;
    const sheet1Xml = `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>${cellsXml.join('')}</sheetData>
</worksheet>`;
    const fakePng = new Uint8Array(64 * 1024);
    for (let i = 0; i < fakePng.length; i++) fakePng[i] = (i * 37) & 0xff;

    const bytes = zipSync({
      'xl/workbook.xml': enc.encode(wbXml),
      'xl/_rels/workbook.xml.rels': enc.encode(wbRels),
      'xl/worksheets/sheet1.xml': enc.encode(sheet1Xml),
      'xl/media/image1.png': [fakePng, { level: 0 }],
    });

    const t0 = performance.now();
    const analysis = analyzeWorkbook(bytes, 'heavy-3000.xlsx');
    const parseMs = performance.now() - t0;
    expect(analysis.names).toHaveLength(3000);
    expect(analysis.names[0].references).toHaveLength(1);
    expect(analysis.names[500].categories).toContain('unused');
    expect(parseMs).toBeLessThan(3000);

    expect(isPrecompressedArchiveEntry('xl/media/image1.png')).toBe(true);
    expect(isPrecompressedArchiveEntry('xl/worksheets/sheet1.xml')).toBe(false);

    const drafts = entriesToDrafts(analysis.names);
    drafts[0].name = 'Metric_0_Renamed';
    const written = writeWorkbookChanges(bytes, {
      drafts,
      removeOrphanExternalLinks: false,
    });
    const outFiles = unzipSync(written.bytes);
    expect(outFiles['xl/media/image1.png']).toEqual(fakePng);
    expect(decodeUtf8(outFiles['xl/worksheets/sheet1.xml'])).toContain('Metric_0_Renamed*2');
  });
});

describe('v2.3 Batch 1: Financial Safety Base (INDIRECT, Shared Formulas, LET/LAMBDA)', () => {
  it('computes real cell counts for shared/array A1 ranges accurately', () => {
    expect(countA1RangeCells('D2:D5000')).toBe(4999);
    expect(countA1RangeCells('A1:C10')).toBe(30);
    expect(countA1RangeCells('AA1:AB2')).toBe(4);
    expect(countA1RangeCells('B5')).toBe(1);
    expect(countA1RangeCells('A1:A5 C1:C5')).toBe(10);
  });

  it('detects INDIRECT dynamic refs, protects them in Smart Clean, and expands shared formula affectedCellCount', () => {
    const wbXml = `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="利润表" sheetId="1" r:id="rId1"/></sheets>
  <definedNames>
    <definedName name="Rev_2025">'利润表'!$B$2:$B$10</definedName>
    <definedName name="Rev_2026">'利润表'!$C$2:$C$10</definedName>
    <definedName name="SharedMetric">'利润表'!$D$1</definedName>
    <definedName name="TaxRate">0.25</definedName>
    <definedName name="TrulyUnused">123</definedName>
  </definedNames>
</workbook>`;
    const wbRels = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`;
    const sheet1Xml = `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>SUM(INDIRECT("Rev_" &amp; $E$1))</f></c>
      <c r="D2"><f t="shared" ref="D2:D5000" si="0">SharedMetric*2</f></c>
      <c r="F1"><f>LET(TaxRate, 0.1, A1 * TaxRate)</f></c>
    </row>
  </sheetData>
</worksheet>`;

    const bytes = zipSync({
      'xl/workbook.xml': enc.encode(wbXml),
      'xl/_rels/workbook.xml.rels': enc.encode(wbRels),
      'xl/worksheets/sheet1.xml': enc.encode(sheet1Xml),
    });

    const analysis = analyzeWorkbook(bytes, 'audit-safety.xlsx');
    const byName = (name: string) => analysis.names.find((n) => n.name === name)!;

    // INDIRECT prefix concat detects Rev_2025 & Rev_2026 as dynamicRef (not unused!)
    expect(byName('Rev_2025').categories).toContain('dynamicRef');
    expect(byName('Rev_2025').categories).not.toContain('unused');
    expect(byName('Rev_2025').references[0].sourceType).toBe('indirect');
    expect(byName('Rev_2025').references[0].rewritable).toBe(false);
    expect(byName('Rev_2026').categories).toContain('dynamicRef');
    expect(analysis.summary.dynamicRef).toBe(2);

    // Shared formula exposes real affected cell count (4,999 cells, not 1!)
    const sharedRef = byName('SharedMetric').references[0];
    expect(sharedRef.sharedRange).toBe('D2:D5000');
    expect(sharedRef.affectedCellCount).toBe(4999);

    // LET(TaxRate, ...) locally shadows TaxRate so outer TaxRate is NOT falsely counted as referenced
    expect(byName('TaxRate').references).toHaveLength(0);
    expect(byName('TaxRate').categories).toContain('unused');

    // Cleanup rule protects dynamicRef names even when removeUnused=true & protectReferenced=false
    const toRemoveProtected = selectNamesForCleanup(analysis.names, {
      ...DEFAULT_CLEANUP_RULE,
      removeUnused: true,
      protectReferenced: false,
      protectDynamicRefs: true,
    }).map((n) => n.name);
    expect(toRemoveProtected).toContain('TrulyUnused');
    expect(toRemoveProtected).toContain('TaxRate');
    expect(toRemoveProtected).not.toContain('Rev_2025');
    expect(toRemoveProtected).not.toContain('Rev_2026');
  });
});
