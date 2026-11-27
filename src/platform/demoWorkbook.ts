import { zipSync } from 'fflate';

const enc = new TextEncoder();

/**
 * Generates a realistic demo .xlsm workbook in memory containing all 5 diagnostic types,
 * built-in Print_Area, L1 formulas + DataValidation + ConditionalFormatting, L2 chart & pivot refs,
 * and an orphaned externalLink so users can explore every feature immediately.
 */
export function generateDemoWorkbookBytes(): Uint8Array {
  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
  <Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>
</Types>`;

  const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>`;

  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="利润表" sheetId="1" r:id="rId1"/>
    <sheet name="汇总分析" sheetId="2" r:id="rId2"/>
  </sheets>
  <externalReferences>
    <externalReference r:id="rId3"/>
  </externalReferences>
  <definedNames>
    <definedName name="营业收入" comment="主营业务收入区间">'利润表'!$B$2:$B$13</definedName>
    <definedName name="年度总收入">SUM(营业收入)</definedName>
    <definedName name="TaxRate" comment="默认增值税率">0.13</definedName>
    <definedName name="TaxRate" localSheetId="1" comment="汇总表局部税率覆盖">0.06</definedName>
    <definedName name="旧版成本断链">'已删除工作表'!#REF!</definedName>
    <definedName name="Ghost_Link_2024" hidden="1">[1]历史底稿!$A$1:$G$50</definedName>
    <definedName name="_Hidden_Temp_Flag" hidden="1">1</definedName>
    <definedName name="废弃测算参数">0.25</definedName>
    <definedName name="收入趋势图表区">'利润表'!$C$2:$C$13</definedName>
    <definedName name="透视数据源">'利润表'!$A$1:$F$100</definedName>
    <definedName name="_xlnm.Print_Area" localSheetId="0">'利润表'!$A$1:$F$45</definedName>
  </definedNames>
  <calcPr calcId="191029"/>
</workbook>`;

  const sheet1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="D2"><f>SUM(营业收入)*TaxRate</f><v>130000</v></c>
      <c r="D3"><f>年度总收入-D2</f><v>870000</v></c>
      <c r="D4"><f>IF(D2&gt;0,"营业收入",汇总分析!TaxRate)</f><v>0.06</v></c>
    </row>
  </sheetData>
  <conditionalFormatting sqref="B2:B13">
    <cfRule type="expression" priority="1"><formula>B2&gt;AVERAGE(营业收入)</formula></cfRule>
  </conditionalFormatting>
  <dataValidations count="1">
    <dataValidation type="list" sqref="G2:G13"><formula1>=营业收入</formula1></dataValidation>
  </dataValidations>
</worksheet>`;

  const sheet2Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="B2"><f>年度总收入*TaxRate</f><v>60000</v></c>
    </row>
  </sheetData>
</worksheet>`;

  const chart1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <c:chart><c:plotArea><c:lineChart><c:ser><c:val><c:numRef><c:f>收入趋势图表区</c:f></c:numRef></c:val></c:ser></c:lineChart></c:plotArea></c:chart>
</c:chartSpace>`;

  const pivotCacheXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cacheSource type="worksheet"><worksheetSource name="透视数据源"/></cacheSource>
</pivotCacheDefinition>`;

  const extLink1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>`;
  const extLink1Rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///D:/旧项目/2024审计底稿_幽灵链接.xlsx" TargetMode="External"/></Relationships>`;

  return zipSync({
    '[Content_Types].xml': enc.encode(contentTypes),
    'xl/workbook.xml': enc.encode(workbookXml),
    'xl/_rels/workbook.xml.rels': enc.encode(wbRels),
    'xl/worksheets/sheet1.xml': enc.encode(sheet1Xml),
    'xl/worksheets/sheet2.xml': enc.encode(sheet2Xml),
    'xl/charts/chart1.xml': enc.encode(chart1Xml),
    'xl/pivotCache/pivotCacheDefinition1.xml': enc.encode(pivotCacheXml),
    'xl/externalLinks/externalLink1.xml': enc.encode(extLink1Xml),
    'xl/externalLinks/_rels/externalLink1.xml.rels': enc.encode(extLink1Rels),
    'xl/styles.xml': enc.encode('<styleSheet/>'),
    'xl/vbaProject.bin': new Uint8Array([0x56, 0x42, 0x41, 0x5f, 0x44, 0x45, 0x4d, 0x4f]),
  });
}

/**
 * Generates a realistic demo .docm Word/WPS document containing protected _Toc bookmarks,
 * junk _Hlk / OLE_LINK bookmarks, editable template slots, a cross-paragraph read-only bookmark,
 * multi-run complex REF fields, header hyperlinks, and a dangling broken reference.
 */
export function generateDemoDocxBytes(): Uint8Array {
  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
</Types>`;

  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
</Relationships>`;

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:r><w:t>被审计单位：</w:t></w:r>
      <w:bookmarkStart w:id="1" w:name="被审计单位"/>
      <w:r><w:rPr><w:b/><w:color w:val="1F4E79"/></w:rPr><w:t>华星智能装备股份有限公司</w:t></w:r>
      <w:bookmarkEnd w:id="1"/>
    </w:p>
    <w:p>
      <w:r><w:t>报告签署日期：</w:t></w:r>
      <w:bookmarkStart w:id="2" w:name="ReportDate"/>
      <w:bookmarkEnd w:id="2"/>
    </w:p>
    <w:p>
      <w:bookmarkStart w:id="3" w:name="_Toc2026001"/>
      <w:r><w:t>一、审计意见</w:t></w:r>
      <w:bookmarkEnd w:id="3"/>
    </w:p>
    <w:p>
      <w:bookmarkStart w:id="4" w:name="_Hlk8812345"/>
      <w:r><w:t>从其他报告复制时遗留的高亮临时书签正文。</w:t></w:r>
      <w:bookmarkEnd w:id="4"/>
    </w:p>
    <w:p>
      <w:bookmarkStart w:id="5" w:name="OLE_LINK1"/>
      <w:r><w:t>从 Excel 粘贴汇总表残留的僵尸链接书签。</w:t></w:r>
      <w:bookmarkEnd w:id="5"/>
    </w:p>
    <w:p>
      <w:bookmarkStart w:id="6" w:name="跨段披露条款"/>
      <w:r><w:t>第一段：本报告依据中国注册会计师审计准则编制。</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>第二段：管理层对财务报表公允反映负责。</w:t></w:r>
      <w:bookmarkEnd w:id="6"/>
    </w:p>
    <w:p>
      <w:hyperlink w:anchor="被审计单位"><w:r><w:t>跳转到被审计单位</w:t></w:r></w:hyperlink>
      <w:fldSimple w:instr=" PAGEREF _Toc2026001 \\h "><w:r><w:t>1</w:t></w:r></w:fldSimple>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> REF </w:instrText></w:r>
      <w:r><w:instrText>被审计单位</w:instrText></w:r>
      <w:r><w:instrText xml:space="preserve"> \\h </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>华星智能装备股份有限公司</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> REF 已删除旧书签 \\h </w:instrText></w:r>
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
    <w:r><w:instrText xml:space="preserve"> HYPERLINK \\l "被审计单位" </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:t>页眉客户链接</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
  </w:p>
</w:hdr>`;

  const settingsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:zoom w:percent="100"/></w:settings>`;

  return zipSync({
    '[Content_Types].xml': enc.encode(contentTypes),
    '_rels/.rels': enc.encode(rootRels),
    'word/_rels/document.xml.rels': enc.encode(docRels),
    'word/document.xml': enc.encode(documentXml),
    'word/header1.xml': enc.encode(header1Xml),
    'word/settings.xml': enc.encode(settingsXml),
    'word/styles.xml': enc.encode('<w:styles/>'),
    'word/vbaProject.bin': new Uint8Array([0x56, 0x42, 0x41, 0x5f, 0x44, 0x4f, 0x43, 0x58]),
  });
}
