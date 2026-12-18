"use strict";
// Builds small .xlsx and .xlsm packages in memory for the patch tests. The
// parts are written out by hand so the tests control every byte that the
// patcher must leave alone (styles, drawings, charts, comments, VBA, and so
// on). Nothing is written to disk and nothing runs on require.
const { zipSync, unzipSync, strToU8, strFromU8 } = require("fflate");

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const esc = (text) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** Deterministic stand-in for vbaProject.bin: binary bytes that include NUL and high values. */
function vbaBytes() {
  const out = new Uint8Array(4096);
  for (let i = 0; i < out.length; i++) out[i] = (i * 73 + 11) & 0xff;
  return out;
}

const SHARED_STRINGS = ["Item", "Price", "Total", "Sum"];

const STYLES = `${XML_DECL}<styleSheet xmlns="${MAIN}">
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="4">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/>
<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
</cellXfs>
<dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font></dxf></dxfs>
</styleSheet>`;

const SHARED_STRINGS_XML = `${XML_DECL}<sst xmlns="${MAIN}" count="4" uniqueCount="4">${SHARED_STRINGS.map(
  (s) => `<si><t>${esc(s)}</t></si>`,
).join("")}</sst>`;

/** Sheet1: styled header, a plain formula, a shared-formula group (B3:B4), a total and a defined name target. */
const SHEET1_ROWS = `<row r="1" spans="1:3"><c r="A1" s="3" t="s"><v>0</v></c><c r="B1" s="3" t="s"><v>1</v></c><c r="C1" s="3" t="s"><v>2</v></c></row>
<row r="2" spans="1:3"><c r="A2" s="2"><v>2</v></c><c r="B2" s="2"><v>1.5</v></c><c r="C2" s="2"><f>A2*B2</f><v>3</v></c></row>
<row r="3" spans="1:3"><c r="A3" s="1"><v>4</v></c><c r="B3" s="2"><f t="shared" ref="B3:B4" si="0">A3*2</f><v>8</v></c></row>
<row r="4" spans="1:3"><c r="A4"><v>5</v></c><c r="B4" s="2"><f t="shared" si="0"/><v>10</v></c></row>
<row r="5" spans="1:3"><c r="A5" t="s"><v>3</v></c><c r="C5"><f>SUM(A2:A4)</f><v>11</v></c></row>`;

const SHEET1_TAIL = `<mergeCells count="1"><mergeCell ref="E1:F1"/></mergeCells>
<conditionalFormatting sqref="A2:A4"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>3</formula></cfRule></conditionalFormatting>
<dataValidations count="1"><dataValidation type="whole" allowBlank="1" sqref="A2:A4"><formula1>0</formula1><formula2>100</formula2></dataValidation></dataValidations>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<drawing r:id="rId1"/>
<legacyDrawing r:id="rId3"/>`;

const SHEET1 = `${XML_DECL}<worksheet xmlns="${MAIN}" xmlns:r="${RELS}">
<dimension ref="A1:C5"/>
<sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<cols><col min="1" max="1" width="20" customWidth="1"/><col min="2" max="3" width="12.5" customWidth="1"/></cols>
<sheetData>${SHEET1_ROWS}</sheetData>
${SHEET1_TAIL}
</worksheet>`;

/**
 * Sheet2 uses a prefixed main namespace (x:worksheet, x:c, ...) and an
 * inline string, a number, and a formula with a cached string result.
 */
const SHEET2 = `${XML_DECL}<x:worksheet xmlns:x="${MAIN}" xmlns:r="${RELS}">
<x:dimension ref="A1:B2"/>
<x:sheetData>
<x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>Hello</x:t></x:is></x:c><x:c r="B1" s="1"><x:v>7</x:v></x:c></x:row>
<x:row r="2"><x:c r="A2"><x:v>3</x:v></x:c><x:c r="B2" t="str"><x:f>A2*2</x:f><x:v>6</x:v></x:c></x:row>
</x:sheetData>
<x:pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
</x:worksheet>`;

const CHART = `${XML_DECL}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${RELS}"><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Sheet1!$A$2:$A$4</c:f></c:numRef></c:val></c:ser><c:axId val="111"/><c:axId val="222"/></c:barChart><c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="222"/></c:catAx><c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="111"/></c:valAx></c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;

const DRAWING = `${XML_DECL}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${RELS}"><xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`;

const COMMENTS = `${XML_DECL}<comments xmlns="${MAIN}"><authors><author>Reviewer</author></authors><commentList><comment ref="A3" authorId="0"><text><r><t>Check this value</t></r></text></comment></commentList></comments>`;

const WORKBOOK = `${XML_DECL}<workbook xmlns="${MAIN}" xmlns:r="${RELS}">
<bookViews><workbookView/></bookViews>
<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Notes &amp; Data" sheetId="2" r:id="rId2"/></sheets>
<definedNames><definedName name="Total">Sheet1!$C$5</definedName></definedNames>
<calcPr calcId="191029"/>
</workbook>`;

function workbookRels(macro) {
  const rels = [
    ["rId1", "worksheet", "worksheets/sheet1.xml"],
    ["rId2", "worksheet", "/xl/worksheets/sheet2.xml"],
    ["rId3", "styles", "styles.xml"],
    ["rId4", "sharedStrings", "sharedStrings.xml"],
    ["rId5", "calcChain", "calcChain.xml"],
  ];
  if (macro) rels.push(["rId6", "vbaProject", "vbaProject.bin"]);
  return `${XML_DECL}<Relationships xmlns="${PKG_RELS}">${rels
    .map(([id, type, target]) => {
      const fullType = type === "vbaProject" ? "http://schemas.microsoft.com/office/2006/relationships/vbaProject" : REL_TYPE + type;
      return `<Relationship Id="${id}" Type="${fullType}" Target="${target}"/>`;
    })
    .join("")}</Relationships>`;
}

const SHEET1_RELS = `${XML_DECL}<Relationships xmlns="${PKG_RELS}"><Relationship Id="rId1" Type="${REL_TYPE}drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId3" Type="${REL_TYPE}vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="rId2" Type="${REL_TYPE}comments" Target="../comments1.xml"/></Relationships>`;

const DRAWING_RELS = `${XML_DECL}<Relationships xmlns="${PKG_RELS}"><Relationship Id="rId1" Type="${REL_TYPE}chart" Target="../charts/chart1.xml"/></Relationships>`;

/** Note shape in the form Excel writes it (copied from an Excel-saved file). */
const VML = `<xml xmlns:v="urn:schemas-microsoft-com:vml"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel">
 <o:shapelayout v:ext="edit">
  <o:idmap v:ext="edit" data="1"/>
 </o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202"
  path="m,l,21600r21600,l21600,xe">
  <v:stroke joinstyle="miter"/>
  <v:path gradientshapeok="t" o:connecttype="rect"/>
 </v:shapetype><v:shape id="_x0000_s1025" type="#_x0000_t202" style='position:absolute;
  margin-left:56.625pt;margin-top:24.75pt;width:102pt;height:60pt;z-index:1;
  visibility:hidden' fillcolor="infoBackground [80]" strokecolor="none [81]"
  o:insetmode="auto">
  <v:fill color2="infoBackground [80]"/>
  <v:shadow color="none [81]" obscured="t"/>
  <v:path o:connecttype="none"/>
  <v:textbox style='mso-direction-alt:auto'>
   <div style='text-align:left'></div>
  </v:textbox>
  <x:ClientData ObjectType="Note">
   <x:MoveWithCells/>
   <x:SizeWithCells/>
   <x:Anchor>
    1, 7, 1, 14, 3, 7, 5, 18</x:Anchor>
   <x:AutoFill>False</x:AutoFill>
   <x:Row>2</x:Row>
   <x:Column>0</x:Column>
  </x:ClientData>
 </v:shape></xml>`;

const CONTENT_TYPES = (macro, table) => {
  const main = macro ? "application/vnd.ms-excel.sheet.macroEnabled.main+xml" : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
  const defaults = [
    ["rels", "application/vnd.openxmlformats-package.relationships+xml"],
    ["xml", "application/xml"],
    ["vml", "application/vnd.openxmlformats-officedocument.vmlDrawing"],
  ];
  if (macro) defaults.push(["bin", "application/vnd.ms-office.vbaProject"]);
  const overrides = [
    ["/xl/workbook.xml", main],
    ["/xl/worksheets/sheet1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"],
    ["/xl/worksheets/sheet2.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"],
    ["/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"],
    ["/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"],
    ["/xl/calcChain.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"],
    ["/xl/drawings/drawing1.xml", "application/vnd.openxmlformats-officedocument.drawing+xml"],
    ["/xl/charts/chart1.xml", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"],
    ["/xl/comments1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"],
  ];
  if (table) overrides.push(["/xl/tables/table1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"]);
  return `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults
    .map(([ext, type]) => `<Default Extension="${ext}" ContentType="${type}"/>`)
    .join("")}${overrides.map(([part, type]) => `<Override PartName="${part}" ContentType="${type}"/>`).join("")}</Types>`;
};

const CALC_CHAIN = `${XML_DECL}<calcChain xmlns="${MAIN}"><c r="C2" i="1"/><c r="B3" i="1"/><c r="B4" i="1"/><c r="C5" i="1"/></calcChain>`;

/** A table over Sheet1's used range; row 1 holds its column names. */
const TABLE = `${XML_DECL}<table xmlns="${MAIN}" id="1" name="Tbl1" displayName="Tbl1" ref="A1:C5" totalsRowShown="0"><autoFilter ref="A1:C5"/><tableColumns count="3"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Price"/><tableColumn id="3" name="Total"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`;

const ROOT_RELS = `${XML_DECL}<Relationships xmlns="${PKG_RELS}"><Relationship Id="rId1" Type="${REL_TYPE}officeDocument" Target="xl/workbook.xml"/></Relationships>`;

/**
 * The parts of a sample workbook, keyed by package path. Entry order is the
 * order of the keys, with [Content_Types].xml first.
 */
function workbookParts({ macro = false, table = false, totals = false } = {}) {
  const parts = {
    "[Content_Types].xml": CONTENT_TYPES(macro, table),
    "_rels/.rels": ROOT_RELS,
    "xl/workbook.xml": WORKBOOK,
    "xl/_rels/workbook.xml.rels": workbookRels(macro),
    "xl/worksheets/sheet1.xml": SHEET1,
    "xl/worksheets/_rels/sheet1.xml.rels": SHEET1_RELS,
    "xl/worksheets/sheet2.xml": SHEET2,
    "xl/styles.xml": STYLES,
    "xl/sharedStrings.xml": SHARED_STRINGS_XML,
    "xl/calcChain.xml": CALC_CHAIN,
    "xl/drawings/drawing1.xml": DRAWING,
    "xl/drawings/_rels/drawing1.xml.rels": DRAWING_RELS,
    "xl/drawings/vmlDrawing1.vml": VML,
    "xl/charts/chart1.xml": CHART,
    "xl/comments1.xml": COMMENTS,
  };
  if (macro) parts["xl/vbaProject.bin"] = vbaBytes();
  if (table) {
    // With totals, row 5 (the "Sum" row) is the table's totals row.
    parts["xl/tables/table1.xml"] = totals
      ? TABLE.replace('totalsRowShown="0"', 'totalsRowCount="1"').replace('<autoFilter ref="A1:C5"/>', '<autoFilter ref="A1:C4"/>').replace('name="Item"/>', 'name="Item" totalsRowLabel="Sum"/>').replace('name="Total"/>', 'name="Total" totalsRowFunction="sum"/>')
      : TABLE;
    parts["xl/worksheets/_rels/sheet1.xml.rels"] = SHEET1_RELS.replace(
      "</Relationships>",
      `<Relationship Id="rId4" Type="${REL_TYPE}table" Target="../tables/table1.xml"/></Relationships>`,
    );
    parts["xl/worksheets/sheet1.xml"] = SHEET1.replace(
      "</worksheet>",
      '<tableParts count="1"><tablePart r:id="rId4"/></tableParts></worksheet>',
    );
  }
  return parts;
}

/** Zip a parts map. Strings are stored as UTF-8. */
function packageOf(parts) {
  const entries = {};
  for (const [name, data] of Object.entries(parts)) entries[name] = typeof data === "string" ? strToU8(data) : data;
  return zipSync(entries, { level: 0 });
}

/**
 * A sample .xlsx (or .xlsm with `macro: true`) with styles, a chart, a drawing,
 * comments and a VBA part when macro. With `table: true`, Sheet1 also holds a
 * table whose header row is row 1; `totals: true` makes row 5 its totals row.
 */
function buildWorkbook(options) {
  return packageOf(workbookParts(options));
}

/** Every entry of a package as { name: Uint8Array }, in archive order. */
function entriesOf(bytes) {
  return unzipSync(bytes);
}

/** UTF-8 text of one entry. */
function textOf(bytes, name) {
  const entry = unzipSync(bytes, { filter: (f) => f.name === name })[name];
  if (!entry) throw new Error(`no entry ${name}`);
  return strFromU8(entry);
}

module.exports = {
  buildWorkbook,
  workbookParts,
  packageOf,
  entriesOf,
  textOf,
  esc,
  SHEET1,
  SHEET2,
  SHARED_STRINGS,
  CALC_CHAIN,
};
