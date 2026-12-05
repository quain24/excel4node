'use strict';
/*
 * Scenario workbooks built with the PUBLIC excel4node API exactly as documented in its README.
 * Each scenario returns a Workbook, or the writeToBuffer() result when the scenario needs to control writing.
 * Expected results live in the Python tests (tests/test_excel4node.py) and are written by hand
 * from the README / ECMA-376, never from the library's output.
 */
const fs = require('fs');
const path = require('path');

const MEDIA = path.join(__dirname, '..', 'fixtures', 'media');

const scenarios = {
  values(xl) {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('Values');
    ws.cell(1, 1).string('hello');
    ws.cell(1, 2).number(42.5);
    ws.cell(1, 3).bool(true);
    ws.cell(1, 4).bool(false);
    ws.cell(1, 5).formula('B1*2');
    ws.cell(1, 6).date(new Date('2020-03-05T15:38:00Z'));
    ws.cell(2, 1).string([
      'plain ',
      { bold: true, color: 'FF0000', value: 'bold red' },
      { bold: false, italics: true, color: '000000', value: ' italic' },
    ]);
    ws.cell(3, 1).string('😂 Α Ω 𠁆');
    ws.cell(4, 1).string('a\u000bb');
    ws.cell(5, 1, 6, 3, true).string('merged block');
    ws.cell(7, 1, 7, 3).number(1);
    ws.cell(8, 1).link('https://example.com/path?q=1', 'Example', 'tip text');
    ws.cell(9, 1).string('x < y & z > "q"');
    return wb;
  },

  styles(xl) {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('Styles');
    const heading = wb.createStyle({
      font: { bold: true, italics: true, underline: true, color: '#FF0000', size: 14, name: 'Arial' },
      fill: { type: 'pattern', patternType: 'solid', fgColor: 'yellow' },
      alignment: { horizontal: 'center', vertical: 'top', wrapText: true },
      border: {
        left: { style: 'thin', color: '#0000FF' },
        right: { style: 'medium', color: '#0000FF' },
        top: { style: 'dashed', color: '#0000FF' },
        bottom: { style: 'double', color: '#0000FF' },
      },
    });
    ws.cell(1, 1).string('heading').style(heading);
    ws.cell(2, 1).number(1234.5).style({ numberFormat: '$#,##0.00; ($#,##0.00); -' });
    ws.cell(3, 1).number(0.256).style({ numberFormat: 10 }); // built-in 0.00%
    ws.cell(4, 1).string('merged style').style(heading).style({ font: { size: 20 } });
    ws.cell(6, 2, 8, 4).style({ border: { outline: true, top: { style: 'thick' }, bottom: { style: 'thick' }, left: { style: 'thick' }, right: { style: 'thick' } } });
    ws.cell(10, 1).string('sub').style({ font: { vertAlign: 'subscript' } });
    return wb;
  },

  themeColour(xl) {
    // Theme colours are accepted by the colour parser (see ctColor.js error message) -> must produce a valid file.
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('Theme');
    ws.cell(1, 1).string('theme fill').style({ fill: { type: 'pattern', patternType: 'solid', fgColor: 'accent 1' } });
    return wb;
  },

  layout(xl) {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('Layout', { sheetView: { zoomScale: 120 } });
    for (let r = 1; r <= 12; r++) {
      for (let c = 1; c <= 6; c++) ws.cell(r, c).number(r * 10 + c);
    }
    ws.column(1).setWidth(30);
    ws.column(3).hide();
    ws.row(2).setHeight(40);
    ws.row(4).hide();
    ws.row(6).group(1, true);
    ws.row(7).group(1, true);
    ws.column(5).group(1);
    ws.column(6).group(1);
    ws.row(1).freeze();
    ws.column(1).freeze();
    return wb;
  },

  features(xl) {
    const wb = new xl.Workbook({ author: 'Harness Author' });
    const ws = wb.addWorksheet('Features');
    ['Name', 'Qty', 'Status'].forEach((h, i) => ws.cell(1, i + 1).string(h));
    [['a', 5, 'ok'], ['b', 50, 'bad'], ['c', 7, 'ok']].forEach((row, r) => {
      ws.cell(r + 2, 1).string(row[0]);
      ws.cell(r + 2, 2).number(row[1]);
      ws.cell(r + 2, 3).string(row[2]);
    });
    ws.row(1).filter();
    ws.addDataValidation({ type: 'list', allowBlank: true, sqref: 'C2:C10', formulas: ['ok,bad'] });
    ws.addDataValidation({ type: 'whole', operator: 'between', sqref: 'B2:B10', formulas: [0, 100], error: 'out of range' });
    const hot = wb.createStyle({ font: { bold: true, color: '#00FF00' } });
    ws.addConditionalFormattingRule('C2:C10', { type: 'expression', priority: 1, formula: 'NOT(ISERROR(SEARCH("ok", C2)))', style: hot });
    ws.cell(1, 1).comment('header note');
    ws.cell(2, 2).comment('visible note', { visibility: 'visible', fillColor: '#ABABAB' });
    ws.setPrintArea(1, 1, 4, 3);
    ws.addPageBreak('row', 2);
    ws.addPageBreak('column', 2);
    return wb;
  },

  sheetOptions(xl) {
    const wb = new xl.Workbook({ workbookView: { windowWidth: 20000, windowHeight: 10000 } });
    const first = wb.addWorksheet('First', {
      margins: { left: 1.5, right: 1.5, top: 1, bottom: 1, header: 0.5, footer: 0.5 },
      printOptions: { centerHorizontal: true, printGridLines: true },
      headerFooter: { oddHeader: '&LLeft&CCenter&RRight', oddFooter: 'Page &P of &N' },
      pageSetup: { paperSize: 'A4_PAPER', orientation: 'landscape', fitToWidth: 1, fitToHeight: 0 },
      sheetProtection: { sheet: true, password: 'secret', formatCells: false },
      sheetView: { showGridLines: false },
    });
    first.cell(1, 1).string('protected');
    const hidden = wb.addWorksheet('Hidden', { hidden: true });
    hidden.cell(1, 1).string('secret');
    const third = wb.addWorksheet('Third');
    third.cell(1, 1).formula('First!A1');
    wb.setSelectedTab(3);
    return wb;
  },

  images(xl) {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('Images');
    ws.cell(1, 1).string('images');
    ws.addImage({ path: path.join(MEDIA, 'logo.png'), type: 'picture', position: { type: 'absoluteAnchor', x: '1in', y: '2in' } });
    ws.addImage({ path: path.join(MEDIA, 'thumbs-up.jpg'), type: 'picture', position: { type: 'oneCellAnchor', from: { col: 2, colOff: '0.5in', row: 3, rowOff: 0 } } });
    ws.addImage({
      image: fs.readFileSync(path.join(MEDIA, 'logo.png')), name: 'logo', type: 'picture',
      position: { type: 'twoCellAnchor', from: { col: 1, colOff: 0, row: 10, rowOff: 0 }, to: { col: 4, colOff: 0, row: 13, rowOff: 0 } },
    });
    const ws2 = wb.addWorksheet('More Images');
    ws2.addImage({ path: path.join(MEDIA, 'thumbs-up.jpg'), type: 'picture', position: { type: 'oneCellAnchor', from: { col: 1, colOff: 0, row: 1, rowOff: 0 } } });
    return wb;
  },

  formulas(xl) {
    // Popular Excel functions over a small data table. Expected values: tests/test_excel4node.py
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('Data');
    const rows = [['apple', 3, 1.5, 'north'], ['pear', 5, 2, 'south'], ['plum', 2, 4.25, 'north'], ['fig', 8, 0.5, 'east']];
    rows.forEach((r, i) => {
      ws.cell(i + 1, 1).string(r[0]);
      ws.cell(i + 1, 2).number(r[1]);
      ws.cell(i + 1, 3).number(r[2]);
      ws.cell(i + 1, 4).string(r[3]);
    });
    ws.cell(6, 1).date(new Date('2024-02-29T00:00:00Z'));
    ws.cell(7, 1).string('  Mixed Case  ');
    const f = require('./formula_cases.json');
    Object.keys(f).forEach((ref) => {
      const { row, col } = xl.getExcelRowCol(ref);
      ws.cell(row, col).formula(f[ref].formula);
    });
    const other = wb.addWorksheet('Other Sheet');
    other.cell(1, 1).formula("SUM(Data!B1:B4)+'Other Sheet'!B1");
    other.cell(1, 2).number(100);
    return wb;
  },

  empty(xl) {
    return new xl.Workbook();
  },

  large(xl) {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('Large');
    const style = wb.createStyle({ numberFormat: '0.00' });
    for (let r = 1; r <= 2000; r++) {
      for (let c = 1; c <= 10; c++) ws.cell(r, c).number(r + c / 100).style(style);
      ws.cell(r, 11).formula(`SUM(A${r}:J${r})`);
    }
    ws.cell(2001, 11).formula('SUM(K1:K2000)');
    return wb;
  },

  writeTwice(xl) {
    // A consumer writing the same workbook twice (e.g. to disk and to an HTTP response).
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('Twice');
    ws.cell(1, 1).string('h1');
    ws.cell(1, 2).string('h2');
    ws.cell(2, 1).number(1);
    ws.cell(2, 2).number(2);
    ws.row(1).filter();
    ws.setPrintArea(1, 1, 2, 2);
    return wb.writeToBuffer().then(() => wb.writeToBuffer());
  },
};

// ---- Office 365 / compatibility scenarios (tests/test_office365.py) ----
const FORMULA_CELLS = {
  C1: 'SORT(A1:A5)',
  D1: 'UNIQUE(A1:A5)',
  E1: 'SEQUENCE(3)',
  G1: 'CONCAT("a","b")',
  G2: 'TEXTJOIN("-",TRUE,B1:B3)',
  G3: 'IFS(A1>2,"big",TRUE,"small")',
  G4: 'XLOOKUP(2,A1:A5,B1:B5)',
  H1: 'SUM(A1:A5)',
};

function formulaSheet(xl, compatibility) {
  const wb = new xl.Workbook({ compatibility, logger: { warn: () => {}, error: () => {} } });
  const ws = wb.addWorksheet('Data');
  [3, 1, 2, 3, 5].forEach((v, i) => ws.cell(i + 1, 1).number(v));
  ['x', 'y', 'z', 'w', 'v'].forEach((v, i) => ws.cell(i + 1, 2).string(v));
  Object.keys(FORMULA_CELLS).forEach((ref) => {
    const { row, col } = xl.getExcelRowCol(ref);
    ws.cell(row, col).formula(FORMULA_CELLS[ref]);
  });
  ws.cell(7, 1).note('A note');
  return { wb, ws };
}

scenarios.office365Formulas = (xl) => {
  const { wb, ws } = formulaSheet(xl, 'office365');
  ws.cell(1, 6).formula('A1:A3*10', { dynamic: true });
  return wb;
};

scenarios.legacyFormulas = (xl) => formulaSheet(xl, 'legacy').wb;

scenarios.workbookExtras = (xl) => {
  const wb = new xl.Workbook({
    author: 'Ann Author',
    properties: { title: 'Extras', subject: 'Harness', keywords: 'a, b', description: 'Names, links, colours', category: 'Test', company: 'ACME', manager: 'Bob' },
  });
  const ws = wb.addWorksheet('Data');
  const other = wb.addWorksheet('Other Sheet');
  [10, 20, 30].forEach((v, i) => ws.cell(i + 1, 1).number(v));
  wb.addDefinedName('Items', 'Data!$A$1:$A$3', { comment: 'three numbers' });
  wb.addDefinedName('Rate', '0.5');
  wb.addDefinedName('LocalTotal', "'Other Sheet'!$A$1", { scope: 'Other Sheet' });
  ws.cell(1, 2).formula('SUM(Items)*Rate');
  other.cell(1, 1).number(7);
  ws.cell(2, 2).link("#'Other Sheet'!A1", 'Go to Other Sheet', 'internal link');
  ws.cell(3, 2).link('https://example.com', 'web link');
  ws.cell(4, 2).string('theme font').style({ font: { color: 'accent 2', bold: true } });
  ws.cell(5, 2).string('linear gradient').style({ fill: { type: 'gradient', degree: 90, stops: [{ position: 0, color: '#FF0000' }, { position: 1, color: '#0000FF' }] } });
  ws.cell(6, 2).string('path gradient').style({ fill: { type: 'gradient', gradientType: 'path', left: 0.5, right: 0.5, top: 0.5, bottom: 0.5, stops: [{ position: 0, color: '#FFFFFF' }, { position: 1, color: 'accent 1' }] } });
  return wb;
};

function protectedWorkbook(xl, compatibility) {
  const wb = new xl.Workbook({ compatibility, workbookProtection: { lockStructure: true, password: 'secret' } });
  const ws = wb.addWorksheet('Locked', { sheetProtection: { sheet: true, password: 'secret', formatCells: false } });
  ws.cell(1, 1).string('protected');
  wb.addWorksheet('Second').cell(1, 1).string('second');
  return wb;
}
scenarios.protectionLegacy = (xl) => protectedWorkbook(xl, 'legacy');
scenarios.protectionOffice365 = (xl) => protectedWorkbook(xl, 'office365');

// Conditional formatting: every type (legacy) and the Office 365 extended data bar. Same rules as the
// XlsxWriter reference in tests/test_office365.py.
scenarios.conditionalFormats = (xl) => {
  const wb = new xl.Workbook();
  const ws = wb.addWorksheet('S');
  [3, 1, 2, 5].forEach((v, i) => {
    ['A', 'C', 'D', 'E', 'F', 'G', 'H'].forEach((col) => ws.cell(i + 1, xl.getExcelRowCol(col + '1').col).number(v));
    ws.cell(i + 1, 2).string(['xabc', 'abx', 'x', 'q'][i]);
  });
  const bold = { font: { bold: true } };
  let p = 1;
  ws.addConditionalFormattingRule('A1:A4', { type: 'cellIs', priority: p++, operator: 'between', formulas: [1, 3], style: bold });
  ws.addConditionalFormattingRule('A1:A4', { type: 'cellIs', priority: p++, operator: 'greaterThan', formula: '2', style: bold });
  ws.addConditionalFormattingRule('B1:B4', { type: 'containsText', priority: p++, text: 'abc', style: bold });
  ws.addConditionalFormattingRule('B1:B4', { type: 'notContainsText', priority: p++, text: 'x', style: bold });
  ws.addConditionalFormattingRule('B1:B4', { type: 'beginsWith', priority: p++, text: 'x', style: bold });
  ws.addConditionalFormattingRule('B1:B4', { type: 'endsWith', priority: p++, text: 'x', style: bold });
  ['containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors'].forEach((type) => ws.addConditionalFormattingRule('C1:C4', { type, priority: p++, style: bold }));
  ws.addConditionalFormattingRule('D1:D4', { type: 'top10', priority: p++, rank: 10, style: bold });
  ws.addConditionalFormattingRule('D1:D4', { type: 'top10', priority: p++, rank: 5, percent: true, bottom: true, style: bold });
  ws.addConditionalFormattingRule('D1:D4', { type: 'aboveAverage', priority: p++, aboveAverage: false, style: bold });
  ws.addConditionalFormattingRule('D1:D4', { type: 'aboveAverage', priority: p++, stdDev: 1, style: bold });
  ws.addConditionalFormattingRule('E1:E4', { type: 'duplicateValues', priority: p++, style: bold });
  ws.addConditionalFormattingRule('E1:E4', { type: 'uniqueValues', priority: p++, style: bold });
  ws.addConditionalFormattingRule('F1:F4', { type: 'colorScale', priority: p++, steps: [{ type: 'min' }, { type: 'max' }] });
  ws.addConditionalFormattingRule('F1:F4', { type: 'colorScale', priority: p++ });
  ws.addConditionalFormattingRule('G1:G4', { type: 'dataBar', priority: p++ });
  ws.addConditionalFormattingRule('H1:H4', { type: 'iconSet', priority: p++ });
  ws.addConditionalFormattingRule('H1:H4', { type: 'iconSet', priority: p++, iconSet: '3Arrows', reverse: true, showValue: false });
  return wb;
};

scenarios.dataBarOffice365 = (xl) => {
  const wb = new xl.Workbook({ compatibility: 'office365' });
  const ws = wb.addWorksheet('S');
  [3, -1, 2, 5].forEach((v, i) => ws.cell(i + 1, 1).number(v));
  ws.addConditionalFormattingRule('A1:A4', { type: 'dataBar', priority: 1, color: '#63C384', solid: true, negativeColor: '#FF0000', borderColor: '#000000', axisColor: '#0000FF' });
  return wb;
};

scenarios.checkboxes = (xl) => {
  const wb = new xl.Workbook({ compatibility: 'office365' });
  const ws = wb.addWorksheet('S');
  ws.cell(1, 1).string('Task');
  ws.cell(1, 2).string('Done');
  [['write tests', true], ['write code', false]].forEach(([task, done], i) => {
    ws.cell(i + 2, 1).string(task);
    ws.cell(i + 2, 2).checkbox(done);
  });
  ws.cell(4, 2).formula('COUNTIF(B2:B3,TRUE)');
  return wb;
};

// Same tables as the XlsxWriter reference (xlsxh/fixtures.py tables())
scenarios.tables = (xl) => {
  const wb = new xl.Workbook();
  const ws = wb.addWorksheet('S');
  [['apple', 3, 1.5], ['pear', 5, 2]].forEach((row, r) => {
    ws.cell(r + 3, 2).string(row[0]);
    ws.cell(r + 3, 3).number(row[1]);
    ws.cell(r + 3, 4).number(row[2]);
  });
  ws.addTable({
    ref: 'B2:E5', name: 'Sales', totalsRow: true,
    columns: [{ name: 'Item', totalsRowLabel: 'Total' }, { name: 'Qty', totalsRowFunction: 'sum' },
      { name: 'Price', totalsRowFunction: 'average' }, { name: 'Value', formula: '[@Qty]*[@Price]', totalsRowFunction: 'sum' }],
  });
  ws.addTable({ ref: 'G2:H4', name: 'Plain', columns: [{ name: 'A' }, { name: 'B' }] });
  return wb;
};

// Same sparklines as the XlsxWriter reference in tests/test_office365.py
scenarios.sparklines = (xl) => {
  const wb = new xl.Workbook({ compatibility: 'office365' });
  const ws = wb.addWorksheet('S');
  [[1, 3, -2, 5], [2, 1, 4, 3]].forEach((row, r) => row.forEach((v, c) => ws.cell(r + 1, c + 1).number(v)));
  ws.addSparkline({ location: 'F1', range: 'A1:D1' });
  ws.addSparkline({ location: 'F2', range: 'S!A2:D2', type: 'column', markers: true, high: true, low: true, negative: true, color: '#FF0000' });
  ws.addSparkline({ location: 'F3', range: 'A1:D1', type: 'winLoss' });
  return wb;
};

scenarios.threadedComments = (xl) => {
  const wb = new xl.Workbook({ compatibility: 'office365', author: 'Ann' });
  const ws = wb.addWorksheet('S');
  ws.cell(1, 1).string('budget').threadedComment('Is this final?', { date: new Date('2024-01-02T09:00:00Z'), replies: [{ text: 'Yes, approved.', author: 'Bob', date: new Date('2024-01-02T10:00:00Z') }] });
  ws.cell(2, 1).string('forecast').threadedComment('Update in March', { author: 'Bob', resolved: true });
  ws.cell(3, 1).string('plain').note('A classic note');
  return wb;
};

// Same charts as the XlsxWriter reference in tests/test_office365.py
scenarios.charts = (xl) => {
  const wb = new xl.Workbook();
  const ws = wb.addWorksheet('S');
  ws.cell(1, 2).string('Sales');
  ws.cell(1, 3).string('Costs');
  [['Jan', 10, 4], ['Feb', 20, 8], ['Mar', 30, 9]].forEach((r, i) => {
    ws.cell(i + 2, 1).string(r[0]);
    ws.cell(i + 2, 2).number(r[1]);
    ws.cell(i + 2, 3).number(r[2]);
  });
  const two = [{ name: '=S!$B$1', categories: 'A2:A4', values: 'B2:B4' }, { name: '=S!$C$1', categories: 'A2:A4', values: 'C2:C4' }];
  ws.addChart({ type: 'column', title: 'Monthly', xAxis: { title: 'Month' }, yAxis: { title: 'Amount' }, legend: 'bottom', series: two, position: { from: { col: 5, row: 2 } } });
  ws.addChart({ type: 'bar', grouping: 'stacked', series: two, position: { from: { col: 14, row: 2 } } });
  ws.addChart({ type: 'line', series: two, position: { from: { col: 5, row: 18 } } });
  ws.addChart({ type: 'area', series: two, position: { from: { col: 14, row: 18 } } });
  ws.addChart({ type: 'pie', title: 'Share', series: [two[0]], position: { from: { col: 5, row: 34 } } });
  ws.addChart({ type: 'scatter', series: [{ name: 'Sales vs Costs', categories: 'B2:B4', values: 'C2:C4' }], position: { from: { col: 14, row: 34 } } });
  return wb;
};

// Images in cells, plus a spill formula sharing metadata.xml (same as the XlsxWriter references)
scenarios.cellImages = (xl) => {
  const wb = new xl.Workbook({ compatibility: 'office365' });
  const ws = wb.addWorksheet('S');
  [3, 1, 2].forEach((v, i) => ws.cell(i + 1, 2).number(v));
  ws.cell(1, 1).formula('SORT(B1:B3)');
  ws.cell(2, 1).image({ path: path.join(MEDIA, 'logo.png') });
  ws.cell(3, 1).image({ path: path.join(MEDIA, 'logo.png') });
  ws.cell(4, 1).image({ path: path.join(MEDIA, 'thumbs-up.jpg'), altText: 'Thumbs up' });
  return wb;
};

module.exports = scenarios;
