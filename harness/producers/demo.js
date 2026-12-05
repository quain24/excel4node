'use strict';
/*
 * Demo workbooks: the same code builds one file per compatibility mode.
 *   node producers/demo.js <out-dir>   ->  demo-legacy.xlsx, demo-office365.xlsx
 * Features that need Office 365 are only added to the office365 file; the About sheet lists what is inside.
 */
const fs = require('fs');
const path = require('path');
const xl = require('excel4node');

const MEDIA = path.join(__dirname, '..', 'fixtures', 'media');

// Each section: { title, office365Only, build(wb, ws) }. Later features add sections here.
const SECTIONS = [
  {
    title: 'Values',
    build(wb, ws) {
      ws.cell(1, 1).string('Text');
      ws.cell(1, 2).string('plain text');
      ws.cell(2, 1).string('Number');
      ws.cell(2, 2).number(1234.5).style({ numberFormat: '#,##0.00' });
      ws.cell(3, 1).string('Date');
      ws.cell(3, 2).date(new Date('2024-02-29T00:00:00Z')).style({ numberFormat: 'yyyy-mm-dd' });
      ws.cell(4, 1).string('Boolean');
      ws.cell(4, 2).bool(true);
      ws.cell(5, 1).string('Rich text');
      ws.cell(5, 2).string(['normal ', { bold: true, color: '#C00000', value: 'bold red' }]);
      ws.cell(6, 1).string('Link');
      ws.cell(6, 2).link('https://example.com', 'example.com');
      ws.cell(7, 1, 7, 3, true).string('Merged cells B7:C7 with A7');
      ws.cell(8, 1).string('Note');
      ws.cell(8, 2).string('hover me').note('This is a note');
      ws.column(1).setWidth(18);
      ws.column(2).setWidth(24);
    },
  },
  {
    title: 'Styles',
    build(wb, ws) {
      const header = wb.createStyle({
        font: { bold: true, color: '#FFFFFF' },
        fill: { type: 'pattern', patternType: 'solid', fgColor: '#1F4E78' },
        alignment: { horizontal: 'center' },
      });
      ['Style', 'Example'].forEach((h, i) => ws.cell(1, i + 1).string(h).style(header));
      ws.cell(2, 1).string('Italic, underline');
      ws.cell(2, 2).string('text').style({ font: { italics: true, underline: true } });
      ws.cell(3, 1).string('Theme fill (accent 1)');
      ws.cell(3, 2).string('text').style({ fill: { type: 'pattern', patternType: 'solid', fgColor: 'accent 1' } });
      ws.cell(4, 1).string('Subscript');
      ws.cell(4, 2).string('H2O').style({ font: { vertAlign: 'subscript' } });
      ws.cell(6, 2, 8, 3).style({ border: { outline: true, top: { style: 'thick' }, bottom: { style: 'thick' }, left: { style: 'thick' }, right: { style: 'thick' } } });
      ws.cell(6, 1).string('Outline border');
      ws.cell(10, 1).string('Theme font colour (accent 2)');
      ws.cell(10, 2).string('text').style({ font: { color: 'accent 2', bold: true } });
      ws.cell(11, 1).string('Gradient fill');
      ws.cell(11, 2).string('text').style({ fill: { type: 'gradient', degree: 90, stops: [{ position: 0, color: '#FFFFFF' }, { position: 1, color: 'accent 1' }] } });
      ws.column(1).setWidth(28);
    },
  },
  {
    title: 'Formulas',
    build(wb, ws) {
      [3, 1, 2, 3, 5].forEach((v, i) => ws.cell(i + 2, 1).number(v));
      ws.cell(1, 1).string('Data');
      const rows = [
        ['SUM', 'SUM(A2:A6)'],
        ['AVERAGE', 'AVERAGE(A2:A6)'],
        ['IF', 'IF(SUM(A2:A6)>10,"over 10","10 or less")'],
        ['VLOOKUP', 'VLOOKUP(3,A2:A6,1,FALSE)'],
      ];
      if (wb.compatibility === 'office365') {
        rows.push(['CONCAT (Office 365)', 'CONCAT("a","b")'], ['XLOOKUP (Office 365)', 'XLOOKUP(2,A2:A6,A2:A6)'],
          ['SORT spills (Office 365)', 'SORT(A2:A6)'], ['UNIQUE spills (Office 365)', 'UNIQUE(A2:A6)']);
      }
      rows.forEach(([label, f], i) => {
        ws.cell(1, 3 + i * 2).string(label);
        ws.cell(2, 3 + i * 2).formula(f);
      });
    },
  },
  {
    title: 'Names and links',
    build(wb, ws) {
      [10, 20, 30].forEach((v, i) => ws.cell(i + 2, 1).number(v));
      ws.cell(1, 1).string('Values (named range "Amounts")');
      wb.addDefinedName('Amounts', "'Names and links'!$A$2:$A$4", { comment: 'demo named range' });
      ws.cell(1, 3).string('=SUM(Amounts)');
      ws.cell(2, 3).formula('SUM(Amounts)');
      ws.cell(4, 3).link('#About!A1', 'Back to About (internal link)');
      ws.column(1).setWidth(30);
      ws.column(3).setWidth(30);
    },
  },
  {
    title: 'Layout',
    build(wb, ws) {
      for (let r = 1; r <= 20; r++) {
        for (let c = 1; c <= 6; c++) ws.cell(r, c).number(r * c);
      }
      ws.row(1).freeze();
      ws.column(1).setWidth(12);
      ws.row(5).group(1, true);
      ws.row(6).group(1, true);
      ws.row(1).filter();
    },
  },
  {
    title: 'Validation',
    build(wb, ws) {
      ws.cell(1, 1).string('Pick one');
      ws.addDataValidation({ type: 'list', sqref: 'B1', formulas: ['red,green,blue'], prompt: 'Choose a colour' });
      ws.cell(2, 1).string('1 to 10');
      ws.addDataValidation({ type: 'whole', operator: 'between', sqref: 'B2', formulas: [1, 10], error: 'Must be 1-10' });
      ws.cell(4, 1).string('Values over 2 are bold green');
      [1, 3, 2, 5].forEach((v, i) => ws.cell(5 + i, 1).number(v));
      ws.addConditionalFormattingRule('A5:A8', { type: 'expression', priority: 1, formula: 'A5>2', style: { font: { bold: true, color: '#00B050' } } });
    },
  },
  {
    title: 'Conditional formats',
    build(wb, ws) {
      const labels = ['Colour scale', 'Data bar', 'Icon set', 'Top 2', 'Duplicates', 'Text contains "a"'];
      labels.forEach((l, i) => ws.cell(1, i + 1).string(l).style({ font: { bold: true } }));
      [5, 12, 7, 20, 12, 3].forEach((v, r) => [1, 2, 3, 4, 5].forEach((c) => ws.cell(r + 2, c).number(v)));
      ['apple', 'kiwi', 'banana', 'fig', 'date', 'plum'].forEach((v, r) => ws.cell(r + 2, 6).string(v));
      ws.addConditionalFormattingRule('A2:A7', { type: 'colorScale', priority: 1 });
      ws.addConditionalFormattingRule('B2:B7', { type: 'dataBar', priority: 2 });
      ws.addConditionalFormattingRule('C2:C7', { type: 'iconSet', priority: 3, iconSet: '3Arrows' });
      ws.addConditionalFormattingRule('D2:D7', { type: 'top10', priority: 4, rank: 2, style: { font: { bold: true, color: '#C00000' } } });
      ws.addConditionalFormattingRule('E2:E7', { type: 'duplicateValues', priority: 5, style: { fill: { type: 'pattern', patternType: 'solid', fgColor: '#FFC7CE' } } });
      ws.addConditionalFormattingRule('F2:F7', { type: 'containsText', priority: 6, text: 'a', style: { font: { italics: true } } });
      for (let c = 1; c <= 6; c++) ws.column(c).setWidth(16);
    },
  },
  {
    title: 'Data bars (365)',
    office365Only: true,
    build(wb, ws) {
      ws.cell(1, 1).string('Solid data bar with negative values and axis').style({ font: { bold: true } });
      [30, -10, 20, -25, 40].forEach((v, i) => ws.cell(i + 2, 1).number(v));
      ws.addConditionalFormattingRule('A2:A6', { type: 'dataBar', priority: 1, color: '#63C384', solid: true, negativeColor: '#FF0000', borderColor: '#000000', axisColor: '#0000FF' });
      ws.column(1).setWidth(40);
    },
  },
  {
    title: 'Checkboxes (365)',
    office365Only: true,
    build(wb, ws) {
      ws.cell(1, 1).string('Task').style({ font: { bold: true } });
      ws.cell(1, 2).string('Done').style({ font: { bold: true } });
      [['Plan', true], ['Build', true], ['Test', false]].forEach(([task, done], i) => {
        ws.cell(i + 2, 1).string(task);
        ws.cell(i + 2, 2).checkbox(done);
      });
      ws.cell(5, 1).string('Done count');
      ws.cell(5, 2).formula('COUNTIF(B2:B4,TRUE)');
    },
  },
  {
    title: 'Tables',
    build(wb, ws) {
      [['apple', 3, 1.5], ['pear', 5, 2], ['plum', 2, 4.25]].forEach((row, r) => {
        ws.cell(r + 2, 1).string(row[0]);
        ws.cell(r + 2, 2).number(row[1]);
        ws.cell(r + 2, 3).number(row[2]).style({ numberFormat: '0.00' });
      });
      ws.addTable({
        ref: 'A1:D5', name: 'Fruit', totalsRow: true, style: 'TableStyleMedium2',
        columns: [{ name: 'Item', totalsRowLabel: 'Total' }, { name: 'Qty', totalsRowFunction: 'sum' },
          { name: 'Price', totalsRowFunction: 'average' }, { name: 'Value', formula: '[@Qty]*[@Price]', totalsRowFunction: 'sum' }],
      });
      for (let c = 1; c <= 4; c++) ws.column(c).setWidth(12);
    },
  },
  {
    title: 'Sparklines (365)',
    office365Only: true,
    build(wb, ws) {
      ws.cell(1, 1).string('Monthly values with sparklines in column F').style({ font: { bold: true } });
      [[5, 8, 3, 9], [2, -1, 4, -3], [7, 6, 8, 10]].forEach((row, r) => row.forEach((v, c) => ws.cell(r + 2, c + 1).number(v)));
      ws.addSparkline({ location: 'F2', range: 'A2:D2', markers: true });
      ws.addSparkline({ location: 'F3', range: 'A3:D3', type: 'column', negative: true });
      ws.addSparkline({ location: 'F4', range: 'A4:D4', type: 'winLoss' });
      ws.column(6).setWidth(20);
    },
  },
  {
    title: 'Comments (365)',
    office365Only: true,
    build(wb, ws) {
      ws.cell(1, 1).string('A threaded comment with a reply (hover or open the Comments pane)');
      ws.cell(2, 1).string('Budget').threadedComment('Is this final?', { author: 'Ann', replies: [{ text: 'Yes, approved.', author: 'Bob' }] });
      ws.cell(3, 1).string('Forecast').threadedComment('Update in March', { author: 'Bob', resolved: true });
      ws.column(1).setWidth(60);
    },
  },
  {
    title: 'Charts',
    build(wb, ws) {
      ws.cell(1, 1).string('Month').style({ font: { bold: true } });
      ws.cell(1, 2).string('Sales').style({ font: { bold: true } });
      ws.cell(1, 3).string('Costs').style({ font: { bold: true } });
      [['Jan', 10, 4], ['Feb', 20, 8], ['Mar', 30, 9], ['Apr', 25, 12]].forEach((r, i) => {
        ws.cell(i + 2, 1).string(r[0]);
        ws.cell(i + 2, 2).number(r[1]);
        ws.cell(i + 2, 3).number(r[2]);
      });
      const series = [{ name: '=Charts!$B$1', categories: 'A2:A5', values: 'B2:B5' }, { name: '=Charts!$C$1', categories: 'A2:A5', values: 'C2:C5' }];
      ws.addChart({ type: 'column', title: 'Sales and costs', xAxis: { title: 'Month' }, yAxis: { title: 'Amount' }, series, position: { from: { col: 5, row: 1 } } });
      ws.addChart({ type: 'line', title: 'Trend', series, position: { from: { col: 14, row: 1 } } });
      ws.addChart({ type: 'pie', title: 'Sales share', series: [series[0]], position: { from: { col: 5, row: 17 } } });
    },
  },
  {
    title: 'Images in cells (365)',
    office365Only: true,
    build(wb, ws) {
      ws.cell(1, 1).string('Logo placed in cell A2 (resizes with the cell)').style({ font: { bold: true } });
      ws.row(2).setHeight(40);
      ws.column(1).setWidth(60);
      ws.cell(2, 1).image({ path: path.join(MEDIA, 'logo.png'), altText: 'excel4node logo' });
    },
  },
  {
    title: 'Images',
    build(wb, ws) {
      ws.cell(1, 1).string('Image anchored at B3');
      ws.addImage({ path: path.join(MEDIA, 'logo.png'), type: 'picture', position: { type: 'oneCellAnchor', from: { col: 2, colOff: 0, row: 3, rowOff: 0 } } });
    },
  },
];

function buildDemo(compatibility) {
  const wb = new xl.Workbook({
    compatibility,
    author: 'excel4node demo',
    properties: { title: `excel4node demo (${compatibility})`, subject: 'Feature demo', company: 'excel4node' },
  });
  const about = wb.addWorksheet('About');
  about.cell(1, 1).string(`excel4node demo - ${compatibility === 'office365' ? 'Office 365' : 'older Excel (legacy)'}`).style({ font: { bold: true, size: 14 } });
  about.cell(2, 1).string(`Created with { compatibility: '${compatibility}' }`);
  about.cell(4, 1).string('Sheet').style({ font: { bold: true } });
  about.cell(4, 2).string('Needs Office 365').style({ font: { bold: true } });
  let row = 5;
  for (const section of SECTIONS) {
    if (section.office365Only && compatibility !== 'office365') {
      continue;
    }
    section.build(wb, wb.addWorksheet(section.title));
    about.cell(row, 1).string(section.title);
    about.cell(row, 2).string(section.office365Only ? 'yes' : 'no');
    row++;
  }
  about.column(1).setWidth(30);
  about.column(2).setWidth(18);
  return wb;
}

if (require.main === module) {
  const outDir = process.argv[2] || path.join(__dirname, '..', 'out', 'demo');
  fs.mkdirSync(outDir, { recursive: true });
  Promise.all(['legacy', 'office365'].map(async (mode) => {
    const result = await buildDemo(mode).writeToBuffer();
    if (!result.ok) {
      throw result.error;
    }
    const file = path.join(outDir, `demo-${mode}.xlsx`);
    fs.writeFileSync(file, result.buffer);
    console.log(file);
  })).catch((e) => {
    console.error(e && e.stack ? e.stack : e);
    process.exit(1);
  });
}

module.exports = { buildDemo, SECTIONS };
