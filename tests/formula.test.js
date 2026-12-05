const test = require('node:test');
const xl = require('../source/index');
const { readParts, xml } = require('./helpers/xlsx.js');

// A1: functions added after Excel 2007 (XLOOKUP, IFS, CONCAT, ...) are stored with the _xlfn. prefix in Office 365
// workbooks. Legacy workbooks keep the formula as written and log a warning.

const sheetXml = async (wb) => xml(await readParts(await wb.writeToBuffer()), 'xl/worksheets/sheet1.xml');
const formulas = (doc) => {
    const out = {};
    const cells = doc.getElementsByTagName('c');
    for (let i = 0; i < cells.length; i++) {
        const f = cells[i].getElementsByTagName('f')[0];
        if (f) {
            out[cells[i].getAttribute('r')] = f.textContent;
        }
    }
    return out;
};

test('office365: newer functions get their prefix; classic functions, text and sheet names are unchanged', async (t) => {
    const wb = new xl.Workbook({ compatibility: 'office365' });
    const ws = wb.addWorksheet('s');
    ws.cell(1, 1).formula('CONCAT("a","b")');
    ws.cell(2, 1).formula('IFS(B1>1,"big",TRUE,"small")&TEXTJOIN(",",TRUE,B1:B3)');
    ws.cell(3, 1).formula('SUM(B1:B3)+concat("CONCAT(",B1)');
    ws.cell(4, 1).formula('_xlfn.CONCAT("x")');
    ws.cell(5, 1).formula("'IFS(odd'!A1&SWITCHED(1)");
    t.assert.deepStrictEqual(formulas(await sheetXml(wb)), {
        A1: '_xlfn.CONCAT("a","b")',
        A2: '_xlfn.IFS(B1>1,"big",TRUE,"small")&_xlfn.TEXTJOIN(",",TRUE,B1:B3)',
        A3: 'SUM(B1:B3)+_xlfn.concat("CONCAT(",B1)',
        A4: '_xlfn.CONCAT("x")',
        A5: "'IFS(odd'!A1&SWITCHED(1)",
    });
});

test('office365: conditional formatting and data validation formulas get prefixes too', async (t) => {
    const wb = new xl.Workbook({ compatibility: 'office365' });
    const ws = wb.addWorksheet('s');
    ws.addConditionalFormattingRule('A1:A3', { type: 'expression', priority: 1, formula: 'ISNUMBER(XMATCH(A1,FILTER(B1:B3,B1:B3>0)))' });
    ws.addDataValidation({ sqref: 'C1', type: 'custom', formulas: ['=IFS(C1>0,TRUE)'] });
    const doc = await sheetXml(wb);
    t.assert.strictEqual(doc.getElementsByTagName('formula')[0].textContent, 'ISNUMBER(_xlfn.XMATCH(A1,_xlfn._xlws.FILTER(B1:B3,B1:B3>0)))');
    t.assert.strictEqual(doc.getElementsByTagName('formula1')[0].textContent, '=_xlfn.IFS(C1>0,TRUE)');
});

test('legacy: formulas are written as given and newer functions are reported to the logger', async (t) => {
    const warnings = [];
    const wb = new xl.Workbook({ logger: { warn: (m) => warnings.push(m), error: () => {} } });
    const ws = wb.addWorksheet('Data');
    ws.cell(1, 1).formula('CONCAT("a","b")');
    ws.cell(2, 1).formula('SUM(B1:B3)');
    t.assert.deepStrictEqual(formulas(await sheetXml(wb)), { A1: 'CONCAT("a","b")', A2: 'SUM(B1:B3)' });
    t.assert.strictEqual(warnings.length, 1);
    t.assert.match(warnings[0], /Data!A1.*CONCAT.*older Excel.*office365/);
});

// A2: spill (dynamic array) formulas - Office 365 only
const cellEl = (doc, ref) => {
    const cells = doc.getElementsByTagName('c');
    for (let i = 0; i < cells.length; i++) {
        if (cells[i].getAttribute('r') === ref) {
            return cells[i];
        }
    }
    return null;
};
const spill = (doc, ref) => {
    const c = cellEl(doc, ref);
    const f = c.getElementsByTagName('f')[0];
    return { cm: c.getAttribute('cm'), t: f.getAttribute('t'), ref: f.getAttribute('ref'), formula: f.textContent };
};

test('office365: spill formulas are detected or requested, and get cell metadata', async (t) => {
    const wb = new xl.Workbook({ compatibility: 'office365' });
    const ws = wb.addWorksheet('s');
    [3, 1, 2].forEach((v, i) => ws.cell(i + 1, 1).number(v));
    ws.cell(1, 3).formula('SORT(A1:A3)');
    ws.cell(1, 4).formula('A1:A3*2', { dynamic: true });
    ws.cell(1, 5).formula('UNIQUE(A1:A3)', { dynamic: false });
    ws.cell(1, 6).formula('SUM(A1:A3)');
    const parts = await readParts(await wb.writeToBuffer());
    const doc = xml(parts, 'xl/worksheets/sheet1.xml');
    t.assert.deepStrictEqual(spill(doc, 'C1'), { cm: '1', t: 'array', ref: 'C1', formula: '_xlfn._xlws.SORT(A1:A3)' });
    t.assert.deepStrictEqual(spill(doc, 'D1'), { cm: '1', t: 'array', ref: 'D1', formula: 'A1:A3*2' });
    t.assert.deepStrictEqual(spill(doc, 'E1'), { cm: null, t: null, ref: null, formula: '_xlfn.UNIQUE(A1:A3)' });
    t.assert.deepStrictEqual(spill(doc, 'F1'), { cm: null, t: null, ref: null, formula: 'SUM(A1:A3)' });

    const meta = xml(parts, 'xl/metadata.xml');
    t.assert.strictEqual(meta.getElementsByTagName('metadataType')[0].getAttribute('name'), 'XLDAPR');
    t.assert.strictEqual(meta.getElementsByTagName('xda:dynamicArrayProperties')[0].getAttribute('fDynamic'), '1');
    t.assert.strictEqual(meta.getElementsByTagName('cellMetadata')[0].getElementsByTagName('bk').length, 1);
    const overrides = xml(parts, '[Content_Types].xml').getElementsByTagName('Override');
    const types = Array.from({ length: overrides.length }, (_, i) => overrides[i]).filter((o) => o.getAttribute('PartName') === '/xl/metadata.xml').map((o) => o.getAttribute('ContentType'));
    t.assert.deepStrictEqual(types, ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml']);
    const rels = xml(parts, 'xl/_rels/workbook.xml.rels').getElementsByTagName('Relationship');
    const metaRels = Array.from({ length: rels.length }, (_, i) => rels[i]).filter((r) => r.getAttribute('Type').endsWith('/sheetMetadata')).map((r) => r.getAttribute('Target'));
    t.assert.deepStrictEqual(metaRels, ['metadata.xml']);
});

test('office365: no metadata part when there are no spill formulas', async (t) => {
    const wb = new xl.Workbook({ compatibility: 'office365' });
    wb.addWorksheet('s').cell(1, 1).formula('SUM(1,2)');
    t.assert.strictEqual((await readParts(await wb.writeToBuffer()))['xl/metadata.xml'], undefined);
});

test('legacy: spill formulas are not written; requesting one is a compatibility error', async (t) => {
    const wb = new xl.Workbook({ logger: { warn: () => {}, error: () => {} } });
    const ws = wb.addWorksheet('s');
    ws.cell(1, 1).formula('SORT(B1:B3)');
    t.assert.throws(() => ws.cell(2, 1).formula('B1:B3*2', { dynamic: true }), (e) => e instanceof xl.WorkbookError && e.code === 'E4N_COMPATIBILITY');
    const parts = await readParts(await wb.writeToBuffer());
    t.assert.deepStrictEqual(spill(xml(parts, 'xl/worksheets/sheet1.xml'), 'A1'), { cm: null, t: null, ref: null, formula: 'SORT(B1:B3)' });
    t.assert.strictEqual(parts['xl/metadata.xml'], undefined);
});
