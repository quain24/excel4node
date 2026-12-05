const test = require('node:test');
const DOMParser = require('@xmldom/xmldom').DOMParser;
const xl = require('../source/index');

test('Cell coverage', (t) => {
    t.plan(1);
    let wb = new xl.Workbook();
    let ws = wb.addWorksheet('test');
    let cellAccessor = ws.cell(1, 1);
    t.assert.ok(cellAccessor, 'Correctly generated cellAccessor object');
});

test('Cell returns correct number of cell references', (t) => {
    t.plan(1);
    let wb = new xl.Workbook();
    let ws = wb.addWorksheet('test');
    let cellAccessor = ws.cell(1, 1, 5, 2);
    t.assert.ok(cellAccessor.excelRefs.length === 10, 'cellAccessor returns correct number of cellRefs');
});

test('Add String to cell', (t) => {
    t.plan(3);
    let wb = new xl.Workbook();
    let ws = wb.addWorksheet('test');
    let cell = ws.cell(1, 1).string('my test string');
    let thisCell = ws.cells[cell.excelRefs[0]];
    t.assert.ok(thisCell.t === 's', 'cellType set to sharedString');
    t.assert.ok(typeof (thisCell.v) === 'number', 'cell Value is a number');
    t.assert.ok(wb.sharedStrings[thisCell.v] === 'my test string', 'Cell sharedString value is correct');
});

test('Replace null or undefined value with empty string', (t) => {
    t.plan(3);
    let wb = new xl.Workbook();
    let ws = wb.addWorksheet('test');
    let cell = ws.cell(1, 1).string(null);
    let thisCell = ws.cells[cell.excelRefs[0]];
    t.assert.ok(thisCell.t === 's', 'cellType set to sharedString');
    t.assert.ok(typeof (thisCell.v) === 'number', 'cell Value is a number');
    t.assert.ok(wb.sharedStrings[thisCell.v] === '', 'Cell is empty string');
});

test('Add Number to cell', (t) => {
    t.plan(3);
    let wb = new xl.Workbook();
    let ws = wb.addWorksheet('test');
    let cell = ws.cell(1, 1).number(10);
    let thisCell = ws.cells[cell.excelRefs[0]];
    t.assert.ok(thisCell.t === 'n', 'cellType set to number');
    t.assert.ok(typeof (thisCell.v) === 'number', 'cell Value is a number');
    t.assert.ok(thisCell.v === 10, 'Cell value value is correct');
});

test('Add Boolean to cell', (t) => {
    t.plan(3);
    let wb = new xl.Workbook();
    let ws = wb.addWorksheet('test');
    let cell = ws.cell(1, 1).bool(true);
    let thisCell = ws.cells[cell.excelRefs[0]];
    t.assert.ok(thisCell.t === 'b', 'cellType set to boolean');
    t.assert.ok(typeof (thisCell.v) === 'string', 'cell Value is a string');
    t.assert.ok(thisCell.v === '1' || thisCell.v === '0', 'Cell value value is correct');
});

test('Add Formula to cell', (t) => {
    t.plan(4);
    let wb = new xl.Workbook();
    let ws = wb.addWorksheet('test');
    let cell = ws.cell(1, 1).formula('SUM(A1:A10)');
    let thisCell = ws.cells[cell.excelRefs[0]];
    t.assert.ok(thisCell.t === null, 'cellType is not set');
    t.assert.ok(thisCell.v === null, 'cellValue is not set');
    t.assert.ok(typeof (thisCell.f) === 'string', 'cell Formula is a string');
    t.assert.ok(thisCell.f === 'SUM(A1:A10)', 'Cell value value is correct');
});

test('Add Comment to cell', async (t) => {
    let wb = new xl.Workbook();
    let ws = wb.addWorksheet('test');
    let cell = ws.cell(1, 1).comment('My test comment');
    let ref = cell.excelRefs[0];
    t.assert.ok(ws.comments[ref].comment === 'My test comment');
    await ws.generateCommentsXML().then((XML) => {
        let doc = new DOMParser().parseFromString(XML, 'text/xml');
        let testComment = doc.getElementsByTagName('commentList')[0];
        t.assert.ok(testComment.textContent === 'My test comment', 'Verify comment text is correct');
    });
});

test('Comments get unique GUIDs in registry format (§18.7.3 guid)', async (t) => {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('test');
    ws.cell(1, 1).comment('one');
    ws.cell(2, 1).comment('two');
    const doc = new DOMParser().parseFromString(await ws.generateCommentsXML(), 'text/xml');
    const comments = doc.getElementsByTagName('comment');
    const guids = [comments[0].getAttribute('guid'), comments[1].getAttribute('guid')];
    for (const g of guids) {
        t.assert.match(g, /^\{[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}\}$/);
    }
    t.assert.notStrictEqual(guids[0], guids[1]);
});

test('Cell values: dates use the workbook date format, merged ranges hold one value, ranges fill every cell', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook({ dateFormat: 'yyyy-mm-dd' });
    const ws = wb.addWorksheet('v');
    ws.cell(1, 1).date(new Date('2006-02-01T00:00:00Z'));
    ws.cell(2, 1, 2, 3, true).string('merged');
    ws.cell(3, 1, 3, 3).number(7);
    ws.cell(4, 1).bool(true);
    ws.cell(4, 2).bool(false);
    const parts = await readParts(await wb.writeToBuffer());
    const sheet = xml(parts, 'xl/worksheets/sheet1.xml');
    const cell = (ref) => {
        const cs = sheet.getElementsByTagName('c');
        for (let i = 0; i < cs.length; i++) {
            if (cs[i].getAttribute('r') === ref) {
                return cs[i];
            }
        }
        return null;
    };
    const value = (ref) => {
        const v = cell(ref) && cell(ref).getElementsByTagName('v')[0];
        return v ? v.textContent : null;
    };
    t.assert.strictEqual(value('A1'), '38749', '2006-02-01 is serial 38749 (§18.17.4.1)');
    const xfs = xml(parts, 'xl/styles.xml').getElementsByTagName('cellXfs')[0].getElementsByTagName('xf');
    const numFmtId = xfs[Number(cell('A1').getAttribute('s'))].getAttribute('numFmtId');
    const numFmts = xml(parts, 'xl/styles.xml').getElementsByTagName('numFmt');
    let code = null;
    for (let i = 0; i < numFmts.length; i++) {
        if (numFmts[i].getAttribute('numFmtId') === numFmtId) {
            code = numFmts[i].getAttribute('formatCode');
        }
    }
    t.assert.ok(code && code.endsWith('yyyy-mm-dd'), `date cell number format ${code} uses the workbook dateFormat`);

    t.assert.strictEqual(sheet.getElementsByTagName('mergeCell')[0].getAttribute('ref'), 'A2:C2');
    t.assert.notStrictEqual(value('A2'), null);
    t.assert.strictEqual(value('B2'), null, 'only the first cell of a merged range holds the value');
    t.assert.deepStrictEqual([value('A3'), value('B3'), value('C3')], ['7', '7', '7']);
    t.assert.deepStrictEqual([cell('A4').getAttribute('t'), value('A4'), value('B4')], ['b', '1', '0']);
});

test('Cell setters reject values of the wrong type', (t) => {
    const ws = new xl.Workbook().addWorksheet('e');
    t.assert.throws(() => ws.cell(1, 1).number('12'), TypeError);
    t.assert.throws(() => ws.cell(1, 1).bool('yes'), TypeError);
    t.assert.throws(() => ws.cell(1, 1).formula(12), TypeError);
    t.assert.throws(() => ws.cell(1, 1).date('not a date'), TypeError);
});

test('Overlapping merged ranges are rejected and logged', async (t) => {
    const errors = [];
    const wb = new xl.Workbook({ logger: { warn: () => {}, error: (m) => errors.push(m) } });
    const ws = wb.addWorksheet('m');
    ws.cell(1, 1, 2, 2, true).string('first');
    ws.cell(2, 2, 3, 3, true).string('overlaps');
    t.assert.deepStrictEqual(ws.mergedCells, ['A1:B2']);
    t.assert.strictEqual(errors.length, 1);
});

test('Rich text runs keep their properties until changed (README complex strings)', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook();
    wb.addWorksheet('r').cell(1, 1).string(['a', { bold: true, value: 'b' }, 'c', { bold: false, color: '#FF0000', value: 'd' }]);
    const sst = xml(await readParts(await wb.writeToBuffer()), 'xl/sharedStrings.xml');
    const runs = sst.getElementsByTagName('r');
    const out = [];
    for (let i = 0; i < runs.length; i++) {
        const rPr = runs[i].getElementsByTagName('rPr')[0];
        const color = rPr.getElementsByTagName('color')[0];
        out.push([runs[i].getElementsByTagName('t')[0].textContent, rPr.getElementsByTagName('b').length === 1, color ? color.getAttribute('rgb') : null]);
    }
    t.assert.deepStrictEqual(out, [['a', false, null], ['bc', true, null], ['d', false, 'FFFF0000']]);
});

test('Comment VML anchors use zero-based row and column (x:Row, x:Column)', async (t) => {
    const wb = new xl.Workbook({ author: 'Ann Author' });
    const ws = wb.addWorksheet('c');
    ws.cell(3, 2).comment('note');
    const vml = await ws.generateCommentsVmlXML();
    t.assert.match(vml, /<x:Row>2<\/x:Row>/);
    t.assert.match(vml, /<x:Column>1<\/x:Column>/);
    const doc = new DOMParser().parseFromString(await ws.generateCommentsXML(), 'text/xml');
    t.assert.strictEqual(doc.getElementsByTagName('author')[0].textContent, 'Ann Author');
    t.assert.strictEqual(doc.getElementsByTagName('comment')[0].getAttribute('ref'), 'B3');
});

test('cell.note() is the Office 365 name for cell.comment() and gives the same output', async (t) => {
    const build = async (method) => {
        const wb = new xl.Workbook({ author: 'A' });
        const ws = wb.addWorksheet('n');
        ws.cell(2, 3)[method]('my note', { visibility: 'visible', fillColor: '#ABCDEF' });
        t.assert.strictEqual(ws.comments.C2.comment, 'my note');
        return [await ws.generateCommentsVmlXML(), (await ws.generateCommentsXML()).replace(/guid="[^"]+"/, '')];
    };
    t.assert.deepStrictEqual(await build('note'), await build('comment'));
});
