const test = require('node:test');
let xl = require('../source/index');
let Font = require('../source/lib/style/classes/font.js');

test('Change default workbook options', (t) => {

    let wb = new xl.Workbook();
    let wb2 = new xl.Workbook({
        jszip: {
            compression: 'DEFLATE'
        },
        defaultFont: {
            size: 14,
            name: 'Arial',
            color: 'FFFFFFFF'
        }
    });
    
    let wb1Font = wb.styleData.fonts[0];
    let wb2Font = wb2.styleData.fonts[0];

    t.assert.ok(wb1Font instanceof Font, 'Default Font successfully created');
    t.assert.ok(wb2Font instanceof Font, 'Updated Default Font successfully created');

    t.assert.ok(wb1Font.color === 'FF000000', 'Default font color correctly set');
    t.assert.ok(wb1Font.name === 'Calibri', 'Default font name correctly set');
    t.assert.ok(wb1Font.size === 12, 'Default font size correctly set');
    t.assert.ok(wb1Font.family === 'roman', 'Default font family correctly set');


    t.assert.ok(wb2Font.color === 'FFFFFFFF', 'Default font color correctly updated');
    t.assert.ok(wb2Font.name === 'Arial', 'Default font name correctly updated');
    t.assert.ok(wb2Font.size === 14, 'Default font size correctly updated');
    t.assert.ok(wb2Font.family === 'roman', 'Default font family correctly updated');

});
test('Sheet generation errors reject generateXML with the original error', async (t) => {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('s');
    ws.cell(1, 1).string('x');
    const boom = new TypeError('boom');
    ws.cells.A1.addToXMLele = () => {
        throw boom;
    };
    await t.assert.rejects(ws.generateXML(), (e) => e === boom);
    // writeToBuffer/write results for this case: tests/write.test.js
});

test('Shared strings and conditional formatting styles are stored once', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('s');
    ws.cell(1, 1).string('same');
    ws.cell(2, 1).string('same');
    ws.cell(3, 1).string('other');
    ws.cell(4, 1).string(['rich ', { bold: true, value: 'text' }]);
    ws.cell(5, 1).string(['rich ', { bold: true, value: 'text' }]);
    ws.cell(6, 1).string('0');
    t.assert.strictEqual(ws.cells.A1.v, ws.cells.A2.v);
    t.assert.strictEqual(ws.cells.A4.v, ws.cells.A5.v);
    t.assert.notStrictEqual(ws.cells.A1.v, ws.cells.A3.v);
    t.assert.strictEqual(wb.sharedStrings.length, 4);

    const bold = { font: { bold: true } };
    ws.addConditionalFormattingRule('B1:B2', { type: 'expression', priority: 1, formula: 'B1>0', style: wb.createStyle(bold) });
    ws.addConditionalFormattingRule('C1:C2', { type: 'expression', priority: 2, formula: 'C1>0', style: wb.createStyle(bold) });
    ws.addConditionalFormattingRule('D1:D2', { type: 'expression', priority: 3, formula: 'D1>0', style: wb.createStyle({ font: { italics: true } }) });
    const parts = await readParts(await wb.writeToBuffer());
    t.assert.strictEqual(xml(parts, 'xl/styles.xml').getElementsByTagName('dxf').length, 2);
    t.assert.strictEqual(xml(parts, 'xl/sharedStrings.xml').getElementsByTagName('si').length, 4);
});

test('workbookView options are written, including false values (README Workbook constructor)', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook({ workbookView: {
        showSheetTabs: false, showHorizontalScroll: false, showVerticalScroll: false, autoFilterDateGrouping: false,
        tabRatio: 600, windowWidth: 28800, windowHeight: 17620, xWindow: 10, yWindow: 440, visibility: 'visible', firstSheet: 1,
    } });
    wb.addWorksheet('a');
    wb.addWorksheet('b');
    const view = xml(await readParts(await wb.writeToBuffer()), 'xl/workbook.xml').getElementsByTagName('workbookView')[0];
    const get = (n) => view.getAttribute(n);
    t.assert.deepStrictEqual(['showSheetTabs', 'showHorizontalScroll', 'showVerticalScroll', 'autoFilterDateGrouping'].map(get), ['0', '0', '0', '0']);
    t.assert.deepStrictEqual(['tabRatio', 'windowWidth', 'windowHeight', 'xWindow', 'yWindow', 'visibility', 'firstSheet'].map(get),
        ['600', '28800', '17620', '10', '440', 'visible', '1']);
});

test('logLevel 0 (the default) suppresses all log output (README)', (t) => {
    const calls = [];
    const saved = {};
    for (const k of ['debug', 'log', 'info', 'warn', 'error']) {
        saved[k] = console[k];
        console[k] = () => calls.push(k);
    }
    try {
        for (const opts of [{}, { logLevel: 0 }]) {
            const ws = new xl.Workbook(opts).addWorksheet('l');
            ws.addPageBreak('bogus', 1);
            ws.cell(1, 1, 2, 2, true);
            ws.cell(2, 2, 3, 3, true);
        }
        t.assert.deepStrictEqual(calls, []);
        const ws = new xl.Workbook({ logLevel: 2 }).addWorksheet('l');
        ws.addPageBreak('bogus', 1);
        t.assert.deepStrictEqual(calls, ['warn'], 'logLevel 2 shows warnings');
    } finally {
        Object.assign(console, saved);
    }
});

test('A custom logger receives warnings; an invalid one is replaced by the default logger', (t) => {
    const warned = [];
    const ws = new xl.Workbook({ logger: { warn: (m) => warned.push(m), error: () => {} } }).addWorksheet('l');
    ws.addPageBreak('bogus', 1);
    t.assert.strictEqual(warned.length, 1);
    const wb = new xl.Workbook({ logger: { warn: 'not a function' } });
    t.assert.strictEqual(typeof wb.logger.warn, 'function');
    t.assert.strictEqual(typeof wb.logger.error, 'function');
});

test('Author, number formats and an empty workbook', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook({ author: 'Jane Doe' });
    const ws = wb.addWorksheet('n');
    ws.cell(1, 1).number(1).style({ numberFormat: '0.000' });
    ws.cell(2, 1).number(1).style({ numberFormat: '0.000' });
    ws.cell(3, 1).number(1).style({ numberFormat: '#,##0.0' });
    ws.cell(4, 1).number(1).style({ numberFormat: 10 });
    const parts = await readParts(await wb.writeToBuffer());
    const core = xml(parts, 'docProps/core.xml');
    t.assert.strictEqual(core.getElementsByTagName('dc:creator')[0].textContent, 'Jane Doe');
    const numFmts = xml(parts, 'xl/styles.xml').getElementsByTagName('numFmt');
    const fmts = [];
    for (let i = 0; i < numFmts.length; i++) {
        fmts.push([numFmts[i].getAttribute('numFmtId'), numFmts[i].getAttribute('formatCode')]);
    }
    // custom formats use ids from 164 (§18.8.30); built-in formats are referenced by id only
    t.assert.ok(fmts.some(([id, code]) => code === '0.000' && Number(id) >= 164));
    t.assert.ok(fmts.some(([id, code]) => code === '#,##0.0' && Number(id) >= 164));
    t.assert.strictEqual(fmts.filter(([, code]) => code === '0.000').length, 1, 'same format stored once');
    t.assert.strictEqual(new Set(fmts.map(([id]) => id)).size, fmts.length, 'ids are unique');
    const xfs = xml(parts, 'xl/styles.xml').getElementsByTagName('cellXfs')[0].getElementsByTagName('xf');
    t.assert.strictEqual(xfs[ws.cells.A4.s].getAttribute('numFmtId'), '10');

    // A workbook needs at least one sheet (§18.2.20): writing an empty workbook adds one
    const empty = xml(await readParts(await new xl.Workbook().writeToBuffer()), 'xl/workbook.xml');
    t.assert.strictEqual(empty.getElementsByTagName('sheet').length, 1);
});

test('Document properties: title, subject, keywords, description, category (core) and company, manager (app)', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook({ author: 'Ann', properties: { title: 'Report', subject: 'Sales', keywords: 'q1, sales', description: 'Quarterly', category: 'Finance', company: 'ACME', manager: 'Bob' } });
    wb.addWorksheet('Data');
    wb.addWorksheet('Other');
    const parts = await readParts(await wb.writeToBuffer());
    const core = xml(parts, 'docProps/core.xml');
    const text = (doc, tag) => (doc.getElementsByTagName(tag)[0] || { textContent: null }).textContent;
    t.assert.deepStrictEqual(['dc:title', 'dc:subject', 'dc:creator', 'cp:keywords', 'dc:description', 'cp:category'].map((n) => text(core, n)),
        ['Report', 'Sales', 'Ann', 'q1, sales', 'Quarterly', 'Finance']);
    const app = xml(parts, 'docProps/app.xml');
    t.assert.deepStrictEqual(['Company', 'Manager'].map((n) => text(app, n)), ['ACME', 'Bob']);
    const titles = app.getElementsByTagName('TitlesOfParts')[0].getElementsByTagName('vt:lpstr');
    t.assert.deepStrictEqual([titles[0].textContent, titles[1].textContent], ['Data', 'Other']);
    const ct = xml(parts, '[Content_Types].xml').getElementsByTagName('Override');
    t.assert.ok(Array.from({ length: ct.length }, (_, i) => ct[i]).some((o) => o.getAttribute('PartName') === '/docProps/app.xml' &&
        o.getAttribute('ContentType') === 'application/vnd.openxmlformats-officedocument.extended-properties+xml'));
    const rels = xml(parts, '_rels/.rels').getElementsByTagName('Relationship');
    t.assert.ok(Array.from({ length: rels.length }, (_, i) => rels[i]).some((r) => r.getAttribute('Target') === 'docProps/app.xml' &&
        r.getAttribute('Type') === 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties'));
});

test('Document properties: app.xml only when company or manager is set; unknown or non-text properties are rejected', async (t) => {
    const { readParts } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook({ properties: { title: 'Only a title' } });
    wb.addWorksheet('s');
    t.assert.strictEqual((await readParts(await wb.writeToBuffer()))['docProps/app.xml'], undefined);
    t.assert.throws(() => new xl.Workbook({ properties: { comments: 'x' } }), TypeError);
    t.assert.throws(() => new xl.Workbook({ properties: { title: 5 } }), TypeError);
});

test('app.xml lists named ranges and print areas after the sheets, like Excel', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook({ properties: { company: 'ACME' } });
    const data = wb.addWorksheet('Data');
    wb.addWorksheet('Other Sheet');
    wb.addDefinedName('Zeta', '1');
    wb.addDefinedName('Items', 'Data!$A$1:$A$3');
    wb.addDefinedName('LocalTotal', "'Other Sheet'!$A$1", { scope: 'Other Sheet' });
    data.setPrintArea(1, 1, 2, 2);
    const app = xml(await readParts(await wb.writeToBuffer()), 'docProps/app.xml');
    const strings = (el) => Array.from({ length: el.getElementsByTagName('vt:lpstr').length }, (_, i) => el.getElementsByTagName('vt:lpstr')[i].textContent);
    const counts = (el) => Array.from({ length: el.getElementsByTagName('vt:i4').length }, (_, i) => el.getElementsByTagName('vt:i4')[i].textContent);
    const pairs = app.getElementsByTagName('HeadingPairs')[0];
    t.assert.deepStrictEqual(strings(pairs), ['Worksheets', 'Named Ranges']);
    t.assert.deepStrictEqual(counts(pairs), ['2', '3']);
    t.assert.deepStrictEqual(strings(app.getElementsByTagName('TitlesOfParts')[0]), ['Data', 'Other Sheet', 'Items', "'Other Sheet'!LocalTotal", 'Data!Print_Area']);
});
