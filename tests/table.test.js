const test = require('node:test');
const xl = require('../source/index');
const { readParts, xml } = require('./helpers/xlsx.js');

// B2: tables (§18.5.1.2). Work in every Excel version.

const attrs = (el, names) => Object.fromEntries(names.map((n) => [n, el.getAttribute(n)]));
const cellOf = (doc, ref) => {
    const cs = doc.getElementsByTagName('c');
    for (let i = 0; i < cs.length; i++) {
        if (cs[i].getAttribute('r') === ref) {
            return cs[i];
        }
    }
    return null;
};

function salesWorkbook(extra = {}) {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('S');
    [['apple', 3, 1.5], ['pear', 5, 2]].forEach((row, r) => row.forEach((v, c) => {
        typeof v === 'string' ? ws.cell(r + 3, c + 2).string(v) : ws.cell(r + 3, c + 2).number(v);
    }));
    ws.addTable(Object.assign({
        ref: 'B2:E5',
        name: 'Sales',
        totalsRow: true,
        columns: [
            { name: 'Item', totalsRowLabel: 'Total' },
            { name: 'Qty', totalsRowFunction: 'sum' },
            { name: 'Price', totalsRowFunction: 'average' },
            { name: 'Value', formula: '[@Qty]*[@Price]', totalsRowFunction: 'sum' },
        ],
    }, extra));
    return { wb, ws };
}

test('table part: columns, totals, calculated column, style and filter', async (t) => {
    const { wb } = salesWorkbook();
    const parts = await readParts(await wb.writeToBuffer());
    const table = xml(parts, 'xl/tables/table1.xml').documentElement;
    t.assert.deepStrictEqual(attrs(table, ['id', 'name', 'displayName', 'ref', 'totalsRowCount', 'headerRowCount']),
        { id: '1', name: 'Sales', displayName: 'Sales', ref: 'B2:E5', totalsRowCount: '1', headerRowCount: null });
    t.assert.strictEqual(table.getElementsByTagName('autoFilter')[0].getAttribute('ref'), 'B2:E4');
    const cols = table.getElementsByTagName('tableColumn');
    t.assert.deepStrictEqual(Array.from({ length: cols.length }, (_, i) => cols[i]).map((c) => [
        c.getAttribute('id'), c.getAttribute('name'), c.getAttribute('totalsRowLabel'), c.getAttribute('totalsRowFunction'),
        c.getElementsByTagName('calculatedColumnFormula')[0] ? c.getElementsByTagName('calculatedColumnFormula')[0].textContent : null]), [
        ['1', 'Item', 'Total', null, null],
        ['2', 'Qty', null, 'sum', null],
        ['3', 'Price', null, 'average', null],
        ['4', 'Value', null, 'sum', 'Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]'],
    ]);
    t.assert.deepStrictEqual(attrs(table.getElementsByTagName('tableStyleInfo')[0], ['name', 'showFirstColumn', 'showLastColumn', 'showRowStripes', 'showColumnStripes']),
        { name: 'TableStyleMedium9', showFirstColumn: '0', showLastColumn: '0', showRowStripes: '1', showColumnStripes: '0' });
});

test('table cells: header names, calculated column in data rows, totals row formulas', async (t) => {
    const { wb } = salesWorkbook();
    const parts = await readParts(await wb.writeToBuffer());
    const sheet = xml(parts, 'xl/worksheets/sheet1.xml');
    const sst = xml(parts, 'xl/sharedStrings.xml').getElementsByTagName('si');
    const value = (ref) => {
        const c = cellOf(sheet, ref);
        const f = c.getElementsByTagName('f')[0];
        if (f) {
            return `=${f.textContent}`;
        }
        const v = c.getElementsByTagName('v')[0].textContent;
        return c.getAttribute('t') === 's' ? sst[Number(v)].textContent : Number(v);
    };
    t.assert.deepStrictEqual(['B2', 'C2', 'D2', 'E2'].map(value), ['Item', 'Qty', 'Price', 'Value']);
    // structured references are written in full (Table[[#This Row],[Column]]); the short form is not understood by LibreOffice
    t.assert.deepStrictEqual(['E3', 'E4'].map(value), ['=Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]', '=Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]']);
    t.assert.deepStrictEqual(['B5', 'C5', 'D5', 'E5'].map(value), ['Total', '=SUBTOTAL(109,Sales[Qty])', '=SUBTOTAL(101,Sales[Price])', '=SUBTOTAL(109,Sales[Value])']);
    const tableParts = sheet.getElementsByTagName('tablePart');
    t.assert.strictEqual(tableParts.length, 1);
    const rels = xml(parts, 'xl/worksheets/_rels/sheet1.xml.rels').getElementsByTagName('Relationship');
    const rel = Array.from({ length: rels.length }, (_, i) => rels[i]).find((r) => r.getAttribute('Id') === tableParts[0].getAttribute('r:id'));
    t.assert.deepStrictEqual(attrs(rel, ['Type', 'Target']), { Type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table', Target: '../tables/table1.xml' });
    const overrides = xml(parts, '[Content_Types].xml').getElementsByTagName('Override');
    t.assert.ok(Array.from({ length: overrides.length }, (_, i) => overrides[i]).some((o) => o.getAttribute('PartName') === '/xl/tables/table1.xml' &&
        o.getAttribute('ContentType') === 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml'));
});

test('tables: default names and columns, no header, no filter, options', async (t) => {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('S');
    const ws2 = wb.addWorksheet('T');
    ws.cell(1, 1).string('Name');
    ws.addTable({ ref: 'A1:B3' });
    ws2.addTable({ ref: 'A1:A3', headerRow: false, style: 'none' });
    ws2.addTable({ ref: 'C1:C3', autoFilter: false, showColumnStripes: true, showRowStripes: false, style: 'TableStyleLight1' });
    const parts = await readParts(await wb.writeToBuffer());
    const t1 = xml(parts, 'xl/tables/table1.xml').documentElement;
    const t2 = xml(parts, 'xl/tables/table2.xml').documentElement;
    const t3 = xml(parts, 'xl/tables/table3.xml').documentElement;
    const names = (tbl) => Array.from({ length: tbl.getElementsByTagName('tableColumn').length }, (_, i) => tbl.getElementsByTagName('tableColumn')[i].getAttribute('name'));
    t.assert.deepStrictEqual([t1.getAttribute('name'), t2.getAttribute('name'), t3.getAttribute('name')], ['Table1', 'Table2', 'Table3']);
    t.assert.deepStrictEqual(names(t1), ['Name', 'Column2'], 'existing header text is used');
    t.assert.strictEqual(t2.getAttribute('headerRowCount'), '0');
    t.assert.strictEqual(t2.getElementsByTagName('autoFilter').length, 0);
    t.assert.strictEqual(t2.getElementsByTagName('tableStyleInfo')[0].getAttribute('name'), null, 'style none: no style name');
    t.assert.strictEqual(t3.getElementsByTagName('autoFilter').length, 0, 'autoFilter: false');
    t.assert.deepStrictEqual(attrs(t3.getElementsByTagName('tableStyleInfo')[0], ['name', 'showRowStripes', 'showColumnStripes']),
        { name: 'TableStyleLight1', showRowStripes: '0', showColumnStripes: '1' });
    t.assert.strictEqual(xml(parts, 'xl/worksheets/sheet2.xml').getElementsByTagName('tablePart').length, 2);
});

test('tables: invalid definitions are rejected', (t) => {
    const { wb, ws } = salesWorkbook();
    wb.addDefinedName('Taken', '1');
    const bad = [
        [{ ref: 'B4:C6' }, 'overlaps table Sales'],
        [{ ref: 'H1:H3', name: 'sales' }, 'name already used (case-insensitive)'],
        [{ ref: 'H1:H3', name: 'Taken' }, 'name used by a defined name'],
        [{ ref: 'H1:H3', name: 'A1' }, 'name looks like a cell reference'],
        [{ ref: 'H1:H1' }, 'header row needs a data row'],
        [{ ref: 'H1:I3', columns: [{ name: 'a' }] }, 'column count differs from range width'],
        [{ ref: 'H1:I3', columns: [{ name: 'a' }, { name: 'A' }] }, 'duplicate column names'],
        [{ ref: 'H1:H3', style: 'TableStyleMedium99' }, 'unknown style'],
        [{ ref: 'H1:H3', columns: [{ name: 'a', totalsRowFunction: 'median' }], totalsRow: true }, 'unknown totals function'],
        [{ ref: 'nonsense' }, 'invalid range'],
    ];
    ws.cell(10, 8, 11, 9, true).string('merged');
    bad.push([{ ref: 'H9:I12' }, 'overlaps merged cells']);
    for (const [opts, why] of bad) {
        t.assert.throws(() => ws.addTable(opts), TypeError, why);
    }
});

test('tables and defined names share one name space', (t) => {
    const { wb } = salesWorkbook();
    t.assert.throws(() => wb.addDefinedName('SALES', '1'), TypeError);
});

test('table formulas: short structured references are written in full; quoted text is unchanged', async (t) => {
    const Table = require('../source/lib/worksheet/classes/table.js');
    const full = (f) => Table.qualify('Sales', f);
    t.assert.strictEqual(full('[@Qty]*[@[Unit Price]]'), 'Sales[[#This Row],[Qty]]*Sales[[#This Row],[Unit Price]]');
    t.assert.strictEqual(full('SUM([Qty])/COUNT(Sales[Qty])'), 'SUM(Sales[Qty])/COUNT(Sales[Qty])');
    t.assert.strictEqual(full('Sales[@Qty]&"[@Qty]"'), 'Sales[[#This Row],[Qty]]&"[@Qty]"');
    t.assert.strictEqual(full('Sales[[#This Row],[Qty]]+Other[Col]'), 'Sales[[#This Row],[Qty]]+Other[Col]');
});

test('tables without totals row: totalsRowShown="0" like Excel', async (t) => {
    const wb = new xl.Workbook();
    wb.addWorksheet('S').addTable({ ref: 'A1:B3' });
    const table = xml(await readParts(await wb.writeToBuffer()), 'xl/tables/table1.xml').documentElement;
    t.assert.strictEqual(table.getAttribute('totalsRowShown'), '0');
    t.assert.strictEqual(table.getAttribute('totalsRowCount'), null);
});
