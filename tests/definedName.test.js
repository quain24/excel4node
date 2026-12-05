const test = require('node:test');
const xl = require('../source/index');
const { readParts, xml } = require('./helpers/xlsx.js');

// B9: named ranges (defined names, §18.2.5). Works in every Excel version.

const definedNames = async (wb) => {
    const list = xml(await readParts(await wb.writeToBuffer()), 'xl/workbook.xml').getElementsByTagName('definedName');
    return Array.from({ length: list.length }, (_, i) => list[i]).map((d) => ({
        name: d.getAttribute('name'), localSheetId: d.getAttribute('localSheetId'), comment: d.getAttribute('comment'),
        hidden: d.getAttribute('hidden'), text: d.textContent,
    }));
};

test('addDefinedName: workbook and sheet scope, comment, hidden, leading = removed', async (t) => {
    const wb = new xl.Workbook();
    wb.addWorksheet('Data');
    wb.addWorksheet('Other');
    t.assert.strictEqual(wb.addDefinedName('Items', 'Data!$A$1:$A$3'), wb, 'returns the workbook');
    wb.addDefinedName('Rate', '=0.2', { comment: 'VAT rate', hidden: true });
    wb.addDefinedName('Local', "'Other'!$B$2", { scope: 'Other' });
    t.assert.deepStrictEqual(await definedNames(wb), [
        { name: 'Items', localSheetId: null, comment: null, hidden: null, text: 'Data!$A$1:$A$3' },
        { name: 'Rate', localSheetId: null, comment: 'VAT rate', hidden: '1', text: '0.2' },
        { name: 'Local', localSheetId: '1', comment: null, hidden: null, text: "'Other'!$B$2" },
    ]);
});

test('addDefinedName: Excel name rules', (t) => {
    const wb = new xl.Workbook();
    wb.addWorksheet('Data');
    for (const ok of ['Total', '_tax', '\\path', 'a.b_c1', 'ABCD1', 'XFE1', 'Rate2024']) {
        t.assert.doesNotThrow(() => new xl.Workbook().addDefinedName(ok, '1'), ok);
    }
    for (const bad of ['', '1abc', 'my name', 'A1', 'xfd1048576', 'R1C1', 'r2c', 'R', 'c', 'a'.repeat(256), '_xlnm.Print_Area', 'a-b']) {
        t.assert.throws(() => wb.addDefinedName(bad, '1'), TypeError, JSON.stringify(bad));
    }
    t.assert.throws(() => wb.addDefinedName('X', 42), TypeError, 'refersTo must be a string');
    t.assert.throws(() => wb.addDefinedName('X', '1', { scope: 'NoSuchSheet' }), TypeError, 'scope must be an existing sheet');
});

test('addDefinedName: unique per scope, ignoring case', (t) => {
    const wb = new xl.Workbook();
    wb.addWorksheet('Data');
    wb.addDefinedName('Total', '1');
    t.assert.throws(() => wb.addDefinedName('TOTAL', '2'), TypeError);
    t.assert.doesNotThrow(() => wb.addDefinedName('Total', '2', { scope: 'Data' }));
    t.assert.throws(() => wb.addDefinedName('total', '3', { scope: 'Data' }), TypeError);
});

test('addDefinedName: newer functions follow the compatibility mode', async (t) => {
    const wb = new xl.Workbook({ compatibility: 'office365' });
    wb.addWorksheet('Data');
    wb.addDefinedName('Joined', 'TEXTJOIN(",",TRUE,Data!$A$1:$A$3)');
    t.assert.strictEqual((await definedNames(wb))[0].text, '_xlfn.TEXTJOIN(",",TRUE,Data!$A$1:$A$3)');
});
