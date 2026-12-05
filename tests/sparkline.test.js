const test = require('node:test');
const xl = require('../source/index');
const { readParts, xml } = require('./helpers/xlsx.js');

// B7: sparklines (x14 extension). Office 365 only under the "Excel 2007 format" rule.

const serialize = (el) => new (require('@xmldom/xmldom').XMLSerializer)().serializeToString(el).replace(/ xmlns(:\w+)?="[^"]*"/g, '');
const DEFAULT_COLORS = '<x14:colorSeries theme="4" tint="-0.499984740745262"/><x14:colorNegative theme="5"/><x14:colorAxis rgb="FF000000"/>' +
    '<x14:colorMarkers theme="4" tint="-0.499984740745262"/><x14:colorFirst theme="4" tint="0.39997558519241921"/>' +
    '<x14:colorLast theme="4" tint="0.39997558519241921"/><x14:colorHigh theme="4"/><x14:colorLow theme="4"/>';

test('office365: sparklines are written as x14 sparkline groups (last added first, like Excel)', async (t) => {
    const wb = new xl.Workbook({ compatibility: 'office365' });
    const ws = wb.addWorksheet('S');
    [[1, 3, -2, 5], [2, 1, 4, 3]].forEach((row, r) => row.forEach((v, c) => ws.cell(r + 1, c + 1).number(v)));
    t.assert.strictEqual(ws.addSparkline({ location: 'F1', range: 'A1:D1' }), ws);
    ws.addSparkline({ location: 'F2', range: 'S!A2:D2', type: 'column', markers: true, high: true, low: true, negative: true, color: '#FF0000' });
    ws.addSparkline({ location: 'F3', range: 'A1:D1', type: 'winLoss', displayEmptyCellsAs: 'zero' });
    const parts = await readParts(await wb.writeToBuffer());
    const doc = xml(parts, 'xl/worksheets/sheet1.xml');
    const ext = serialize(doc.documentElement.lastChild);
    t.assert.strictEqual(ext, '<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups>' +
        `<x14:sparklineGroup type="stacked" displayEmptyCellsAs="zero">${DEFAULT_COLORS}<x14:sparklines><x14:sparkline><xm:f>S!A1:D1</xm:f><xm:sqref>F3</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>` +
        `<x14:sparklineGroup type="column" displayEmptyCellsAs="gap" markers="1" high="1" low="1" negative="1">${DEFAULT_COLORS.replace('<x14:colorSeries theme="4" tint="-0.499984740745262"/>', '<x14:colorSeries rgb="FFFF0000"/>')}` +
        '<x14:sparklines><x14:sparkline><xm:f>S!A2:D2</xm:f><xm:sqref>F2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>' +
        `<x14:sparklineGroup displayEmptyCellsAs="gap">${DEFAULT_COLORS}<x14:sparklines><x14:sparkline><xm:f>S!A1:D1</xm:f><xm:sqref>F1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>` +
        '</x14:sparklineGroups></ext></extLst>');
    t.assert.ok(parts['xl/theme/theme1.xml'], 'default colours use the theme');
});

test('sparklines: ranges on sheets with spaces are quoted; extended data bars and sparklines share the extension list', async (t) => {
    const wb = new xl.Workbook({ compatibility: 'office365' });
    const ws = wb.addWorksheet('My Data');
    ws.addSparkline({ location: 'E1', range: 'A1:D1' });
    ws.addConditionalFormattingRule('A1:D1', { type: 'dataBar', priority: 1, negativeColor: '#FF0000' });
    const doc = xml(await readParts(await wb.writeToBuffer()), 'xl/worksheets/sheet1.xml');
    const exts = doc.documentElement.lastChild.getElementsByTagName('ext');
    const uris = Array.from({ length: exts.length }, (_, i) => exts[i].getAttribute('uri')).filter((u) => u !== '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}');
    t.assert.deepStrictEqual(uris, ['{78C0D931-6437-407d-A8EE-F0AAD7539E65}', '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}']);
    t.assert.strictEqual(doc.getElementsByTagName('xm:f')[0].textContent, "'My Data'!A1:D1");
});

test('sparklines: legacy workbooks get a compatibility error; invalid options are rejected', (t) => {
    t.assert.throws(() => new xl.Workbook().addWorksheet('S').addSparkline({ location: 'A1', range: 'B1:C1' }),
        (e) => e instanceof xl.WorkbookError && e.code === 'E4N_COMPATIBILITY');
    const ws = new xl.Workbook({ compatibility: 'office365' }).addWorksheet('S');
    for (const bad of [{ range: 'A1:B1' }, { location: 'A1:A2', range: 'B1:C1' }, { location: 'A1' }, { location: 'A1', range: 'B1:C1', type: 'pie' },
        { location: 'A1', range: 'B1:C1', displayEmptyCellsAs: 'nothing' }, { location: 'A1', range: 'B1:C1', markers: 'yes' }]) {
        t.assert.throws(() => ws.addSparkline(bad), TypeError, JSON.stringify(bad));
    }
});
