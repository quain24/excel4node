const test = require('node:test');
const xl = require('../source/index');
const { readParts, xml } = require('./helpers/xlsx.js');

// B4: conditional formatting types (§18.3.1.10 cfRule). All work in every Excel version except the
// extended data bar options (negative colour, border, axis, solid fill), which are Office 365 only.

const serialize = (el) => new (require('@xmldom/xmldom').XMLSerializer)().serializeToString(el);

async function rules(wbOpts, add) {
    const wb = new xl.Workbook(wbOpts);
    const ws = wb.addWorksheet('S');
    add(ws, wb);
    const parts = await readParts(await wb.writeToBuffer());
    const doc = xml(parts, 'xl/worksheets/sheet1.xml');
    const list = doc.getElementsByTagName('cfRule');
    return { parts, doc, rules: Array.from({ length: list.length }, (_, i) => serialize(list[i]).replace(/ xmlns(:\w+)?="[^"]*"/g, '')) };
}
const bold = { font: { bold: true } };

test('cellIs: operator with one or two formulas', async (t) => {
    const { rules: r } = await rules({}, (ws) => {
        ws.addConditionalFormattingRule('A1:A4', { type: 'cellIs', priority: 1, operator: 'between', formulas: [1, 3], style: bold });
        ws.addConditionalFormattingRule('A1:A4', { type: 'cellIs', priority: 2, operator: 'greaterThan', formula: '2', style: bold });
    });
    t.assert.deepStrictEqual(r, [
        '<cfRule type="cellIs" dxfId="0" priority="1" operator="between"><formula>1</formula><formula>3</formula></cfRule>',
        '<cfRule type="cellIs" dxfId="0" priority="2" operator="greaterThan"><formula>2</formula></cfRule>',
    ]);
});

test('text rules: contains, not contains, begins with, ends with (quotes escaped)', async (t) => {
    const { rules: r } = await rules({}, (ws) => {
        ws.addConditionalFormattingRule('B2:B5', { type: 'containsText', priority: 1, text: 'a"b', style: bold });
        ws.addConditionalFormattingRule('B2:B5', { type: 'notContainsText', priority: 2, text: 'x', style: bold });
        ws.addConditionalFormattingRule('B2:B5', { type: 'beginsWith', priority: 3, text: 'xy', style: bold });
        ws.addConditionalFormattingRule('B2:B5', { type: 'endsWith', priority: 4, text: 'x', style: bold });
    });
    t.assert.deepStrictEqual(r, [
        '<cfRule type="containsText" dxfId="0" priority="1" operator="containsText" text="a&quot;b"><formula>NOT(ISERROR(SEARCH("a""b",B2)))</formula></cfRule>',
        '<cfRule type="notContainsText" dxfId="0" priority="2" operator="notContains" text="x"><formula>ISERROR(SEARCH("x",B2))</formula></cfRule>',
        '<cfRule type="beginsWith" dxfId="0" priority="3" operator="beginsWith" text="xy"><formula>LEFT(B2,2)="xy"</formula></cfRule>',
        '<cfRule type="endsWith" dxfId="0" priority="4" operator="endsWith" text="x"><formula>RIGHT(B2,1)="x"</formula></cfRule>',
    ]);
});

test('blanks, errors, top/bottom, average, duplicate and unique', async (t) => {
    const { rules: r } = await rules({}, (ws) => {
        ['containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors', 'duplicateValues', 'uniqueValues']
            .forEach((type, i) => ws.addConditionalFormattingRule('C1:C4', { type, priority: i + 1, style: bold }));
        ws.addConditionalFormattingRule('C1:C4', { type: 'top10', priority: 7, rank: 10, style: bold });
        ws.addConditionalFormattingRule('C1:C4', { type: 'top10', priority: 8, rank: 5, percent: true, bottom: true, style: bold });
        ws.addConditionalFormattingRule('C1:C4', { type: 'aboveAverage', priority: 9, aboveAverage: false, style: bold });
        ws.addConditionalFormattingRule('C1:C4', { type: 'aboveAverage', priority: 10, stdDev: 1, style: bold });
    });
    t.assert.deepStrictEqual(r, [
        '<cfRule type="containsBlanks" dxfId="0" priority="1"><formula>LEN(TRIM(C1))=0</formula></cfRule>',
        '<cfRule type="notContainsBlanks" dxfId="0" priority="2"><formula>LEN(TRIM(C1))&gt;0</formula></cfRule>',
        '<cfRule type="containsErrors" dxfId="0" priority="3"><formula>ISERROR(C1)</formula></cfRule>',
        '<cfRule type="notContainsErrors" dxfId="0" priority="4"><formula>NOT(ISERROR(C1))</formula></cfRule>',
        '<cfRule type="duplicateValues" dxfId="0" priority="5"/>',
        '<cfRule type="uniqueValues" dxfId="0" priority="6"/>',
        '<cfRule type="top10" dxfId="0" priority="7" rank="10"/>',
        '<cfRule type="top10" dxfId="0" priority="8" percent="1" bottom="1" rank="5"/>',
        '<cfRule type="aboveAverage" dxfId="0" priority="9" aboveAverage="0"/>',
        '<cfRule type="aboveAverage" dxfId="0" priority="10" stdDev="1"/>',
    ]);
});

test('colour scales, data bars and icon sets need no style and use Excel default colours', async (t) => {
    const { rules: r, parts } = await rules({}, (ws) => {
        ws.addConditionalFormattingRule('F1:F4', { type: 'colorScale', priority: 1, steps: [{ type: 'min' }, { type: 'max' }] });
        ws.addConditionalFormattingRule('F1:F4', { type: 'colorScale', priority: 2 });
        ws.addConditionalFormattingRule('G1:G4', { type: 'colorScale', priority: 3, steps: [{ type: 'num', value: 0, color: '#FF0000' }, { type: 'percent', value: 100, color: '#00FF00' }] });
        ws.addConditionalFormattingRule('H1:H4', { type: 'dataBar', priority: 4 });
        ws.addConditionalFormattingRule('H1:H4', { type: 'dataBar', priority: 5, color: '#112233', showValue: false });
        ws.addConditionalFormattingRule('I1:I4', { type: 'iconSet', priority: 6 });
        ws.addConditionalFormattingRule('I1:I4', { type: 'iconSet', priority: 7, iconSet: '3Arrows', reverse: true, showValue: false });
        ws.addConditionalFormattingRule('I1:I4', { type: 'iconSet', priority: 8, iconSet: '4Rating', thresholds: [{ type: 'percent', value: 0 }, { type: 'num', value: 10 }, { type: 'num', value: 20 }, { type: 'num', value: 30 }] });
    });
    t.assert.deepStrictEqual(r, [
        '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min" val="0"/><cfvo type="max" val="0"/><color rgb="FFFF7128"/><color rgb="FFFFEF9C"/></colorScale></cfRule>',
        '<cfRule type="colorScale" priority="2"><colorScale><cfvo type="min" val="0"/><cfvo type="percentile" val="50"/><cfvo type="max" val="0"/><color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale></cfRule>',
        '<cfRule type="colorScale" priority="3"><colorScale><cfvo type="num" val="0"/><cfvo type="percent" val="100"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule>',
        '<cfRule type="dataBar" priority="4"><dataBar><cfvo type="min" val="0"/><cfvo type="max" val="0"/><color rgb="FF638EC6"/></dataBar></cfRule>',
        '<cfRule type="dataBar" priority="5"><dataBar showValue="0"><cfvo type="min" val="0"/><cfvo type="max" val="0"/><color rgb="FF112233"/></dataBar></cfRule>',
        '<cfRule type="iconSet" priority="6"><iconSet><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule>',
        '<cfRule type="iconSet" priority="7"><iconSet iconSet="3Arrows" showValue="0" reverse="1"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule>',
        '<cfRule type="iconSet" priority="8"><iconSet iconSet="4Rating"><cfvo type="percent" val="0"/><cfvo type="num" val="10"/><cfvo type="num" val="20"/><cfvo type="num" val="30"/></iconSet></cfRule>',
    ]);
    t.assert.strictEqual(xml(parts, 'xl/styles.xml').getElementsByTagName('dxf').length, 0, 'no dxf written for these types');
});

test('office365: extended data bar options are written in the x14 extension', async (t) => {
    const { rules: r, doc } = await rules({ compatibility: 'office365' }, (ws) => {
        ws.addConditionalFormattingRule('A1:A4', { type: 'dataBar', priority: 1, color: '#63C384', solid: true, negativeColor: '#FF0000', borderColor: '#000000', axisColor: '#0000FF' });
    });
    const id = /<x14:id>(\{[0-9A-F-]{36}\})<\/x14:id>/.exec(r[0])[1];
    t.assert.strictEqual(r[0], '<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min" val="0"/><cfvo type="max" val="0"/><color rgb="FF63C384"/></dataBar>' +
        `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>${id}</x14:id></ext></extLst></cfRule>`);
    const ext = serialize(doc.documentElement.lastChild).replace(/ xmlns(:\w+)?="[^"]*"/g, '');
    t.assert.strictEqual(ext, '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting>' +
        `<x14:cfRule type="dataBar" id="${id}"><x14:dataBar minLength="0" maxLength="100" border="1" gradient="0" negativeBarBorderColorSameAsPositive="0">` +
        '<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:borderColor rgb="FF000000"/><x14:negativeFillColor rgb="FFFF0000"/>' +
        '<x14:negativeBorderColor rgb="FFFF0000"/><x14:axisColor rgb="FF0000FF"/></x14:dataBar></x14:cfRule><xm:sqref>A1:A4</xm:sqref>' +
        '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>');
});

test('legacy: extended data bar options are a compatibility error; invalid rules are rejected', (t) => {
    const ws = new xl.Workbook().addWorksheet('S');
    t.assert.throws(() => ws.addConditionalFormattingRule('A1:A4', { type: 'dataBar', priority: 1, negativeColor: '#FF0000' }),
        (e) => e instanceof xl.WorkbookError && e.code === 'E4N_COMPATIBILITY');
    const bad = [
        { type: 'cellIs', priority: 1, operator: 'greaterThan' },
        { type: 'cellIs', priority: 1, operator: 'bigger', formula: '1' },
        { type: 'containsText', priority: 1 },
        { type: 'top10', priority: 1, rank: 0 },
        { type: 'colorScale', priority: 1, steps: [{ type: 'min' }] },
        { type: 'colorScale', priority: 1, steps: [{ type: 'average' }, { type: 'max' }] },
        { type: 'iconSet', priority: 1, iconSet: '3Unicorns' },
        { type: 'iconSet', priority: 1, iconSet: '4Rating', thresholds: [{ type: 'percent', value: 0 }] },
        { type: 'timeTravel', priority: 1 },
    ];
    for (const rule of bad) {
        t.assert.throws(() => ws.addConditionalFormattingRule('A1:A4', rule), TypeError, JSON.stringify(rule));
    }
});
