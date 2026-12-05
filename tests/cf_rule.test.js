var deepmerge = require('deepmerge');
const test = require('node:test');

var CfRule = require('../source/lib/worksheet/cf/cf_rule');

test('CfRule init', function (t) {
    t.plan(4);

    var baseConfig = {
        type: 'expression',
        formula: 'NOT(ISERROR(SEARCH("??", A1)))',
        priority: 1,
        dxfId: 0
    };

    t.assert.ok(new CfRule(baseConfig), 'init with valid and support type');

    try {
        new CfRule(deepmerge(baseConfig, {
            type: 'bogusType'
        }));
    } catch (err) {
        t.assert.ok(
            err instanceof TypeError,
            'init of CfRule with invalid type should throw an error'
        );
    }

    try {
        new CfRule(deepmerge(baseConfig, {
            type: 'timePeriod' // still unsupported (dataBar is supported since B4)
        }));
    } catch (err) {
        t.assert.ok(
            err instanceof TypeError,
            'init of CfRule with an unsupported type should throw an error'
        );
    }

    try {
        new CfRule(deepmerge(baseConfig, {
            formula: null
        }));
    } catch (err) {
        t.assert.ok(
            err instanceof TypeError,
            'init of CfRule with missing properties should throw an error'
        );
    }

});
test('Conditional formatting accepts a Style, a plain style object or no style, and keeps the caller options', async (t) => {
    const xl = require('../source/index');
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('cf');
    ws.cell(1, 1).number(1);
    const plain = { type: 'expression', priority: 1, formula: 'A1>0', style: { font: { bold: true, color: '#00FF00' } } };
    ws.addConditionalFormattingRule('A1:A5', plain);
    t.assert.ok(plain.style, 'caller options still contain style');
    ws.addConditionalFormattingRule('B1:B5', { type: 'expression', priority: 2, formula: 'B1>0' });
    ws.addConditionalFormattingRule('C1:C5', { type: 'expression', priority: 3, formula: 'C1>0', style: wb.createStyle({ font: { italics: true } }) });

    const parts = await readParts(await wb.writeToBuffer());
    const rules = xml(parts, 'xl/worksheets/sheet1.xml').getElementsByTagName('cfRule');
    const dxfs = xml(parts, 'xl/styles.xml').getElementsByTagName('dxf');
    t.assert.strictEqual(rules.length, 3);
    const dxfFor = (i) => dxfs[Number(rules[i].getAttribute('dxfId'))];
    t.assert.strictEqual(dxfFor(0).getElementsByTagName('b').length, 1, 'plain object style -> bold dxf');
    t.assert.strictEqual(dxfFor(0).getElementsByTagName('color')[0].getAttribute('rgb'), 'FF00FF00');
    t.assert.ok(dxfFor(1), 'rule without style references an existing dxf');
    t.assert.strictEqual(dxfFor(1).getElementsByTagName('b').length, 0);
    t.assert.strictEqual(dxfFor(2).getElementsByTagName('i').length, 1, 'Style instance -> italic dxf');
});

test('CfRule required properties: undefined or null is missing, 0 is a valid dxfId, all missing are listed', (t) => {
    t.assert.ok(new CfRule({ type: 'expression', formula: 'A1>0', priority: 1, dxfId: 0 }));
    t.assert.throws(() => new CfRule({ type: 'expression', formula: 'A1>0', priority: 1 }), /missing required properties: dxfId$/);
    t.assert.throws(() => new CfRule({ type: 'expression', dxfId: 0 }), /missing required properties: priority, formula$/);
});
