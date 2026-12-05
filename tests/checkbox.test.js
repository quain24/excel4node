const test = require('node:test');
const xl = require('../source/index');
const { readParts, xml } = require('./helpers/xlsx.js');

// B5: checkboxes in cells (Office 365). A TRUE/FALSE cell whose style carries the checkbox feature.
// Older Excel shows TRUE/FALSE.

const FPB = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><bag type="Checkbox"/>' +
    '<bag type="XFControls"><bagId k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag>' +
    '<bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag></FeaturePropertyBags>';

const cellOf = (doc, ref) => {
    const cs = doc.getElementsByTagName('c');
    for (let i = 0; i < cs.length; i++) {
        if (cs[i].getAttribute('r') === ref) {
            return cs[i];
        }
    }
    return null;
};

test('office365: checkbox cells are booleans with the checkbox style feature', async (t) => {
    const wb = new xl.Workbook({ compatibility: 'office365' });
    const ws = wb.addWorksheet('s');
    ws.cell(1, 1).checkbox(true);
    ws.cell(2, 1).checkbox(false).style({ font: { bold: true } });
    ws.cell(3, 1).bool(true);
    const parts = await readParts(await wb.writeToBuffer());
    const sheet = xml(parts, 'xl/worksheets/sheet1.xml');
    const xfs = xml(parts, 'xl/styles.xml').getElementsByTagName('cellXfs')[0].getElementsByTagName('xf');
    const describe = (ref) => {
        const c = cellOf(sheet, ref);
        const xf = xfs[Number(c.getAttribute('s'))];
        const ext = xf.getElementsByTagName('ext')[0];
        return {
            t: c.getAttribute('t'),
            v: c.getElementsByTagName('v')[0].textContent,
            checkbox: ext ? `${ext.getAttribute('uri')} ${xf.getElementsByTagName('xfpb:xfComplement')[0].getAttribute('i')}` : null,
            bold: xml(parts, 'xl/styles.xml').getElementsByTagName('fonts')[0].getElementsByTagName('font')[Number(xf.getAttribute('fontId'))].getElementsByTagName('b').length === 1,
        };
    };
    t.assert.deepStrictEqual(describe('A1'), { t: 'b', v: '1', checkbox: '{C7286773-470A-42A8-94C5-96B5CB345126} 0', bold: false });
    t.assert.deepStrictEqual(describe('A2'), { t: 'b', v: '0', checkbox: '{C7286773-470A-42A8-94C5-96B5CB345126} 0', bold: true });
    t.assert.deepStrictEqual(describe('A3'), { t: 'b', v: '1', checkbox: null, bold: false });

    t.assert.strictEqual(parts['xl/featurePropertyBag/featurePropertyBag.xml'].toString(), FPB);
    const overrides = xml(parts, '[Content_Types].xml').getElementsByTagName('Override');
    t.assert.ok(Array.from({ length: overrides.length }, (_, i) => overrides[i]).some((o) =>
        o.getAttribute('PartName') === '/xl/featurePropertyBag/featurePropertyBag.xml' && o.getAttribute('ContentType') === 'application/vnd.ms-excel.featurepropertybag+xml'));
    const rels = xml(parts, 'xl/_rels/workbook.xml.rels').getElementsByTagName('Relationship');
    t.assert.ok(Array.from({ length: rels.length }, (_, i) => rels[i]).some((r) =>
        r.getAttribute('Target') === 'featurePropertyBag/featurePropertyBag.xml' && r.getAttribute('Type') === 'http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag'));
});

test('checkbox: legacy workbooks get a compatibility error; values must be true or false', async (t) => {
    const legacy = new xl.Workbook().addWorksheet('s');
    t.assert.throws(() => legacy.cell(1, 1).checkbox(true), (e) => e instanceof xl.WorkbookError && e.code === 'E4N_COMPATIBILITY');
    const ws = new xl.Workbook({ compatibility: 'office365' }).addWorksheet('s');
    t.assert.throws(() => ws.cell(1, 1).checkbox('yes'), TypeError);
    const wb = new xl.Workbook({ compatibility: 'office365' });
    wb.addWorksheet('s').cell(1, 1).bool(true);
    t.assert.strictEqual((await readParts(await wb.writeToBuffer()))['xl/featurePropertyBag/featurePropertyBag.xml'], undefined, 'no part without checkboxes');
});
