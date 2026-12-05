const test = require('node:test');
const fs = require('fs');
const path = require('path');
const xl = require('../source/index');
const { readParts, xml } = require('./helpers/xlsx.js');

// B6: images placed in cells (Office 365 rich values). Older Excel shows #VALUE!.

const LOGO = path.resolve(__dirname, '../sampleFiles/logo.png');
const THUMBS = path.resolve(__dirname, '../sampleFiles/thumbs-up.jpg');
const list = (doc, tag) => Array.from({ length: doc.getElementsByTagName(tag).length }, (_, i) => doc.getElementsByTagName(tag)[i]);
const cellOf = (doc, ref) => list(doc, 'c').find((c) => c.getAttribute('r') === ref);

test('office365: images in cells are rich values; identical images are stored once', async (t) => {
    const wb = new xl.Workbook({ compatibility: 'office365' });
    const ws = wb.addWorksheet('S');
    t.assert.ok(ws.cell(1, 1).image({ path: LOGO }));
    ws.cell(2, 1).image({ path: LOGO });
    ws.cell(3, 1).image({ path: LOGO, altText: 'Company logo' });
    ws.cell(4, 1).image({ image: fs.readFileSync(THUMBS) });
    const parts = await readParts(await wb.writeToBuffer());
    const sheet = xml(parts, 'xl/worksheets/sheet1.xml');
    const cells = ['A1', 'A2', 'A3', 'A4'].map((r) => {
        const c = cellOf(sheet, r);
        return [c.getAttribute('t'), c.getAttribute('vm'), c.getElementsByTagName('v')[0].textContent];
    });
    t.assert.deepStrictEqual(cells, [['e', '1', '#VALUE!'], ['e', '1', '#VALUE!'], ['e', '2', '#VALUE!'], ['e', '3', '#VALUE!']]);

    const rv = list(xml(parts, 'xl/richData/rdrichvalue.xml'), 'rv').map((r) => [r.getAttribute('s'), ...list(r, 'v').map((v) => v.textContent)]);
    t.assert.deepStrictEqual(rv, [['0', '0', '5'], ['1', '0', '5', 'Company logo'], ['0', '1', '5']]);
    const structures = list(xml(parts, 'xl/richData/rdrichvaluestructure.xml'), 's').map((s) => [s.getAttribute('t'), ...list(s, 'k').map((k) => `${k.getAttribute('n')}:${k.getAttribute('t')}`)]);
    t.assert.deepStrictEqual(structures, [['_localImage', '_rvRel:LocalImageIdentifier:i', 'CalcOrigin:i'], ['_localImage', '_rvRel:LocalImageIdentifier:i', 'CalcOrigin:i', 'Text:s']]);

    const relIds = list(xml(parts, 'xl/richData/richValueRel.xml'), 'rel').map((r) => r.getAttribute('r:id'));
    const rels = list(xml(parts, 'xl/richData/_rels/richValueRel.xml.rels'), 'Relationship');
    const targets = relIds.map((id) => rels.find((r) => r.getAttribute('Id') === id).getAttribute('Target'));
    t.assert.strictEqual(targets.length, 2);
    t.assert.ok(parts['xl/media/' + path.basename(targets[0])].equals(fs.readFileSync(LOGO)));
    t.assert.ok(parts['xl/media/' + path.basename(targets[1])].equals(fs.readFileSync(THUMBS)));
    t.assert.match(targets[1], /\.jpg$/);

    const meta = xml(parts, 'xl/metadata.xml');
    t.assert.deepStrictEqual(list(meta, 'metadataType').map((m) => m.getAttribute('name')), ['XLRICHVALUE']);
    t.assert.deepStrictEqual(list(meta, 'xlrd:rvb').map((r) => r.getAttribute('i')), ['0', '1', '2']);
    t.assert.deepStrictEqual(list(meta.getElementsByTagName('valueMetadata')[0], 'rc').map((r) => `${r.getAttribute('t')}:${r.getAttribute('v')}`), ['1:0', '1:1', '1:2']);

    const ct = list(xml(parts, '[Content_Types].xml'), 'Override').map((o) => o.getAttribute('PartName'));
    ['/xl/metadata.xml', '/xl/richData/rdRichValueTypes.xml', '/xl/richData/rdrichvalue.xml', '/xl/richData/rdrichvaluestructure.xml', '/xl/richData/richValueRel.xml']
        .forEach((p) => t.assert.ok(ct.includes(p), p));
    const defaults = list(xml(parts, '[Content_Types].xml'), 'Default').map((d) => d.getAttribute('Extension'));
    t.assert.ok(defaults.includes('png') && defaults.includes('jpg'));
    const wbRels = list(xml(parts, 'xl/_rels/workbook.xml.rels'), 'Relationship').map((r) => r.getAttribute('Type').split('/').pop());
    ['sheetMetadata', 'richValueRel', 'rdRichValue', 'rdRichValueStructure', 'rdRichValueTypes'].forEach((ty) => t.assert.ok(wbRels.includes(ty), ty));
});

test('office365: spill formulas and images in cells share metadata.xml with separate types', async (t) => {
    const wb = new xl.Workbook({ compatibility: 'office365' });
    const ws = wb.addWorksheet('S');
    ws.cell(1, 1).formula('SORT(B1:B3)');
    ws.cell(2, 1).image({ path: LOGO });
    const parts = await readParts(await wb.writeToBuffer());
    const meta = xml(parts, 'xl/metadata.xml');
    const typeNames = list(meta, 'metadataType').map((m) => m.getAttribute('name'));
    t.assert.deepStrictEqual(typeNames.slice().sort(), ['XLDAPR', 'XLRICHVALUE']);
    const cellT = Number(list(meta.getElementsByTagName('cellMetadata')[0], 'rc')[0].getAttribute('t'));
    const valueT = Number(list(meta.getElementsByTagName('valueMetadata')[0], 'rc')[0].getAttribute('t'));
    t.assert.deepStrictEqual([typeNames[cellT - 1], typeNames[valueT - 1]], ['XLDAPR', 'XLRICHVALUE']);
    const sheet = xml(parts, 'xl/worksheets/sheet1.xml');
    t.assert.deepStrictEqual([cellOf(sheet, 'A1').getAttribute('cm'), cellOf(sheet, 'A2').getAttribute('vm')], ['1', '1']);
});

test('images in cells: legacy error and invalid input', (t) => {
    t.assert.throws(() => new xl.Workbook().addWorksheet('S').cell(1, 1).image({ path: LOGO }),
        (e) => e instanceof xl.WorkbookError && e.code === 'E4N_COMPATIBILITY');
    const ws = new xl.Workbook({ compatibility: 'office365' }).addWorksheet('S');
    t.assert.throws(() => ws.cell(1, 1).image({}), TypeError);
    t.assert.throws(() => ws.cell(1, 1).image({ path: path.resolve(__dirname, 'no-such.png') }), /ENOENT/);
    t.assert.throws(() => ws.cell(1, 1).image({ image: Buffer.from('not an image') }), TypeError);
    t.assert.throws(() => ws.cell(1, 1).image({ path: LOGO, altText: 5 }), TypeError);
});
