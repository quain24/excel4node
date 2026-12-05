const test = require('node:test');
const fs = require('fs');
const path = require('path');
const xl = require('../source/index');
const Worksheet = require('../source/lib/worksheet/worksheet.js');
const Row = require('../source/lib/row/row.js');
const Column = require('../source/lib/column/column.js');

// Compatibility: 'legacy' = Excel 2007 file format (works in older Excel), 'office365' = Office 365 features enabled.

test('compatibility option: legacy by default, office365 on request, nothing else', (t) => {
    t.assert.strictEqual(new xl.Workbook().compatibility, 'legacy');
    t.assert.strictEqual(new xl.Workbook({ compatibility: 'legacy' }).compatibility, 'legacy');
    t.assert.strictEqual(new xl.Workbook({ compatibility: 'office365' }).compatibility, 'office365');
    for (const bad of ['excel2016', 'Office365', '', 365]) {
        t.assert.throws(() => new xl.Workbook({ compatibility: bad }), TypeError, String(bad));
    }
    t.assert.deepStrictEqual([...xl.compatibility.modes], ['legacy', 'office365']);
});

test('registry: every entry says whether it works in legacy and office365', (t) => {
    const features = xl.compatibility.features;
    t.assert.ok(Object.keys(features).length > 0);
    for (const [id, f] of Object.entries(features)) {
        t.assert.strictEqual(typeof f.api, 'string', id);
        t.assert.strictEqual(typeof f.legacy, 'boolean', id);
        t.assert.strictEqual(f.office365, true, `${id}: everything works in office365`);
        t.assert.strictEqual(xl.compatibility.supports(id, 'legacy'), f.legacy);
        t.assert.strictEqual(xl.compatibility.supports(id, 'office365'), true);
    }
    t.assert.throws(() => xl.compatibility.supports('No.such', 'legacy'), TypeError);
    t.assert.throws(() => xl.compatibility.supports('Cell.string', 'excel2010'), TypeError);
    features['Cell.string'].legacy = false; // ignored: the registry is frozen
    t.assert.strictEqual(features['Cell.string'].legacy, true, 'registry is read-only');
    t.assert.ok(Object.isFrozen(features) && Object.isFrozen(features['Cell.string']));
});

test('registry: every public function is described', (t) => {
    const internal = new Set(['constructor', 'getStringIndex', '_generateXML', 'generateXML', 'generateRelsXML',
        'generateCommentsXML', 'generateCommentsVmlXML', 'generateThreadedCommentsXML', 'autoFilterRange']);
    const wb = new xl.Workbook();
    const block = wb.addWorksheet('s').cell(1, 1);
    const owners = {
        Workbook: xl.Workbook.prototype,
        Worksheet: Worksheet.prototype,
        Cell: Object.getPrototypeOf(block),
        Row: Row.prototype,
        Column: Column.prototype,
    };
    const missing = [];
    for (const [owner, proto] of Object.entries(owners)) {
        for (const name of Object.getOwnPropertyNames(proto)) {
            const d = Object.getOwnPropertyDescriptor(proto, name);
            if (typeof d.value === 'function' && !internal.has(name) && !xl.compatibility.features[`${owner}.${name}`]) {
                missing.push(`${owner}.${name}`);
            }
        }
    }
    for (const helper of ['getExcelRowCol', 'getExcelAlpha', 'getExcelTS', 'getExcelCellRef']) {
        if (!xl.compatibility.features[`xl.${helper}`]) {
            missing.push(`xl.${helper}`);
        }
    }
    t.assert.deepStrictEqual(missing, []);
});

test('README compatibility table matches the registry (npm run docs:compatibility updates it)', (t) => {
    const readme = fs.readFileSync(path.resolve(__dirname, '../README.md'), 'utf8');
    const start = readme.indexOf('<!-- compatibility:start -->');
    const end = readme.indexOf('<!-- compatibility:end -->');
    t.assert.ok(start >= 0 && end > start, 'README has the compatibility markers');
    const section = readme.slice(start + '<!-- compatibility:start -->'.length, end).trim();
    t.assert.strictEqual(section, xl.compatibility.markdownTable().trim());
});
