const test = require('node:test');
const crypto = require('crypto');
const xl = require('../source/index');
const { readParts, xml } = require('./helpers/xlsx.js');

// B8: password hashing for sheet and workbook protection.
// 'legacy' = 16-bit Excel hash (password attribute). 'SHA-512' = algorithmName/hashValue/saltValue/spinCount:
// H0 = SHA-512(salt + password as UTF-16LE), then spinCount times H = SHA-512(H + iteration as 32-bit little endian).

function sha512Hash(password, saltB64, spinCount) {
    let h = crypto.createHash('sha512').update(Buffer.concat([Buffer.from(saltB64, 'base64'), Buffer.from(password, 'utf16le')])).digest();
    for (let i = 0; i < spinCount; i++) {
        const n = Buffer.alloc(4);
        n.writeUInt32LE(i);
        h = crypto.createHash('sha512').update(Buffer.concat([h, n])).digest();
    }
    return h.toString('base64');
}

const attrs = (el, names) => Object.fromEntries(names.map((n) => [n, el.getAttribute(n)]));

async function sheetProtection(wbOpts, protection) {
    const wb = new xl.Workbook(wbOpts);
    wb.addWorksheet('p', { sheetProtection: protection }).cell(1, 1).string('x');
    return xml(await readParts(await wb.writeToBuffer()), 'xl/worksheets/sheet1.xml').getElementsByTagName('sheetProtection')[0];
}

test('sheet protection: legacy hash by default in legacy workbooks', async (t) => {
    const p = await sheetProtection({}, { sheet: true, password: 'myPassword' });
    t.assert.deepStrictEqual(attrs(p, ['password', 'algorithmName']), { password: 'F9CD', algorithmName: null });
});

test('sheet protection: SHA-512 by default in Office 365 workbooks', async (t) => {
    const p = await sheetProtection({ compatibility: 'office365' }, { sheet: true, password: 'secret' });
    t.assert.strictEqual(p.getAttribute('password'), null);
    t.assert.strictEqual(p.getAttribute('algorithmName'), 'SHA-512');
    t.assert.strictEqual(p.getAttribute('spinCount'), '100000');
    const salt = p.getAttribute('saltValue');
    t.assert.strictEqual(Buffer.from(salt, 'base64').length, 16);
    t.assert.strictEqual(p.getAttribute('hashValue'), sha512Hash('secret', salt, 100000));
    t.assert.strictEqual(p.getAttribute('sheet'), '1');
});

test('sheet protection: hashAlgorithm chooses explicitly; salts are random; invalid values rejected', async (t) => {
    const legacyWithSha = await sheetProtection({}, { sheet: true, password: 'secret', hashAlgorithm: 'SHA-512' });
    t.assert.strictEqual(legacyWithSha.getAttribute('algorithmName'), 'SHA-512');
    t.assert.strictEqual(legacyWithSha.getAttribute('hashAlgorithm'), null, 'option is not written as an attribute');
    const o365WithLegacy = await sheetProtection({ compatibility: 'office365' }, { sheet: true, password: 'myPassword', hashAlgorithm: 'legacy' });
    t.assert.deepStrictEqual(attrs(o365WithLegacy, ['password', 'algorithmName']), { password: 'F9CD', algorithmName: null });
    const again = await sheetProtection({}, { sheet: true, password: 'secret', hashAlgorithm: 'SHA-512' });
    t.assert.notStrictEqual(again.getAttribute('saltValue'), legacyWithSha.getAttribute('saltValue'));
    t.assert.throws(() => new xl.Workbook().addWorksheet('x', { sheetProtection: { password: 'a', hashAlgorithm: 'MD5' } }), TypeError);
});

test('workbook protection: lock structure/windows with legacy or SHA-512 password, before bookViews (§18.2.29)', async (t) => {
    const read = async (opts) => {
        const wb = new xl.Workbook(opts);
        wb.addWorksheet('s');
        const doc = xml(await readParts(await wb.writeToBuffer()), 'xl/workbook.xml');
        const names = [];
        for (let n = doc.documentElement.firstChild; n; n = n.nextSibling) {
            if (n.nodeType === 1) {
                names.push(n.nodeName);
            }
        }
        return { el: doc.getElementsByTagName('workbookProtection')[0], names };
    };
    const legacy = await read({ workbookProtection: { lockStructure: true, password: 'myPassword' } });
    t.assert.deepStrictEqual(attrs(legacy.el, ['lockStructure', 'lockWindows', 'workbookPassword', 'workbookAlgorithmName']),
        { lockStructure: '1', lockWindows: null, workbookPassword: 'F9CD', workbookAlgorithmName: null });
    t.assert.ok(legacy.names.indexOf('workbookProtection') === legacy.names.indexOf('bookViews') - 1, legacy.names.join(','));

    const o365 = await read({ compatibility: 'office365', workbookProtection: { lockStructure: true, lockWindows: true, password: 'secret' } });
    const salt = o365.el.getAttribute('workbookSaltValue');
    t.assert.deepStrictEqual(attrs(o365.el, ['lockStructure', 'lockWindows', 'workbookAlgorithmName', 'workbookSpinCount', 'workbookPassword']),
        { lockStructure: '1', lockWindows: '1', workbookAlgorithmName: 'SHA-512', workbookSpinCount: '100000', workbookPassword: null });
    t.assert.strictEqual(o365.el.getAttribute('workbookHashValue'), sha512Hash('secret', salt, 100000));

    const noPassword = await read({ workbookProtection: { lockStructure: true } });
    t.assert.deepStrictEqual(attrs(noPassword.el, ['lockStructure', 'workbookPassword', 'workbookHashValue']), { lockStructure: '1', workbookPassword: null, workbookHashValue: null });
    t.assert.strictEqual((await read({})).el, undefined, 'no element without the option');
    t.assert.throws(() => new xl.Workbook({ workbookProtection: { lockEverything: true } }), TypeError);
    t.assert.throws(() => new xl.Workbook({ workbookProtection: { password: 'a', hashAlgorithm: 'sha1' } }), TypeError);
});
