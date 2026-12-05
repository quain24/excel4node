const test = require('node:test');
const xl = require('../source/index');
const Picture = require('../source/lib/drawing/picture.js');
const path = require('path');
const fs = require('fs');

test('Test adding images', (t) => {
    var wb = new xl.Workbook();
    var ws = wb.addWorksheet('test 1');

    ws.addImage({
        path: path.resolve(__dirname, '../sampleFiles/thumbs-up.jpg'),
        type: 'picture',
        position: {
            type: 'absoluteAnchor',
            x: '1in',
            y: '2in'
        }
    });

    ws.addImage({
        path: path.resolve(__dirname, '../sampleFiles/logo.png'),
        type: 'picture',
        position: {
            type: 'oneCellAnchor',
            from: {
                col: 1,
                colOff: '0.5in',
                row: 1,
                rowOff: 0 
            }
        }
    });
     
    ws.addImage({
        image: fs.readFileSync(path.resolve(__dirname, '../sampleFiles/logo.png')),
        type: 'picture',
        fileName: 'logo.png',
        position: {
            type: 'twoCellAnchor',
            from: {
                col: 1,
                colOff: 0,
                row: 10,
                rowOff: 0
            },
            to: {
                col: 4,
                colOff: 0,
                row: 13,
                rowOff: 0
            }
        }
    });

    let pics = ws.drawingCollection.drawings;
    t.assert.ok(pics[0] instanceof Picture && pics[1] instanceof Picture && pics[2] instanceof Picture, '3 new picture successfully created');
    
    try {
        ws.addImage({
            path: path.resolve(__dirname, '../sampleFiles/logo.png'),
            type: 'picture',
            position: {
                type: 'twoCellAnchor',
                from: {
                    col: 1,
                    colOff: 0,
                    row: 10,
                    rowOff: 0
                }
            }
        });
        t.assert.ok(!(pics[3] instanceof Picture), 'Adding twoCellAnchor picture without specifying to position should throw error');
    } catch (e) {
        t.assert.ok(
            e instanceof TypeError,
            'Adding twoCellAnchor picture without specifying to position should throw error'
        );
    }

});
test('Image parts: media files, content types, sizes in EMU and unique names', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('img');
    const logo = path.resolve(__dirname, '../sampleFiles/logo.png'); // 577 x 67 px
    const thumbs = path.resolve(__dirname, '../sampleFiles/thumbs-up.jpg'); // 479 x 319 px
    const at = (row) => ({ type: 'oneCellAnchor', from: { col: 1, colOff: 0, row, rowOff: 0 } });
    ws.addImage({ path: logo, type: 'picture', position: at(1) });
    ws.addImage({ path: thumbs, type: 'picture', position: at(5) });
    ws.addImage({ image: fs.readFileSync(thumbs), type: 'picture', position: at(10) });
    ws.addImage({ image: fs.readFileSync(logo), type: 'picture', position: at(20) });
    ws.addImage({ image: fs.readFileSync(logo), name: 'My Logo', type: 'picture', position: at(30) });

    const parts = await readParts(await wb.writeToBuffer());
    t.assert.deepStrictEqual(Object.keys(parts).filter((p) => p.startsWith('xl/media/')).sort(),
        ['xl/media/image1.png', 'xl/media/image2.jpg', 'xl/media/image3.jpg', 'xl/media/image4.png', 'xl/media/image5.png']);
    t.assert.ok(parts['xl/media/image2.jpg'].equals(fs.readFileSync(thumbs)), 'media bytes are the original file');

    const defaults = xml(parts, '[Content_Types].xml').getElementsByTagName('Default');
    const byExt = {};
    for (let i = 0; i < defaults.length; i++) {
        byExt[defaults[i].getAttribute('Extension')] = defaults[i].getAttribute('ContentType');
    }
    t.assert.strictEqual(byExt.png, 'image/png');
    t.assert.strictEqual(byExt.jpg, 'image/jpeg');

    // 96 px per inch, 914400 EMU per inch -> 9525 EMU per px
    const drawing = xml(parts, 'xl/drawings/drawing1.xml');
    const ext = drawing.getElementsByTagName('xdr:ext');
    const sizes = [];
    for (let i = 0; i < ext.length; i++) {
        sizes.push([Number(ext[i].getAttribute('cx')), Number(ext[i].getAttribute('cy'))]);
    }
    t.assert.deepStrictEqual(sizes, [[577 * 9525, 67 * 9525], [479 * 9525, 319 * 9525], [479 * 9525, 319 * 9525], [577 * 9525, 67 * 9525], [577 * 9525, 67 * 9525]]);

    const cNvPr = drawing.getElementsByTagName('xdr:cNvPr');
    const names = [];
    for (let i = 0; i < cNvPr.length; i++) {
        names.push(cNvPr[i].getAttribute('name'));
    }
    t.assert.strictEqual(names[0], 'logo.png');
    t.assert.strictEqual(names[1], 'thumbs-up.jpg');
    t.assert.strictEqual(names[4], 'My Logo');
    t.assert.notStrictEqual(names[2], names[3], 'unnamed buffer images get distinct names');
    t.assert.match(names[2], /^image-\d+$/);
    t.assert.match(names[3], /^image-\d+$/);
});

test('Image content types match the mime types of every image format that can be sized', (t) => {
    // Reference values recorded from mime@3 (the dependency this mapping replaces)
    const Picture = require('../source/lib/drawing/picture.js');
    const expected = {
        png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', jpe: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp',
        tif: 'image/tiff', tiff: 'image/tiff', svg: 'image/svg+xml', webp: 'image/webp', ico: 'image/vnd.microsoft.icon',
        heic: 'image/heic', heif: 'image/heif', jp2: 'image/jp2', jpf: 'image/jpx', jpx: 'image/jpx', jpm: 'image/jpm',
        dds: 'image/vnd.ms-dds', ktx: 'image/ktx', pnm: 'image/x-portable-anymap', psd: 'image/vnd.adobe.photoshop', tga: 'image/x-tga',
        JPG: 'image/jpeg', PNG: 'image/png',
    };
    for (const ext of Object.keys(expected)) {
        t.assert.strictEqual(Picture.contentTypeFor(ext), expected[ext], ext);
    }
    for (const ext of ['cur', 'icns', 'j2c', 'jxl', 'txt']) {
        t.assert.throws(() => Picture.contentTypeFor(ext), TypeError, `${ext} has no image content type`);
    }
});

test('Adding an image from a path emits no deprecation warning and rejects unreadable paths', (t) => {
    // A fresh process: Node prints each deprecation warning only once per process.
    const { spawnSync } = require('child_process');
    const script = `
        const xl = require(${JSON.stringify(path.resolve(__dirname, '../source/index.js'))});
        const ws = new xl.Workbook().addWorksheet('w');
        ws.addImage({ path: ${JSON.stringify(path.resolve(__dirname, '../sampleFiles/logo.png'))}, type: 'picture', position: { type: 'absoluteAnchor', x: 0, y: 0 } });
        try {
            ws.addImage({ path: 'no-such.png', type: 'picture', position: { type: 'absoluteAnchor', x: 0, y: 0 } });
        } catch (e) {
            console.log(e.code);
        }`;
    const run = spawnSync(process.execPath, ['-e', script], { encoding: 'utf8' });
    t.assert.strictEqual(run.status, 0, run.stderr);
    t.assert.strictEqual(run.stdout.trim(), 'ENOENT');
    t.assert.strictEqual(run.stderr, '', 'no warnings');
});

test('Image anchors: 1-based columns/rows become 0-based markers, offsets in EMU (§20.5.2)', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('a');
    const logo = path.resolve(__dirname, '../sampleFiles/logo.png');
    ws.addImage({ path: logo, type: 'picture', position: { type: 'absoluteAnchor', x: '1in', y: '2.5cm' } });
    ws.addImage({ path: logo, type: 'picture', position: { type: 'twoCellAnchor', from: { col: 2, colOff: '10mm', row: 3, rowOff: 0 }, to: { col: 5, colOff: 0, row: 8, rowOff: '1in' } } });
    const d = xml(await readParts(await wb.writeToBuffer()), 'xl/drawings/drawing1.xml');
    const pos = d.getElementsByTagName('xdr:pos')[0];
    t.assert.deepStrictEqual([pos.getAttribute('x'), pos.getAttribute('y')], ['914400', '900000']);
    const marker = (tag) => {
        const m = d.getElementsByTagName(tag)[0];
        return ['xdr:col', 'xdr:colOff', 'xdr:row', 'xdr:rowOff'].map((n) => m.getElementsByTagName(n)[0].textContent);
    };
    t.assert.deepStrictEqual(marker('xdr:from'), ['1', '360000', '2', '0']);
    t.assert.deepStrictEqual(marker('xdr:to'), ['4', '0', '7', '914400']);
    t.assert.throws(() => ws.addImage({ path: logo, type: 'picture', position: { type: 'absoluteAnchor', x: '1 parsec', y: 0 } }), TypeError);
});

test('Image offsets: a number with mm, cm or in; nothing else (README: colOff \'.5mm\')', (t) => {
    const EMU = require('../source/lib/classes/emu.js');
    const cases = { '.5mm': 18000, '0.5mm': 18000, '1.5in': 1371600, '2cm': 720000, '10mm': 360000 };
    for (const v of Object.keys(cases)) {
        t.assert.strictEqual(new EMU(v).value, cases[v], v);
    }
    t.assert.strictEqual(new EMU(12700).value, 12700, 'numbers are EMUs');
    for (const bad of ['1x5in', 'abc2cm', '5cmxyz', '5pt', 'in', '1.in']) {
        t.assert.throws(() => new EMU(bad), TypeError, bad);
    }
});
