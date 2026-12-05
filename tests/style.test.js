const test = require('node:test');
let xl = require('../source/index.js');
let Style = require('../source/lib/style');
let xmlbuilder = require('xmlbuilder');

test('Create New Style', (t) => {
    t.plan(1);
    let wb = new xl.Workbook();
    let style = wb.createStyle();

    t.assert.ok(style instanceof Style, 'Correctly generated Style object');
});

test('Set Style Properties', (t) => {

    let wb = new xl.Workbook();
    let style = wb.createStyle({
        alignment: { 
            horizontal: 'center',
            indent: 1, // Number of spaces to indent = indent value * 3
            justifyLastLine: true,
            readingOrder: 'leftToRight', 
            relativeIndent: 1, // number of additional spaces to indent
            shrinkToFit: false,
            textRotation: 0, // number of degrees to rotate text counter-clockwise
            vertical: 'bottom',
            wrapText: true
        },
        font: {
            bold: true,
            color: 'Black',
            condense: false,
            extend: false,
            family: 'Roman',
            italics: true,
            name: 'Courier',
            outline: true,
            scheme: 'major', // §18.18.33 ST_FontScheme (Font scheme Styles)
            shadow: true,
            strike: true,
            size: 14,
            underline: true,
            vertAlign: 'subscript' // §22.9.2.17 ST_VerticalAlignRun (Vertical Positioning Location)
        },
        border: { // §18.8.4 border (Border)
            left: {
                style: 'thin',
                color: '#444444'
            },
            right: {
                style: 'thin',
                color: '#444444'
            },
            top: {
                style: 'thin',
                color: '#444444'
            },
            bottom: {
                style: 'thin',
                color: '#444444'
            },
            diagonal: {
                style: 'thin',
                color: '#444444'
            },
            diagonalDown: true,
            outline: true
        },
        fill: { // §18.8.20 fill (Fill)
            type: 'pattern',
            patternType: 'solid',
            fgColor: 'Yellow'
        },
        numberFormat: '0.00##%' // §18.8.30 numFmt (Number Format)
    });

    t.assert.ok(style instanceof Style, 'Style object successfully created');

    let styleObj = style.toObject();
    t.assert.ok(styleObj.alignment.horizontal === 'center', 'alignment.horizontal correctly set');
    t.assert.ok(styleObj.alignment.indent === 1, 'alignment.indent correctly set');
    t.assert.ok(styleObj.alignment.justifyLastLine === true, 'alignment.justifyLastLine correctly set');
    t.assert.ok(styleObj.alignment.readingOrder === 1, 'alignment.readingOrder correctly set');
    t.assert.ok(styleObj.alignment.relativeIndent === 1, 'alignment.relativeIndent correctly set');
    t.assert.ok(styleObj.alignment.shrinkToFit === false, 'alignment.shrinkToFit correctly set');
    t.assert.ok(styleObj.alignment.textRotation === 0, 'alignment.textRotation correctly set');
    t.assert.ok(styleObj.alignment.vertical === 'bottom', 'alignment.vertical correctly set');
    t.assert.ok(styleObj.alignment.wrapText === true, 'alignment.wrapText correctly set');
    t.assert.ok(styleObj.font.bold === true, 'font.bold correctly set');
    t.assert.ok(styleObj.font.color === 'FF000000', 'font.color correctly set');
    t.assert.ok(styleObj.font.condense === false, 'font.condense correctly set');
    t.assert.ok(styleObj.font.extend === false, 'font.extend correctly set');
    t.assert.ok(styleObj.font.family === 'Roman', 'font.family correctly set');
    t.assert.ok(styleObj.font.italics === true, 'font.italics correctly set');
    t.assert.ok(styleObj.font.name === 'Courier', 'font.name correctly set');
    t.assert.ok(styleObj.font.outline === true, 'font.outline correctly set');
    t.assert.ok(styleObj.font.scheme === 'major', 'font.scheme correctly set');
    t.assert.ok(styleObj.font.shadow === true, 'font.shadow correctly set');
    t.assert.ok(styleObj.font.strike === true, 'font.strike correctly set');
    t.assert.ok(styleObj.font.size === 14, 'font.size correctly set');
    t.assert.ok(styleObj.font.underline === true, 'font.underline correctly set');
    t.assert.ok(styleObj.font.vertAlign === 'subscript', 'font.vertAlign correctly set');
    t.assert.ok(styleObj.border.left.style === 'thin', 'border.left.style correctly set');
    t.assert.ok(styleObj.border.left.color === 'FF444444', 'border.left.color correctly set');
    t.assert.ok(styleObj.border.right.style === 'thin', 'border.right.style correctly set');
    t.assert.ok(styleObj.border.right.color === 'FF444444', 'border.right.color correctly set');
    t.assert.ok(styleObj.border.top.style === 'thin', 'border.top.style correctly set');
    t.assert.ok(styleObj.border.top.color === 'FF444444', 'border.top.color correctly set');
    t.assert.ok(styleObj.border.bottom.style === 'thin', 'border.bottom.style correctly set');
    t.assert.ok(styleObj.border.bottom.color === 'FF444444', 'border.bottom.color correctly set');
    t.assert.ok(styleObj.border.diagonal.style === 'thin', 'border.diagonal.style correctly set');
    t.assert.ok(styleObj.border.diagonal.color === 'FF444444', 'border.diagonal.color correctly set');
    t.assert.ok(styleObj.border.diagonalDown === true, 'border.diagonalDown correctly set');
    t.assert.ok(styleObj.border.diagonalUp === undefined, 'border.diagonalUp correctly not set');
    t.assert.ok(styleObj.border.outline === true, 'border.outline correctly set');
    t.assert.ok(styleObj.fill.type === 'pattern', 'fill.type correctly set');
    t.assert.ok(styleObj.fill.patternType === 'solid', 'fill.patternType correctly set');
    t.assert.ok(styleObj.fill.fgColor === 'FFFFFF00', 'fill.fgColor correctly set');
    t.assert.ok(styleObj.fill.bgColor === undefined, 'fill.bgColor correctly not set');

    let alignmentXMLele = xmlbuilder.create('test');
    style.alignment.addToXMLele(alignmentXMLele);
    let alignmentXMLString = alignmentXMLele.doc().end();
    t.assert.ok(alignmentXMLString === '<?xml version="1.0"?><test><alignment horizontal="center" indent="1" justifyLastLine="1" readingOrder="1" relativeIndent="1" textRotation="0" vertical="bottom" wrapText="1"/></test>', 'Alignment XML generated successfully');

    let fontXMLele = xmlbuilder.create('test');
    style.font.addToXMLele(fontXMLele);
    let fontXMLString = fontXMLele.doc().end();
    t.assert.ok(fontXMLString === '<?xml version="1.0"?><test><font><b/><i/><outline/><shadow/><strike/><u/><vertAlign val="subscript"/><sz val="14"/><color rgb="FF000000"/><name val="Courier"/><family val="1"/><scheme val="major"/></font></test>', 'font xml created successfully');

    let fillXMLele = xmlbuilder.create('test');
    style.fill.addToXMLele(fillXMLele);
    let fillXMLString = fillXMLele.doc().end();
    t.assert.ok(fillXMLString === '<?xml version="1.0"?><test><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></test>', 'Fill xml created successfully');

    let borderXMLele = xmlbuilder.create('test');
    style.border.addToXMLele(borderXMLele);
    let borderXMLString = borderXMLele.doc().end();
    t.assert.ok(borderXMLString === '<?xml version="1.0"?><test><border outline="1" diagonalDown="1"><left style="thin"><color rgb="FF444444"/></left><right style="thin"><color rgb="FF444444"/></right><top style="thin"><color rgb="FF444444"/></top><bottom style="thin"><color rgb="FF444444"/></bottom><diagonal style="thin"><color rgb="FF444444"/></diagonal></border></test>', 'Border xml created successfully');

});

test('Update style on Cell', (t) => {

    let wb = new xl.Workbook({ logLevel: 5 });
    let ws = wb.addWorksheet('Sheet1');
    let style = wb.createStyle({
        font: {
            size: 14,
            name: 'Helvetica',
            underline: true
        }
    });
    ws.cell(1, 1).string('string').style(style);
    let styleID = ws.cell(1, 1).cells[0].s;
    let thisStyle = wb.styles[styleID];
    t.assert.strictEqual(thisStyle.toObject().font.name, 'Helvetica', 'Cell correctly set to style font.');
    t.assert.strictEqual(thisStyle.toObject().font.underline, true, 'Cell correctly set to style font underline.');

    ws.cell(1, 1).style({
        font: {
            name: 'Courier',
            underline: false
        }
    });
    let styleID2 = ws.cell(1, 1).cells[0].s;
    let thisStyle2 = wb.styles[styleID2];
    t.assert.strictEqual(thisStyle2.toObject().font.name, 'Courier', 'Cell font name correctly updated to new font name');
    t.assert.strictEqual(thisStyle2.toObject().font.size, 14, 'Cell font size correctly did not change');
    t.assert.strictEqual(thisStyle2.toObject().font.underline, false, 'Cell font underline correctly unset');

});

test('Validate borders on cellBlocks', (t) => {
    let wb = new xl.Workbook();
    let ws = wb.addWorksheet('Sheet1');
    let style = wb.createStyle({
        border: {
            left: {
                style: 'thin',
                color: '#444444'
            },
            right: {
                style: 'thin',
                color: '#444444'
            },
            top: {
                style: 'thin',
                color: '#444444'
            },
            bottom: {
                style: 'thin',
                color: '#444444'
            }
        }
    });
    let style2 = wb.createStyle({
        border: {
            left: {
                style: 'thin',
                color: '#444444'
            },
            right: {
                style: 'thin',
                color: '#444444'
            },
            top: {
                style: 'thin',
                color: '#444444'
            },
            bottom: {
                style: 'thin',
                color: '#444444'
            },
            outline: true
        }
    });

    ws.cell(2, 2, 5, 3).style(style);
    ws.cell(2, 5, 5, 6).style(style2);

    t.assert.ok(wb.styles[ws.cell(2,2).cells[0].s].border.left !== undefined, 'Left side of top left cell should have a border if outline is set to false');
    t.assert.ok(wb.styles[ws.cell(2,2).cells[0].s].border.right !== undefined, 'Right side of top left cell should have a border if outline is set to false');
    t.assert.ok(wb.styles[ws.cell(2,2).cells[0].s].border.top !== undefined, 'Top side of top left cell should have a border if outline is set to false');
    t.assert.ok(wb.styles[ws.cell(2,2).cells[0].s].border.bottom !== undefined, 'Bottom side of top left cell should have a border if outline is set to false');

    t.assert.ok(wb.styles[ws.cell(2,5).cells[0].s].border.left !== undefined, 'Left side of top left cell should have a border if outline is set to true');
    t.assert.ok(wb.styles[ws.cell(2,5).cells[0].s].border.top !== undefined, 'Top side of top left cell should have a border if outline is set to true');
    t.assert.ok(wb.styles[ws.cell(2,5).cells[0].s].border.right === undefined, 'Right side of top left cell should NOT have a border if outline is set to true');
    t.assert.ok(wb.styles[ws.cell(2,5).cells[0].s].border.bottom === undefined, 'Bottom side of top left cell should NOT have a border if outline is set to true');

});

test('Use Workbook default fonts', (t) => {
    let wb = new xl.Workbook({
        dateFormat: 'm/d/yy hh:mm:ss',
        defaultFont: {
            size: 9,
            name: 'Arial',
            color: 'FF000000'
        }
    });

    let style = wb.createStyle({
        font: {
            size: 10
        }
    });

    var ws = wb.addWorksheet('Fonts');

    ws.cell(1, 1).string('Arial 9');
    ws.cell(2, 1).string('Arial 10').style(style);
    t.assert.strictEqual(wb.styles[ws.cell(1, 1).cells[0].s].font.name, 'Arial', 'Font of cell with no custom style uses font name set as workbook default');
    t.assert.strictEqual(wb.styles[ws.cell(1, 1).cells[0].s].font.size, 9, 'Font of cell with no custom style uses font size set as workbook default');
    t.assert.strictEqual(wb.styles[ws.cell(2, 1).cells[0].s].font.name, 'Arial', 'Font of cell with custom style specifying only font size uses font name set as workbook default');
    t.assert.strictEqual(wb.styles[ws.cell(2, 1).cells[0].s].font.size, 10, 'Font of cell with custom style specifying only font size uses style font size rather than value set as workbook default');

});

test('Reuse existing styles', (t) => {
    // TODO: Needs tests for remaining style props and should test all iterations

    const fontA = {
        size: 14,
        name: 'Helvetica',
        underline: true
    };

    const fontB = {
        size: 20,
        name: 'Arial',
        underline: true
    };

    const borderA = {
        left: {
            style: 'thin',
            color: '#444444'
        },
        right: {
            style: 'thin',
            color: '#444444'
        },
        top: {
            style: 'thin',
            color: '#444444'
        },
        bottom: {
            style: 'thin',
            color: '#444444'
        }
    };

    const borderB = {
        left: {
            style: 'thin',
            color: '#111111'
        },
        right: {
            style: 'thin',
            color: '#222222'
        },
        top: {
            style: 'thin',
            color: '#333333'
        },
        bottom: {
            style: 'thin',
            color: '#444444'
        }
    };

    const fillA = {
        type: 'pattern',
        patternType: 'solid',
        fgColor: 'Yellow'
    };

    const fillB = {
        type: 'pattern',
        patternType: 'lightDown',
        fgColor: 'Red'
    };

    function testCombination(isEqual, styleOptsA, styleOptsB, message) {
        let wb = new xl.Workbook();
        let prevStyleCount = wb.styles.length;
        let styleA = wb.createStyle(JSON.parse(JSON.stringify(styleOptsA)));
        let styleB = wb.createStyle(JSON.parse(JSON.stringify(styleOptsB)));
        if (isEqual) {
            t.assert.strictEqual(styleA, styleB, message + ' return same Style instance');
            t.assert.strictEqual(wb.styles.length, prevStyleCount + 1, message + ' only added one style to workbook');
        }
        else {
            t.assert.notStrictEqual(styleA, styleB, message + ' return different Style instance');
            t.assert.strictEqual(wb.styles.length, prevStyleCount + 2, message + ' added two styles to workbook');
        }
    }

    testCombination(true, {
        font: fontA
    }, {
        font: fontA
    }, 'Same font');

    testCombination(false, {
        font: fontA
    }, {
        font: fontB
    }, 'Different fonts');

    testCombination(true, {
        border: borderA
    }, {
        border: borderA
    }, 'Same border');

    testCombination(false, {
        border: borderA
    }, {
        border: borderB
    }, 'Different borders');

    testCombination(true, {
        fill: fillA
    }, {
        fill: fillA
    }, 'Same fill');

    testCombination(false, {
        fill: fillA
    }, {
        fill: fillB
    }, 'Different fills');

    testCombination(true, {
        font: fontA,
        border: borderA
    }, {
        font: fontA,
        border: borderA
    }, 'Same font and border');

    testCombination(false, {
        font: fontA,
        border: borderA
    }, {
        font: fontA,
        border: borderB
    }, 'Same font different borders');

    testCombination(false, {
        font: fontA,
        border: borderA
    }, {
        font: fontB,
        border: borderA
    }, 'Different font same borders');

    testCombination(false, {
        font: fontA,
        fill: fillA
    }, {
        font: fontA,
        fill: fillB
    }, 'Same font different fills');

    testCombination(true, {
        font: fontA,
        border: borderA,
        fill: fillA
    }, {
        font: fontA,
        border: borderA,
        fill: fillA
    }, 'Same font, border and fill');

});

test('Theme colours are written as clrScheme indexes with a theme part (§18.8.3, §20.1.6.2)', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    // Index order as resolved by spreadsheet applications: 0 light 1, 1 dark 1, 2 light 2, 3 dark 2, 4-9 accents, 10 hyperlink, 11 followed hyperlink
    const expected = { 'light 1': '0', 'dark 1': '1', 'light 2': '2', 'dark 2': '3', 'accent 1': '4', 'accent 2': '5', 'accent 3': '6',
        'accent 4': '7', 'accent 5': '8', 'Accent 6': '9', 'hyperlink': '10', 'followed hyperlink': '11' };
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('Theme');
    Object.keys(expected).forEach((name, i) => {
        ws.cell(i + 1, 1).string(name).style({ fill: { type: 'pattern', patternType: 'solid', fgColor: name }, border: { left: { style: 'thin', color: name } } });
    });
    const parts = await readParts(await wb.writeToBuffer());
    const styles = xml(parts, 'xl/styles.xml');
    const fg = styles.getElementsByTagName('fgColor');
    const fgThemes = [];
    for (let i = 0; i < fg.length; i++) {
        fgThemes.push(fg[i].getAttribute('theme'));
    }
    t.assert.deepStrictEqual(fgThemes, Object.values(expected), 'fill colours');
    const borderColors = styles.getElementsByTagName('left');
    const borderThemes = [];
    for (let i = 0; i < borderColors.length; i++) {
        const c = borderColors[i].getElementsByTagName('color')[0];
        if (c) {
            borderThemes.push(c.getAttribute('theme'));
        }
    }
    t.assert.deepStrictEqual(borderThemes, Object.values(expected), 'border colours');

    t.assert.ok(parts['xl/theme/theme1.xml'], 'theme part is written');
    const theme = xml(parts, 'xl/theme/theme1.xml');
    t.assert.strictEqual(theme.getElementsByTagName('a:clrScheme').length, 1);
    const rels = xml(parts, 'xl/_rels/workbook.xml.rels').getElementsByTagName('Relationship');
    const themeRels = [];
    for (let i = 0; i < rels.length; i++) {
        if (rels[i].getAttribute('Type') === 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme') {
            themeRels.push(rels[i].getAttribute('Target'));
        }
    }
    t.assert.deepStrictEqual(themeRels, ['theme/theme1.xml']);
    const overrides = xml(parts, '[Content_Types].xml').getElementsByTagName('Override');
    const themeTypes = [];
    for (let i = 0; i < overrides.length; i++) {
        if (overrides[i].getAttribute('PartName') === '/xl/theme/theme1.xml') {
            themeTypes.push(overrides[i].getAttribute('ContentType'));
        }
    }
    t.assert.deepStrictEqual(themeTypes, ['application/vnd.openxmlformats-officedocument.theme+xml']);
});

test('No theme part is written when no theme colour is used', async (t) => {
    const { readParts } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook();
    wb.addWorksheet('s').cell(1, 1).string('x').style({ fill: { type: 'pattern', patternType: 'solid', fgColor: '#FF0000' } });
    const parts = await readParts(await wb.writeToBuffer());
    t.assert.strictEqual(parts['xl/theme/theme1.xml'], undefined);
});

test('Font vertAlign accepts ST_VerticalAlignRun values only (§22.9.2.17)', (t) => {
    const wb = new xl.Workbook();
    for (const v of ['baseline', 'superscript', 'subscript']) {
        t.assert.strictEqual(wb.createStyle({ font: { vertAlign: v } }).font.vertAlign, v);
    }
    t.assert.throws(() => wb.createStyle({ font: { vertAlign: 'sideways' } }), TypeError);
});

test('Outline border on a range draws only the outer edges and does not change the caller style object', (t) => {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('s');
    const opts = { border: { outline: true, top: { style: 'thick' }, bottom: { style: 'thick' }, left: { style: 'thick' }, right: { style: 'thick' } } };
    const before = JSON.stringify(opts);
    ws.cell(2, 2, 4, 4).style(opts);
    t.assert.strictEqual(JSON.stringify(opts), before, 'caller object unchanged');

    const edges = (r, c) => {
        const b = wb.styles[ws.cell(r, c).cells[0].s].toObject().border || {};
        return ['top', 'right', 'bottom', 'left'].filter((side) => b[side] && b[side].style === 'thick').join(',');
    };
    const expected = {
        '2,2': 'top,left', '2,3': 'top', '2,4': 'top,right',
        '3,2': 'left', '3,3': '', '3,4': 'right',
        '4,2': 'bottom,left', '4,3': 'bottom', '4,4': 'right,bottom',
    };
    for (const key of Object.keys(expected)) {
        const [r, c] = key.split(',').map(Number);
        t.assert.strictEqual(edges(r, c), expected[key], `cell ${key}`);
    }
});

test('Gradient fills: linear and path gradients with colour stops (§18.8.24)', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('g');
    ws.cell(1, 1).string('linear').style({ fill: { type: 'gradient', degree: 90, stops: [{ position: 0, color: '#FF0000' }, { position: 1, color: 'accent 1' }] } });
    ws.cell(2, 1).string('path').style({ fill: { type: 'gradient', gradientType: 'path', left: 0.5, right: 0.5, top: 0.5, bottom: 0.5,
        stops: [{ position: 0, color: 'FFFFFFFF' }, { position: 0.5, color: 'yellow' }, { position: 1, color: '#000000' }] } });
    const parts = await readParts(await wb.writeToBuffer());
    const grads = xml(parts, 'xl/styles.xml').getElementsByTagName('gradientFill');
    const read = (g) => ({
        attrs: ['type', 'degree', 'left', 'right', 'top', 'bottom'].map((n) => g.getAttribute(n)),
        stops: Array.from({ length: g.getElementsByTagName('stop').length }, (_, i) => g.getElementsByTagName('stop')[i]).map((st) => {
            const c = st.getElementsByTagName('color')[0];
            return [st.getAttribute('position'), c.getAttribute('rgb') || `theme ${c.getAttribute('theme')}`];
        }),
    });
    t.assert.strictEqual(grads.length, 2);
    t.assert.deepStrictEqual(read(grads[0]), { attrs: [null, '90', null, null, null, null], stops: [['0', 'FFFF0000'], ['1', 'theme 4']] });
    t.assert.deepStrictEqual(read(grads[1]), { attrs: ['path', null, '0.5', '0.5', '0.5', '0.5'], stops: [['0', 'FFFFFFFF'], ['0.5', 'FFFFFF00'], ['1', 'FF000000']] });
    t.assert.ok(parts['xl/theme/theme1.xml'], 'theme colour in a stop adds the theme part');
    t.assert.strictEqual(wb.createStyle({ fill: { type: 'gradient', stops: [{ position: 0, color: 'red' }, { position: 1, color: 'blue' }] } }),
        wb.createStyle({ fill: { type: 'gradient', stops: [{ position: 0, color: 'red' }, { position: 1, color: 'blue' }] } }), 'same gradient -> same style');
});

test('Gradient fills: invalid options are rejected', (t) => {
    const wb = new xl.Workbook();
    const stops = [{ position: 0, color: 'red' }, { position: 1, color: 'blue' }];
    const bad = [
        { type: 'gradient' },
        { type: 'gradient', stops: [{ position: 0, color: 'red' }] },
        { type: 'gradient', stops: [{ position: 1, color: 'red' }, { position: 0, color: 'blue' }] },
        { type: 'gradient', stops: [{ position: 0, color: 'red' }, { position: 1.5, color: 'blue' }] },
        { type: 'gradient', gradientType: 'radial', stops },
        { type: 'gradient', degree: '90', stops },
        { type: 'gradient', gradientType: 'path', left: 2, stops },
        { type: 'gradient', stops: [{ position: 0 }, { position: 1, color: 'blue' }] },
    ];
    for (const fill of bad) {
        t.assert.throws(() => wb.createStyle({ fill }), TypeError, JSON.stringify(fill));
    }
});

test('Font colours accept theme colours too (written as theme index, theme part added)', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('f');
    ws.cell(1, 1).string('accent').style({ font: { color: 'accent 2' } });
    ws.cell(2, 1).string('red').style({ font: { color: '#FF0000' } });
    const parts = await readParts(await wb.writeToBuffer());
    const fonts = xml(parts, 'xl/styles.xml').getElementsByTagName('font');
    const colors = Array.from({ length: fonts.length }, (_, i) => fonts[i].getElementsByTagName('color')[0])
        .map((c) => (c.getAttribute('theme') !== null ? `theme ${c.getAttribute('theme')}` : `rgb ${c.getAttribute('rgb')}`));
    t.assert.ok(colors.includes('theme 5'), colors.join(', '));
    t.assert.ok(colors.includes('rgb FFFF0000'), colors.join(', '));
    t.assert.ok(parts['xl/theme/theme1.xml'], 'theme part written');
    t.assert.throws(() => wb.createStyle({ font: { color: 'accent 9' } }), TypeError);
});
