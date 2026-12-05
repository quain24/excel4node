const test = require('node:test');
const xl = require('../source/index');
const DOMParser = require('@xmldom/xmldom').DOMParser;
const path = require('path');
const { readParts, xml, childNames } = require('./helpers/xlsx.js');

test('Generate multiple sheets', (t) => {
    let wb = new xl.Workbook();
    wb.addWorksheet('test');
    wb.addWorksheet('test2');
    wb.addWorksheet('test3');

    t.assert.ok(wb.sheets.length === 3, 'Correctly generated multiple sheets');

    wb.setSelectedTab(2);
    t.assert.ok(
        wb.sheets[0].opts.sheetView.tabSelected === 0 &&
        wb.sheets[1].opts.sheetView.tabSelected === 1 &&
        wb.sheets[2].opts.sheetView.tabSelected === 0, '2nd Tab set to be default tab selected');

});

test('Set Worksheet options', async (t) => {
    let wb = new xl.Workbook();
    let ws = wb.addWorksheet('test 1', {
        'margins': { // Accepts a Double in Inches
            'bottom': 1.25,
            'footer': 1.5,
            'header': 2.0,
            'left': 0.5,
            'right': 0.75,
            'top': 1.0
        },
        'printOptions': {
            'centerHorizontal': true,
            'centerVertical': true,
            'printGridLines': true,
            'printHeadings': true

        },
        'headerFooter': { // Set Header and Footer strings and options. See note below
            'evenFooter': 'Even Footer String',
            'evenHeader': 'Even Header String',
            'firstFooter': 'First Footer String',
            'firstHeader': 'First Header String',
            'oddFooter': 'Odd Footer String',
            'oddHeader': 'Odd Header String',
            'alignWithMargins': true,
            'differentFirst': true,
            'differentOddEven': true,
            'scaleWithDoc': true
        },
        'pageSetup': {
            'blackAndWhite': true,
            'cellComments': 'none', // one of 'none', 'asDisplayed', 'atEnd'
            'copies': 1,
            'draft': false,
            'errors': 'NA', // One of 'displayed', 'blank', 'dash', 'NA'
            'firstPageNumber': 1,
            'fitToHeight': 10, // Number of vertical pages to fit to
            'fitToWidth': 1, // Number of horizontal pages to fit to
            'horizontalDpi': 96,
            'orientation': 'landscape', // One of 'default', 'portrait', 'landscape'
            'pageOrder': 'overThenDown', // One of 'downThenOver', 'overThenDown'
            'paperHeight': '11in', // Value must a positive Float immediately followed by unit of measure from list mm, cm, in, pt, pc, pi. i.e. '10.5cm'
            'paperSize': 'A4_PAPER', // see lib/types/paperSize.js for all types and descriptions of types
            'paperWidth': '8.5in',
            'scale': 100,
            'useFirstPageNumber': true,
            'usePrinterDefaults': true,
            'verticalDpi': 96
        },
        'sheetView': {
            'pane': { // Note. Calling .freeze() on a row or column will adjust these values 
                'activePane': 'bottomLeft', // one of 'bottomLeft', 'bottomRight', 'topLeft', 'topRight'
                'state': 'frozen', // one of 'split', 'frozen', 'frozenSplit'
                'topLeftCell': 'E3', // i.e. 'A1'
                'xSplit': 5, // Horizontal position of the split, in 1/20th of a point; 0 (zero) if none. If the pane is frozen, this value indicates the number of columns visible in the top pane.
                'ySplit': 3 // Vertical position of the split, in 1/20th of a point; 0 (zero) if none. If the pane is frozen, this value indicates the number of rows visible in the left pane.
            },
            'rightToLeft': false, // Flag indicating whether the sheet is in 'right to left' display mode. When in this mode, Column A is on the far right, Column B ;is one column left of Column A, and so on. Also, information in cells is displayed in the Right to Left format.
            'showGridLines': false, // Flag indicating whether the sheet should have gridlines enabled or disabled during view
            'zoomScale': 110, // Defaults to 100
            'zoomScaleNormal': 120, // Defaults to 100
            'zoomScalePageLayoutView': 130 // Defaults to 100
        },
        'sheetFormat': {
            'baseColWidth': 12, // Defaults to 10. Specifies the number of characters of the maximum digit width of the normal style's font. This value does not include margin padding or extra padding for gridlines. It is only the number of characters.,
            'defaultColWidth': 16,
            'defaultRowHeight': 20,
            'thickBottom': false, // 'True' if rows have a thick bottom border by default.
            'thickTop': true // 'True' if rows have a thick top border by default.
        },
        'sheetProtection': { // same as 'Protect Sheet' in Review tab of Excel 
            'autoFilter': true, // True means that that user will be unable to modify this setting
            'deleteColumns': true,
            'deleteRows': true,
            'formatCells': true,
            'formatColumns': true,
            'formatRows': true,
            'insertColumns': true,
            'insertHyperlinks': false,
            'insertRows': true,
            'objects': true,
            'password': 'myPassword',
            'pivotTables': true,
            'scenarios': true,
            'selectLockedCells': true,
            'selectUnlockedCells': true,
            'sheet': true,
            'sort': true
        },
        'outline': {
            'summaryBelow': true, // Flag indicating whether summary rows appear below detail in an outline, when applying an outline/grouping.
            'summaryRight': true // Flag indicating whether summary columns appear to the right of detail in an outline, when applying an outline/grouping.
        },
        'hidden': true // Flag indicating whether to not hide the worksheet within the workbook.
    });
    ws.row(2).filter(1, 10);

    await ws.generateXML().then((XML) => {
        let doc = new DOMParser().parseFromString(XML, 'text/xml');
        let margins = doc.getElementsByTagName('pageMargins')[0];
        t.assert.strictEqual(margins.getAttribute('bottom'), '1.25', 'Bottom margin properly set');
        t.assert.strictEqual(margins.getAttribute('footer'), '1.5', 'Footer margin properly set');
        t.assert.strictEqual(margins.getAttribute('header'), '2', 'Header margin properly set');
        t.assert.strictEqual(margins.getAttribute('left'), '0.5', 'Left margin properly set');
        t.assert.strictEqual(margins.getAttribute('right'), '0.75', 'Right margin properly set');
        t.assert.strictEqual(margins.getAttribute('top'), '1', 'Top margin properly set');

        let printOptions = doc.getElementsByTagName('printOptions')[0];
        t.assert.strictEqual(printOptions.getAttribute('horizontalCentered'), '1', 'Horizontal print center option set');
        t.assert.strictEqual(printOptions.getAttribute('verticalCentered'), '1', 'Vertical print center option correctly not set.');
        t.assert.strictEqual(printOptions.getAttribute('gridLines'), '1', 'print gridlines print option correctly not set.');
        t.assert.strictEqual(printOptions.getAttribute('gridLinesSet'), '1', 'print gridlines print option correctly not set.');
        t.assert.strictEqual(printOptions.getAttribute('headings'), '1', 'printHeadings print option set');

        let headerFooter = doc.getElementsByTagName('headerFooter')[0];
        t.assert.strictEqual(headerFooter.getAttribute('alignWithMargins'), '1', 'headerFooter alignWithMargins set correctly');
        t.assert.strictEqual(headerFooter.getAttribute('differentFirst'), '1', 'headerFooter differentFirst set correctly');
        t.assert.strictEqual(headerFooter.getAttribute('differentOddEven'), '1', 'headerFooter differentOddEven set correctly');
        t.assert.strictEqual(headerFooter.getAttribute('scaleWithDoc'), '1', 'headerFooter scaleWithDoc set correctly');
        t.assert.strictEqual(headerFooter.getElementsByTagName('evenFooter')[0].childNodes[0].data, 'Even Footer String', 'Even footer string set correctly');
        t.assert.strictEqual(headerFooter.getElementsByTagName('evenHeader')[0].childNodes[0].data, 'Even Header String', 'Even header string set correctly');
        t.assert.strictEqual(headerFooter.getElementsByTagName('firstFooter')[0].childNodes[0].data, 'First Footer String', 'First footer string set correctly');
        t.assert.strictEqual(headerFooter.getElementsByTagName('firstHeader')[0].childNodes[0].data, 'First Header String', 'First header string set correctly');
        t.assert.strictEqual(headerFooter.getElementsByTagName('oddFooter')[0].childNodes[0].data, 'Odd Footer String', 'Odd footer string set correctly');
        t.assert.strictEqual(headerFooter.getElementsByTagName('oddHeader')[0].childNodes[0].data, 'Odd Header String', 'Odd header string set correctly');

        let pageSetup = doc.getElementsByTagName('pageSetup')[0];
        t.assert.strictEqual(pageSetup.getAttribute('paperSize'), '9', 'pageSetup paperSize was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('paperHeight'), '11in', 'pageSetup paperHeight was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('paperWidth'), '8.5in', 'pageSetup paperWidth was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('scale'), '100', 'pageSetup scale was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('firstPageNumber'), '1', 'pageSetup firstPageNumber was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('fitToWidth'), '1', 'pageSetup fitToWidth was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('fitToHeight'), '10', 'pageSetup fitToHeight was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('pageOrder'), 'overThenDown', 'pageSetup pageOrder was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('orientation'), 'landscape', 'pageSetup orientation was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('usePrinterDefaults'), '1', 'pageSetup usePrinterDefaults was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('blackAndWhite'), '1', 'pageSetup blackAndWhite was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('draft'), '0', 'pageSetup draft was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('cellComments'), 'none', 'pageSetup cellComments was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('useFirstPageNumber'), '1', 'pageSetup useFirstPageNumber was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('errors'), 'NA', 'pageSetup errors was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('horizontalDpi'), '96', 'pageSetup horizontalDpi was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('verticalDpi'), '96', 'pageSetup verticalDpi was set correctly.');
        t.assert.strictEqual(pageSetup.getAttribute('copies'), '1', 'pageSetup copies was set correctly.');

        let sheetView = doc.getElementsByTagName('sheetView')[0];
        t.assert.strictEqual(sheetView.getAttribute('workbookViewId'), '0', 'sheetView workbookViewId was set correctly');
        t.assert.strictEqual(sheetView.getAttribute('rightToLeft'), 'false', 'sheetView rightToLeft was set correctly');
        t.assert.strictEqual(sheetView.getAttribute('showGridLines'), 'false', 'sheetView showGridLines was set correctly');
        t.assert.strictEqual(sheetView.getAttribute('zoomScale'), '110', 'sheetView zoomScale was set correctly');
        t.assert.strictEqual(sheetView.getAttribute('zoomScaleNormal'), '120', 'sheetView zoomScaleNormal was set correctly');
        t.assert.strictEqual(sheetView.getAttribute('zoomScalePageLayoutView'), '130', 'sheetView zoomScalePageLayoutView was set correctly');
        t.assert.strictEqual(sheetView.getElementsByTagName('pane')[0].getAttribute('xSplit'), '5', 'sheetView xSplit set correctly');
        t.assert.strictEqual(sheetView.getElementsByTagName('pane')[0].getAttribute('ySplit'), '3', 'sheetView ySplit set correctly');
        t.assert.strictEqual(sheetView.getElementsByTagName('pane')[0].getAttribute('topLeftCell'), 'E3', 'sheetView topLeftCell set correctly');
        t.assert.strictEqual(sheetView.getElementsByTagName('pane')[0].getAttribute('activePane'), 'bottomLeft', 'sheetView activePane set correctly');
        t.assert.strictEqual(sheetView.getElementsByTagName('pane')[0].getAttribute('state'), 'frozen', 'sheetView state set correctly');

        let sheetFormat = doc.getElementsByTagName('sheetFormatPr')[0];
        t.assert.strictEqual(sheetFormat.getAttribute('baseColWidth'), '12', 'sheetFormat baseColWidth was correctly set');
        t.assert.strictEqual(sheetFormat.getAttribute('defaultColWidth'), '16', 'sheetFormat defaultColWidth was correctly set');
        t.assert.strictEqual(sheetFormat.getAttribute('defaultRowHeight'), '20', 'sheetFormat defaultRowHeight was correctly set');
        t.assert.strictEqual(sheetFormat.getAttribute('thickBottom'), '0', 'sheetFormat thickBottom was correctly set');
        t.assert.strictEqual(sheetFormat.getAttribute('thickTop'), '1', 'sheetFormat thickTop was correctly set');
        t.assert.strictEqual(sheetFormat.getAttribute('customHeight'), '1', 'sheetFormat customHeight was correctly set');

        let sheetProtection = doc.getElementsByTagName('sheetProtection')[0];
        t.assert.strictEqual(sheetProtection.getAttribute('autoFilter'), '1', 'sheetProtection autoFilter was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('deleteColumns'), '1', 'sheetProtection deleteColumns was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('deleteRows'), '1', 'sheetProtection deleteRows was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('formatCells'), '1', 'sheetProtection formatCells was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('formatColumns'), '1', 'sheetProtection formatColumns was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('formatRows'), '1', 'sheetProtection formatRows was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('insertColumns'), '1', 'sheetProtection insertColumns was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('insertHyperlinks'), '0', 'sheetProtection insertHyperlinks was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('insertRows'), '1', 'sheetProtection insertRows was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('objects'), '1', 'sheetProtection objects was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('password'), 'F9CD', 'sheetProtection password was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('pivotTables'), '1', 'sheetProtection pivotTables was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('scenarios'), '1', 'sheetProtection scenarios was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('selectLockedCells'), '1', 'sheetProtection selectLockedCells was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('selectUnlockedCells'), '1', 'sheetProtection selectUnlockedCells was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('sheet'), '1', 'sheetProtection sheet was correctly set');
        t.assert.strictEqual(sheetProtection.getAttribute('sort'), '1', 'sheetProtection sort was correctly set');

        let sheetPr = doc.getElementsByTagName('sheetPr')[0];
        let outlinePr = sheetPr.getElementsByTagName('outlinePr')[0];
        t.assert.strictEqual(outlinePr.getAttribute('applyStyles'), '1', 'outline property applyStyles set correctly');
        t.assert.strictEqual(outlinePr.getAttribute('summaryBelow'), '1', 'outline property summaryBelow set correctly');
        t.assert.strictEqual(outlinePr.getAttribute('summaryRight'), '1', 'outline property summaryRight set correctly');

    });

    await wb._generateXML().then((XML) => {
        let doc = new DOMParser().parseFromString(XML, 'text/xml');
        let sheet = doc.getElementsByTagName('sheet')[0];
        t.assert.strictEqual(sheet.getAttribute('state'), 'hidden', 'Hidden state properly set');
    });
});

test('Verify Invalid Worksheet options fail type validation', (t) => {
    let wb = new xl.Workbook();

    try {
        let ws = wb.addWorksheet('sheet', {
            pageSetup: {
                cellComments: 'invalid option'
            }
        });
        t.assert.ok(!(typeof ws === 'object'), 'Worksheet creation should fail when setting invalid pageSetup.cellComments property');
    } catch (e) {
        t.assert.ok(
            e instanceof TypeError,
            'setting invalid pageSetup.cellComments property should throw an error'
        );
    }


    try {
        let ws = wb.addWorksheet('sheet', {
            pageSetup: {
                errors: 'invalid option'
            }
        });
        t.assert.ok(!(typeof ws === 'object'), 'Worksheet creation should fail when setting invalid pageSetup.pageSetup property');
    } catch (e) {
        t.assert.ok(
            e instanceof TypeError,
            'setting invalid pageSetup.errors property should throw an error'
        );
    }

    try {
        let ws = wb.addWorksheet('sheet', {
            pageSetup: {
                orientation: 'invalid option'
            }
        });
        t.assert.ok(!(typeof ws === 'object'), 'Worksheet creation should fail when setting invalid pageSetup.orientation property');
    } catch (e) {
        t.assert.ok(
            e instanceof TypeError,
            'setting invalid pageSetup.orientation property should throw an error'
        );
    }

    try {
        let ws = wb.addWorksheet('sheet', {
            pageSetup: {
                pageOrder: 'invalid option'
            }
        });
        t.assert.ok(!(typeof ws === 'object'), 'Worksheet creation should fail when setting invalid pageSetup.pageOrder property');
    } catch (e) {
        t.assert.ok(
            e instanceof TypeError,
            'setting invalid pageSetup.pageOrder property should throw an error'
        );
    }

    try {
        let ws = wb.addWorksheet('sheet', {
            pageSetup: {
                paperHeight: 'invalid option'
            }
        });
        t.assert.ok(!(typeof ws === 'object'), 'Worksheet creation should fail when setting invalid pageSetup.paperHeight property');
    } catch (e) {
        t.assert.ok(
            e instanceof TypeError,
            'setting invalid pageSetup.paperHeight property should throw an error'
        );
    }

    try {
        let ws = wb.addWorksheet('sheet', {
            pageSetup: {
                paperSize: 'invalid option'
            }
        });
        t.assert.ok(!(typeof ws === 'object'), 'Worksheet creation should fail when setting invalid pageSetup.paperSize property');
    } catch (e) {
        t.assert.ok(
            e instanceof TypeError,
            'setting invalid pageSetup.paperSize property should throw an error'
        );
    }

    try {
        let ws = wb.addWorksheet('sheet', {
            pageSetup: {
                paperWidth: 'invalid option'
            }
        });
        t.assert.ok(!(typeof ws === 'object'), 'Worksheet creation should fail when setting invalid pageSetup.paperWidth property');
    } catch (e) {
        t.assert.ok(
            e instanceof TypeError,
            'setting invalid pageSetup.paperWidth property should throw an error'
        );
    }

    try {
        let ws = wb.addWorksheet('sheet', {
            sheetView: {
                pane: {
                    activePane: 'invalid option'
                }
            }
        });
        t.assert.ok(!(typeof ws === 'object'), 'Worksheet creation should fail when setting invalid sheetView.pane.activePane property');
    } catch (e) {
        t.assert.ok(
            e instanceof TypeError,
            'setting invalid sheetView.pane.activePane property should throw an error'
        );
    }

    try {
        let ws = wb.addWorksheet('sheet', {
            sheetView: {
                pane: {
                    state: 'invalid option'
                }
            }
        });
        t.assert.ok(!(typeof ws === 'object'), 'Worksheet creation should fail when setting invalid sheetView.pane.state property');
    } catch (e) {
        t.assert.ok(
            e instanceof TypeError,
            'setting invalid sheetView.pane.state property should throw an error'
        );
    }

    try {
        let ws = wb.addWorksheet('sheet', {
            hidden: 'notBoolean'
        });
        t.assert.ok(!(typeof ws === 'object'), 'Worksheet creation should fail when setting invalid hidden property');
    } catch (e) {
        t.assert.ok(
            e instanceof TypeError,
            'setting invalid hidden property should throw an error'
        );
    }


});

test('Check worksheet defaultRowHeight behavior', async (t) => {
    // The defaultRowHeight property effects more than its own tag in the XML. 
    // need to check output of sheetFormatPr.customHeight, sheetFormatPr.defaultRowHeight and each row's customHeight attribute
    // With no sheetFormat.customHeight set, the row height should scale to fit the text and ignore the sheetFormatPr.defaultRowHeight value

    let wb = new xl.Workbook({
        defaultFont: {
            size: 9,
            name: 'Arial'
        }
    });

    let ws1 = wb.addWorksheet('Sheet1', {
        sheetFormat: {
            defaultRowHeight: 12
        }
    });
    ws1.cell(1, 1).string('String');

    let ws2 = wb.addWorksheet('Sheet2');
    ws2.cell(1, 1).string('String');

    await ws1.generateXML()
        .then((XML) => {
            let doc = new DOMParser().parseFromString(XML, 'text/xml');
            let sheetFormatPr = doc.getElementsByTagName('sheetFormatPr')[0];
            t.assert.strictEqual(sheetFormatPr.getAttribute('defaultRowHeight'), '12', 'Required attribute sheetFormatPr.defalutRowHeight successfully updated with custom row height');
            t.assert.strictEqual(sheetFormatPr.getAttribute('customHeight'), '1', 'Optional sheetFormatPr.customHeight successfully set to be true');

            let firstRow = doc.getElementsByTagName('row')[0];
            t.assert.strictEqual(firstRow.getAttribute('customHeight'), '1', 'customHeight attribute on row successfully set to 1 since sheet default row height specified');
        })
        .then(() => {
            return ws2.generateXML();
        })
        .then((XML) => {
            let doc = new DOMParser().parseFromString(XML, 'text/xml');
            let sheetFormatPr = doc.getElementsByTagName('sheetFormatPr')[0];
            t.assert.strictEqual(sheetFormatPr.getAttribute('defaultRowHeight'), '16', 'Required attribute sheetFormatPr.defalutRowHeight successfully set with default value');
            t.assert.strictEqual(sheetFormatPr.getAttribute('customHeight'), null, 'Optional sheetFormatPr.customHeight not set when sheetFormat.defaultRowHeight not specified');

            let firstRow = doc.getElementsByTagName('row')[0];
            t.assert.strictEqual(firstRow.getAttribute('customHeight'), null, 'customHeight attribute on row successfully not set since sheet default row height not specified');
        });

});

test('Check worksheet addPageBreak behavior', async (t) => {
    let wb = new xl.Workbook({
        defaultFont: {
            size: 9,
            name: 'Arial'
        }
    });

    let ws1 = wb.addWorksheet('Sheet1');
    ws1.cell(1, 1).string('String');
    ws1.addPageBreak('row', 1);
    ws1.addPageBreak('row', 6);
    ws1.addPageBreak('column', 8);

    await ws1.generateXML()
        .then((XML) => {
            let doc = new DOMParser().parseFromString(XML, 'text/xml');
            let rowBreakXml = doc.getElementsByTagName('rowBreaks')[0];
            t.assert.strictEqual(rowBreakXml.getAttribute('count'), '2', 'has 2 rowBreak2');
            t.assert.strictEqual(rowBreakXml.getAttribute('manualBreakCount'), '2', 'has 2 manualBreakCount');

            let firstBrk = rowBreakXml.getElementsByTagName('brk')[0];
            t.assert.strictEqual(firstBrk.getAttribute('id'), '1', 'first break is at correct position');
            let secondBrk = rowBreakXml.getElementsByTagName('brk')[1];
            t.assert.strictEqual(secondBrk.getAttribute('id'), '6', 'second break is at correct position');

            let colBreakXml = doc.getElementsByTagName('colBreaks')[0];
            t.assert.strictEqual(colBreakXml.getAttribute('count'), '1', 'has 1 column break');
            let firstColBreak= colBreakXml.getElementsByTagName('brk')[0];
            t.assert.strictEqual(firstColBreak.getAttribute('id'), '8', 'first column break in correct position');
        });

});
test('Worksheet child elements follow the CT_Worksheet sequence (§18.3.1.99)', async (t) => {
    const order = ['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection',
        'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr',
        'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter',
        'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing',
        'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'];
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('all', {
        pageSetup: { orientation: 'landscape', fitToWidth: 1 },
        headerFooter: { oddHeader: 'h' },
        printOptions: { printGridLines: true },
        sheetProtection: { sheet: true },
        outline: { summaryBelow: true },
    });
    ws.cell(1, 1).string('a');
    ws.cell(1, 2).string('b');
    ws.cell(2, 1, 2, 2, true).string('merged');
    ws.cell(3, 1).link('https://example.com');
    ws.cell(1, 1).comment('note');
    ws.column(1).setWidth(20);
    ws.row(1).filter();
    ws.row(1).freeze();
    ws.addDataValidation({ sqref: 'A5', type: 'list', formulas: ['a,b'] });
    ws.addConditionalFormattingRule('A1:A3', { type: 'expression', priority: 1, formula: 'A1="a"', style: wb.createStyle({ font: { bold: true } }) });
    ws.addPageBreak('row', 1);
    ws.addPageBreak('column', 1);
    ws.addImage({ path: path.resolve(__dirname, '../sampleFiles/logo.png'), type: 'picture', position: { type: 'absoluteAnchor', x: '1in', y: '1in' } });

    const doc = new DOMParser().parseFromString(await ws.generateXML(), 'text/xml');
    const names = childNames(doc.documentElement);
    const expectedPresent = ['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetProtection', 'autoFilter',
        'mergeCells', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter',
        'rowBreaks', 'colBreaks', 'drawing', 'legacyDrawing'];
    t.assert.deepStrictEqual(names, expectedPresent, 'all features present, in schema order');
    const positions = names.map((n) => order.indexOf(n));
    t.assert.deepStrictEqual(positions, [...positions].sort((a, b) => a - b), 'order follows CT_Worksheet');
});

test('Writing a workbook twice produces the same defined names (no duplicates) and current filter range', async (t) => {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('Data');
    ws.cell(1, 1).string('h1');
    ws.cell(1, 2).string('h2');
    ws.cell(2, 1).number(1);
    ws.row(1).filter();
    ws.setPrintArea(1, 1, 2, 2);

    const definedNames = async () => {
        const doc = xml(await readParts(await wb.writeToBuffer()), 'xl/workbook.xml');
        const out = [];
        const list = doc.getElementsByTagName('definedName');
        for (let i = 0; i < list.length; i++) {
            out.push(`${list[i].getAttribute('name')}|${list[i].getAttribute('localSheetId')}|${list[i].textContent}`);
        }
        return out.sort();
    };
    const first = await definedNames();
    t.assert.deepStrictEqual(first, ["_xlnm.Print_Area|0|'Data'!$A$1:$B$2", "_xlnm._FilterDatabase|0|'Data'!$A$1:$B$2"]);
    t.assert.deepStrictEqual(await definedNames(), first, 'second write has identical defined names');

    ws.cell(3, 1).number(2); // data grows after the first write
    t.assert.deepStrictEqual(await definedNames(), ["_xlnm.Print_Area|0|'Data'!$A$1:$B$2", "_xlnm._FilterDatabase|0|'Data'!$A$1:$B$3"],
        'filter range is computed from the data present at write time');
    const sheet = xml(await readParts(await wb.writeToBuffer()), 'xl/worksheets/sheet1.xml');
    t.assert.strictEqual(sheet.getElementsByTagName('autoFilter')[0].getAttribute('ref'), 'A1:B3');
});

test('setSelectedTab makes the sheet the active and only selected tab (§18.2.30, §18.3.1.87)', async (t) => {
    const build = async (opts) => {
        const wb = new xl.Workbook(opts);
        ['a', 'b', 'c'].forEach((n) => wb.addWorksheet(n).cell(1, 1).string(n));
        wb.setSelectedTab(3);
        const parts = await readParts(await wb.writeToBuffer());
        const view = xml(parts, 'xl/workbook.xml').getElementsByTagName('workbookView')[0];
        // tabSelected defaults to false when absent
        const selected = [1, 2, 3].map((i) => xml(parts, `xl/worksheets/sheet${i}.xml`).getElementsByTagName('sheetView')[0].getAttribute('tabSelected') === '1');
        return { activeTab: view.getAttribute('activeTab'), selected };
    };
    t.assert.deepStrictEqual(await build(), { activeTab: '2', selected: [false, false, true] });
    t.assert.deepStrictEqual(await build({ workbookView: { activeTab: 0, windowWidth: 1000 } }), { activeTab: '2', selected: [false, false, true] },
        'setSelectedTab called after the constructor wins');
});

test('pageSetup.firstPageNumber is an integer page number (README, §18.3.1.63)', async (t) => {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('p', { pageSetup: { firstPageNumber: 5, useFirstPageNumber: true } });
    const doc = new DOMParser().parseFromString(await ws.generateXML(), 'text/xml');
    t.assert.strictEqual(doc.getElementsByTagName('pageSetup')[0].getAttribute('firstPageNumber'), '5');
    t.assert.throws(() => wb.addWorksheet('q', { pageSetup: { firstPageNumber: 'five' } }), TypeError);
});

const sheetDoc = async (ws) => new DOMParser().parseFromString(await ws.generateXML(), 'text/xml');
const attrs = (el, names) => names.map((n) => el.getAttribute(n));

test('Columns and rows: width, height, hidden and grouping are written', async (t) => {
    const ws = new xl.Workbook().addWorksheet('cr');
    ws.cell(1, 1).number(1);
    ws.column(2).setWidth(25);
    ws.column(3).hide();
    ws.column(4).group(1, true);
    ws.row(2).setHeight(30);
    ws.row(3).hide();
    ws.row(4).group(2);
    const doc = await sheetDoc(ws);
    const cols = {};
    const colEls = doc.getElementsByTagName('col');
    for (let i = 0; i < colEls.length; i++) {
        cols[colEls[i].getAttribute('min')] = colEls[i];
    }
    t.assert.deepStrictEqual(attrs(cols['2'], ['max', 'width', 'customWidth']), ['2', '25', '1']);
    t.assert.strictEqual(cols['3'].getAttribute('hidden'), '1');
    t.assert.deepStrictEqual(attrs(cols['4'], ['outlineLevel', 'collapsed', 'hidden']), ['1', '1', '1']);
    const rows = {};
    const rowEls = doc.getElementsByTagName('row');
    for (let i = 0; i < rowEls.length; i++) {
        rows[rowEls[i].getAttribute('r')] = rowEls[i];
    }
    t.assert.deepStrictEqual(attrs(rows['2'], ['ht', 'customHeight']), ['30', '1']);
    t.assert.ok(['1', 'true'].includes(rows['3'].getAttribute('hidden')), 'row 3 hidden');
    t.assert.strictEqual(rows['4'].getAttribute('outlineLevel'), '2');
});

test('Freeze panes: pane split, top left cell and active pane (§18.3.1.66, ST_Pane §18.18.52)', async (t) => {
    const pane = async (fn) => {
        const ws = new xl.Workbook().addWorksheet('f');
        ws.cell(1, 1).number(1);
        fn(ws);
        const p = (await sheetDoc(ws)).getElementsByTagName('pane')[0];
        return attrs(p, ['xSplit', 'ySplit', 'topLeftCell', 'activePane', 'state']);
    };
    // README: "ws.row(4).freeze(); // Freezes the top four rows"
    t.assert.deepStrictEqual(await pane((ws) => ws.row(4).freeze()), [null, '4', 'A5', 'bottomLeft', 'frozen'], 'rows only: bottom pane is active');
    // README: "ws.column(2).freeze(4); // Freezes the first two columns and scrolls the right view to column D"
    t.assert.deepStrictEqual(await pane((ws) => ws.column(2).freeze(4)), ['2', null, 'D1', 'topRight', 'frozen'], 'columns only: right pane is active');
    t.assert.deepStrictEqual(await pane((ws) => {
        ws.row(1).freeze();
        ws.column(1).freeze();
    }), ['1', '1', 'B2', 'bottomRight', 'frozen'], 'rows and columns: bottom right pane is active');
});

test('Filters with an explicit range, row spans option, dimension and print area', async (t) => {
    const wb = new xl.Workbook({ logger: { warn: () => {}, error: () => {} } });
    const ws = wb.addWorksheet('f', { disableRowSpansOptimization: true });
    ws.cell(1, 1).string('a');
    ws.cell(3, 4).number(1);
    // README: row(1).filter({ firstRow, firstColumn, lastRow, lastColumn })
    ws.row(1).filter({ firstRow: 1, firstColumn: 1, lastRow: 20, lastColumn: 5 });
    t.assert.strictEqual(ws.setPrintArea(1, 'a', 2, 2), undefined, 'invalid print area is ignored');
    t.assert.strictEqual(ws.printArea, null);
    t.assert.strictEqual(ws.addPageBreak('diagonal', 2), undefined, 'invalid page break is ignored');
    const doc = await sheetDoc(ws);
    t.assert.strictEqual(doc.getElementsByTagName('autoFilter')[0].getAttribute('ref'), 'A1:E20');
    t.assert.strictEqual(doc.getElementsByTagName('row')[0].getAttribute('spans'), null, 'disableRowSpansOptimization removes spans');
    t.assert.strictEqual(doc.getElementsByTagName('dimension')[0].getAttribute('ref'), 'A1:D3');
    t.assert.strictEqual(doc.getElementsByTagName('rowBreaks').length, 0);
});

test('Paper width and height follow ST_PositiveUniversalMeasure (§22.9.2.12)', (t) => {
    const wb = new xl.Workbook();
    for (const v of ['10.5cm', '11in', '8mm', '12pt', '3pc', '2pi']) {
        t.assert.ok(wb.addWorksheet('ok', { pageSetup: { paperHeight: v, paperWidth: v } }), v);
    }
    for (const bad of ['1x5in', 'abc2cm', '5cmxyz', '.5in', '10', '10 cm']) {
        t.assert.throws(() => wb.addWorksheet('bad', { pageSetup: { paperHeight: bad } }), TypeError, bad);
    }
});
