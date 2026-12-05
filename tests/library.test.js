const test = require('node:test');
let xl = require('../source/index');

test('Test library functions', (t) => {
    t.assert.strictEqual(xl.getExcelRowCol('A1').row, 1, 'Returned correct row from ref lookup');
    t.assert.strictEqual(xl.getExcelRowCol('C10').row, 10, 'Returned correct row from ref lookup');
    t.assert.strictEqual(xl.getExcelRowCol('AA14').row, 14, 'Returned correct row from ref lookup');
    t.assert.strictEqual(xl.getExcelRowCol('ABA999').row, 999, 'Returned correct row from ref lookup');
    t.assert.strictEqual(xl.getExcelRowCol('A1').col, 1, 'Returned correct column from ref lookup');
    t.assert.strictEqual(xl.getExcelRowCol('AA1').col, 27, 'Returned correct column from ref lookup');
    t.assert.strictEqual(xl.getExcelRowCol('ZA1').col, 677, 'Returned correct column from ref lookup');
    t.assert.strictEqual(xl.getExcelRowCol('ABA1').col, 729, 'Returned correct column from ref lookup');

    t.assert.strictEqual(xl.getExcelAlpha(1), 'A', 'Returned correct column alpha');
    t.assert.strictEqual(xl.getExcelAlpha(27), 'AA', 'Returned correct column alpha');
    t.assert.strictEqual(xl.getExcelAlpha(677), 'ZA', 'Returned correct column alpha');
    t.assert.strictEqual(xl.getExcelAlpha(729), 'ABA', 'Returned correct column alpha');

    t.assert.strictEqual(xl.getExcelCellRef(1, 1), 'A1', 'Returned correct excel cell reference');
    t.assert.strictEqual(xl.getExcelCellRef(10, 3), 'C10', 'Returned correct excel cell reference');
    t.assert.strictEqual(xl.getExcelCellRef(14, 27), 'AA14', 'Returned correct excel cell reference');
    t.assert.strictEqual(xl.getExcelCellRef(999, 729), 'ABA999', 'Returned correct excel cell reference');

    /**
     * Tests as defined in §18.17.4.3 of ECMA-376, Second Edition, Part 1 - Fundamentals And Markup Language Reference
     * The serial value 3687.42076389... represents 1910-02-03T10:05:54Z
     * The serial value 1.50000000... represents 1900-01-01T12:00:00Z
     * The serial value 2958465.99998843... represents 9999-12-31T23:59:59Z
     */
    t.assert.strictEqual(xl.getExcelTS(new Date('1910-02-03T10:05:54Z')), 3687.42076389, 'Correctly translated date 1910-02-03T10:05:54Z');
    t.assert.strictEqual(xl.getExcelTS(new Date('1900-01-01T12:00:00Z')), 1.50000000, 'Correctly translated date 1900-01-01T12:00:00Z');
    t.assert.strictEqual(xl.getExcelTS(new Date('9999-12-31T23:59:59Z')), 2958465.99998843, 'Correctly translated date 9999-12-31T23:59:59Z');

    /**
     * getExcelTS should handle dates within 2 days of daylight savings change (2020-03-08 for example)
     */
    t.assert.strictEqual(xl.getExcelTS(new Date('2020-03-05T15:38:00Z')), 43895.65138889, 'Correctly translated date 2020-03-01T15:38:00Z');
    t.assert.strictEqual(xl.getExcelTS(new Date('2020-03-06T15:38:00Z')), 43896.65138889, 'Correctly translated date 2020-03-06T15:38:00Z');

    /**
     * Tests as defined in §18.17.4.1 of ECMA-376, Second Edition, Part 1 - Fundamentals And Markup Language Reference
     * The serial value 2.00000000... represents 1900-01-01
     * The serial value 3687.00000000... represents 1910-02-03
     * The serial value 38749.00000000... represents 2006-02-01
     * The serial value 2958465.00000000... represents 9999-12-31
     */
    t.assert.strictEqual(xl.getExcelTS(new Date('1900-01-01T00:00:00Z')), 1, 'Correctly translated 1900-01-01');
    t.assert.strictEqual(xl.getExcelTS(new Date('1910-02-03T00:00:00Z')), 3687, 'Correctly translated 1910-02-03');
    t.assert.strictEqual(xl.getExcelTS(new Date('2006-02-01T00:00:00Z')), 38749, 'Correctly translated 2006-02-01');
    t.assert.strictEqual(xl.getExcelTS(new Date('9999-12-31T00:00:00Z')), 2958465, 'Correctly translated 9999-12-31');

    t.assert.strictEqual(xl.getExcelTS(new Date('2017-06-01T00:00:00.000Z')), 42887, 'Correctly translated 2017-06-01');
    t.assert.strictEqual(xl.getExcelTS(new Date('2017-06-01T23:59:59.999Z')), 42887.99999999, 'Correctly translated date 2017-06-01T23:59:59Z');

});

test('Type exports referenced in the README are defined', (t) => {
    const names = ['PaperSize', 'CellComment', 'PrintError', 'PageOrder', 'Orientation', 'Pane', 'PaneState',
        'HorizontalAlignment', 'VerticalAlignment', 'BorderStyle', 'PresetColorVal', 'PatternType', 'PositiveUniversalMeasure'];
    for (const n of names) {
        t.assert.strictEqual(typeof xl[n], 'object', `xl.${n} is exported`);
    }
    t.assert.strictEqual(xl.CellComment.validate('atEnd'), true, 'CellComment is the ST_CellComments type (§18.18.5)');
});
