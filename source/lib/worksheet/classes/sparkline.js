const CTColor = require('../../style/classes/ctColor.js');

const TYPES = { line: undefined, column: 'column', winLoss: 'stacked' };
const EMPTY = ['gap', 'zero', 'span'];
const FLAGS = ['markers', 'high', 'low', 'first', 'last', 'negative'];
// Excel's default sparkline colours (style 1): theme colours with tints
const DEFAULT_COLORS = [
    ['colorSeries', { theme: 4, tint: '-0.499984740745262' }],
    ['colorNegative', { theme: 5 }],
    ['colorAxis', { rgb: 'FF000000' }],
    ['colorMarkers', { theme: 4, tint: '-0.499984740745262' }],
    ['colorFirst', { theme: 4, tint: '0.39997558519241921' }],
    ['colorLast', { theme: 4, tint: '0.39997558519241921' }],
    ['colorHigh', { theme: 4 }],
    ['colorLow', { theme: 4 }],
];
// option name -> colour element
const COLOR_OPTIONS = { color: 'colorSeries', negativeColor: 'colorNegative', axisColor: 'colorAxis', markersColor: 'colorMarkers',
    firstColor: 'colorFirst', lastColor: 'colorLast', highColor: 'colorHigh', lowColor: 'colorLow' };

const fail = (why) => {
    throw new TypeError(`addSparkline: ${why}`);
};
const quoteSheet = (name) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, '\'\'')}'`);

class Sparkline { // x14:sparklineGroup with one x14:sparkline ([MS-XLSX] 2.6.89)
    /**
     * @param {Worksheet} ws
     * @param {Object} opts { location, range, type, markers, high, low, first, last, negative, displayEmptyCellsAs, color, ... }
     */
    constructor(ws, opts = {}) {
        if (typeof opts.location !== 'string' || !/^[A-Za-z]{1,3}[0-9]+$/.test(opts.location)) {
            fail('location must be a single cell, e.g. F1');
        }
        if (typeof opts.range !== 'string' || opts.range === '') {
            fail('range is required, e.g. A1:D1 or Sheet1!A1:D1');
        }
        this.location = opts.location.toUpperCase();
        // a range without a sheet name refers to this sheet
        this.range = opts.range.indexOf('!') >= 0 ? opts.range : `${quoteSheet(ws.name)}!${opts.range}`;
        const type = opts.type === undefined ? 'line' : opts.type;
        if (!Object.prototype.hasOwnProperty.call(TYPES, type)) {
            fail(`type must be one of ${Object.keys(TYPES).join(', ')}`);
        }
        this.type = TYPES[type];
        this.displayEmptyCellsAs = opts.displayEmptyCellsAs === undefined ? 'gap' : opts.displayEmptyCellsAs;
        if (EMPTY.indexOf(this.displayEmptyCellsAs) < 0) {
            fail(`displayEmptyCellsAs must be one of ${EMPTY.join(', ')}`);
        }
        FLAGS.forEach((f) => {
            if (opts[f] !== undefined && typeof opts[f] !== 'boolean') {
                fail(`${f} must be true or false`);
            }
            this[f] = opts[f] === true;
        });
        this.colors = DEFAULT_COLORS.map(([tag, value]) => [tag, value]);
        Object.keys(COLOR_OPTIONS).forEach((opt) => {
            if (opts[opt] !== undefined) {
                const c = new CTColor(opts[opt]);
                const i = this.colors.findIndex(([tag]) => tag === COLOR_OPTIONS[opt]);
                this.colors[i] = [COLOR_OPTIONS[opt], { [c.type]: c.xmlValue }];
            }
        });
    }

    // streamed XML: close every element with up()
    addToXMLele(groups) {
        const g = groups.ele('x14:sparklineGroup');
        this.type !== undefined ? g.att('type', this.type) : null;
        g.att('displayEmptyCellsAs', this.displayEmptyCellsAs);
        FLAGS.forEach((f) => (this[f] ? g.att(f, 1) : null));
        this.colors.forEach(([tag, value]) => {
            const c = g.ele(`x14:${tag}`);
            Object.keys(value).forEach((k) => c.att(k, value[k]));
            c.up();
        });
        g.ele('x14:sparklines').ele('x14:sparkline')
            .ele('xm:f').text(this.range).up()
            .ele('xm:sqref').text(this.location).up()
            .up()
            .up();
        g.up();
    }
}

/**
 * Worksheet extension with all sparklines (written last-added first, like Excel)
 */
Sparkline.addGroupsToXMLele = (extLst, sparklines) => {
    if (sparklines.length === 0) {
        return;
    }
    const ext = extLst.ele('ext')
        .att('xmlns:x14', 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main')
        .att('uri', '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}');
    const groups = ext.ele('x14:sparklineGroups').att('xmlns:xm', 'http://schemas.microsoft.com/office/excel/2006/main');
    sparklines.slice().reverse().forEach((s) => s.addToXMLele(groups));
    groups.up();
    ext.up();
};

module.exports = Sparkline;
