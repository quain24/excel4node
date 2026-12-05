const xmlbuilder = require('xmlbuilder');
const utils = require('../utils.js');
const types = require('../types/index.js');
const CTMarker = require('../classes/ctMarker.js');

const TYPES = ['column', 'bar', 'line', 'pie', 'scatter', 'area'];
// allowed grouping per type (first = default); ST_BarGrouping / ST_Grouping
const GROUPINGS = {
    column: ['clustered', 'stacked', 'percentStacked'],
    bar: ['clustered', 'stacked', 'percentStacked'],
    line: ['standard', 'stacked', 'percentStacked'],
    area: ['standard', 'stacked', 'percentStacked'],
    pie: [],
    scatter: [],
};
const LEGEND = { right: 'r', left: 'l', top: 't', bottom: 'b', none: null };

const fail = (why) => {
    throw new TypeError(`addChart: ${why}`);
};
const quoteSheet = (name) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, '\'\'')}'`);

/**
 * 'B2:B4', 'S!B2:B4', "'My Sheet'!$B$2:$B$4" or 'B1' -> { sheet, r1, c1, r2, c2, formula: "S!$B$2:$B$4" }
 */
function parseRef(ref, ws) {
    const m = /^(?:(?:'((?:[^']|'')+)'|([^!'"]+))!)?\$?([A-Za-z]{1,3})\$?([0-9]+)(?::\$?([A-Za-z]{1,3})\$?([0-9]+))?$/.exec(String(ref).replace(/^=/, ''));
    if (!m) {
        fail(`${JSON.stringify(ref)} is not a cell range such as B2:B10 or Sheet1!B2:B10`);
    }
    const sheet = m[1] !== undefined ? m[1].replace(/''/g, '\'') : (m[2] !== undefined ? m[2] : ws.name);
    const a = utils.getExcelRowCol(m[3] + m[4]);
    const b = m[5] ? utils.getExcelRowCol(m[5] + m[6]) : a;
    const r = { sheet, r1: Math.min(a.row, b.row), c1: Math.min(a.col, b.col), r2: Math.max(a.row, b.row), c2: Math.max(a.col, b.col) };
    const abs = (row, col) => `$${utils.getExcelAlpha(col)}$${row}`;
    r.formula = `${quoteSheet(sheet)}!${abs(r.r1, r.c1)}` + (r.r1 === r.r2 && r.c1 === r.c2 ? '' : `:${abs(r.r2, r.c2)}`);
    return r;
}

/**
 * Values of a range for the chart cache, or null when a value is not known at write time (formula, other workbook).
 */
function cachedValues(range, wb) {
    const ws = wb.sheets.find((s) => s.name === range.sheet);
    if (!ws) {
        return null;
    }
    const out = [];
    for (let r = range.r1; r <= range.r2; r++) {
        for (let c = range.c1; c <= range.c2; c++) {
            const cell = ws.cells[utils.getExcelCellRef(r, c)];
            if (!cell || (cell.v === null && cell.f === null)) {
                out.push(null);
            } else if (cell.f !== null) {
                return null;
            } else if (cell.t === 's') {
                const s = wb.sharedStrings[cell.v];
                out.push(Array.isArray(s) ? s.map((run) => (typeof run === 'string' ? run : run.value || '')).join('') : s);
            } else {
                out.push(Number(cell.v));
            }
        }
    }
    return out;
}

class Chart { // DrawingML chart (§21.2) in a twoCellAnchor of the sheet drawing
    /**
     * @param {Worksheet} ws
     * @param {Number} id Workbook-wide chart number
     * @param {Object} opts See Worksheet.addChart
     */
    constructor(ws, id, opts = {}) {
        this.kind = 'chart';
        this.ws = ws;
        this.id = id;
        this.rId = `rIdChart${id}`;
        if (TYPES.indexOf(opts.type) < 0) {
            fail(`type must be one of ${TYPES.join(', ')}`);
        }
        this.type = opts.type;
        const groupings = GROUPINGS[this.type];
        if (opts.grouping !== undefined && groupings.indexOf(opts.grouping) < 0) {
            fail(`grouping for ${this.type} charts must be one of ${groupings.join(', ') || '(none)'}`);
        }
        this.grouping = opts.grouping !== undefined ? opts.grouping : groupings[0];
        this.title = opts.title;
        this.xTitle = opts.xAxis && opts.xAxis.title;
        this.yTitle = opts.yAxis && opts.yAxis.title;
        const legend = opts.legend === undefined ? 'right' : opts.legend;
        if (!Object.prototype.hasOwnProperty.call(LEGEND, legend)) {
            fail(`legend must be one of ${Object.keys(LEGEND).join(', ')}`);
        }
        this.legend = LEGEND[legend];
        if (!Array.isArray(opts.series) || opts.series.length === 0) {
            fail('series must be a non-empty array');
        }
        this.series = opts.series.map((s, i) => {
            if (!s || s.values === undefined) {
                fail(`series ${i + 1} needs values`);
            }
            return {
                name: s.name === undefined ? undefined : (String(s.name).startsWith('=') ? parseRef(s.name, ws) : String(s.name)),
                categories: s.categories !== undefined ? parseRef(s.categories, ws) : undefined,
                values: parseRef(s.values, ws),
                color: s.color !== undefined ? types.excelColor.getColor(s.color).slice(2) : undefined,
            };
        });
        const pos = opts.position || {};
        if (!pos.from || typeof pos.from.col !== 'number' || typeof pos.from.row !== 'number') {
            fail('position.from { col, row } is required');
        }
        const to = pos.to || { col: pos.from.col + 8, row: pos.from.row + 15 };
        this.from = new CTMarker(pos.from.col - 1, pos.from.colOff, pos.from.row - 1, pos.from.rowOff);
        this.to = new CTMarker(to.col - 1, to.colOff, to.row - 1, to.rowOff);
    }

    get partName() {
        return `xl/charts/chart${this.id}.xml`;
    }

    /** Anchor with a graphic frame that points to the chart part (drawing XML, not streamed) */
    addToXMLele(ele) {
        const anchor = ele.ele('xdr:twoCellAnchor');
        [['xdr:from', this.from], ['xdr:to', this.to]].forEach(([tag, m]) => {
            const e = anchor.ele(tag);
            e.ele('xdr:col').text(m.col);
            e.ele('xdr:colOff').text(m.colOff);
            e.ele('xdr:row').text(m.row);
            e.ele('xdr:rowOff').text(m.rowOff);
        });
        const frame = anchor.ele('xdr:graphicFrame').att('macro', '');
        const nv = frame.ele('xdr:nvGraphicFramePr');
        nv.ele('xdr:cNvPr').att('id', 1000000 + this.id).att('name', `Chart ${this.id}`);
        nv.ele('xdr:cNvGraphicFramePr');
        const xfrm = frame.ele('xdr:xfrm');
        xfrm.ele('a:off').att('x', 0).att('y', 0);
        xfrm.ele('a:ext').att('cx', 0).att('cy', 0);
        frame.ele('a:graphic').ele('a:graphicData').att('uri', 'http://schemas.openxmlformats.org/drawingml/2006/chart')
            .ele('c:chart')
            .att('xmlns:c', 'http://schemas.openxmlformats.org/drawingml/2006/chart')
            .att('xmlns:r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            .att('r:id', this.rId);
        anchor.ele('xdr:clientData');
    }

    toXML() {
        const wb = this.ws.wb;
        const xml = xmlbuilder.create('c:chartSpace', { 'version': '1.0', 'encoding': 'UTF-8', 'standalone': true, 'allowSurrogateChars': true })
            .att('xmlns:c', 'http://schemas.openxmlformats.org/drawingml/2006/chart')
            .att('xmlns:a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
            .att('xmlns:r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships');
        xml.ele('c:lang').att('val', 'en-US');
        const chart = xml.ele('c:chart');
        if (this.title !== undefined) {
            addTitle(chart, this.title);
        }
        const plot = chart.ele('c:plotArea');
        plot.ele('c:layout');
        const axIds = [50010000 + this.id * 10 + 1, 50010000 + this.id * 10 + 2];
        const line = this.type === 'line' || this.type === 'scatter';

        const tag = { column: 'c:barChart', bar: 'c:barChart', line: 'c:lineChart', area: 'c:areaChart', pie: 'c:pieChart', scatter: 'c:scatterChart' }[this.type];
        const group = plot.ele(tag);
        if (this.type === 'column' || this.type === 'bar') {
            group.ele('c:barDir').att('val', this.type === 'bar' ? 'bar' : 'col');
        }
        if (this.type === 'scatter') {
            group.ele('c:scatterStyle').att('val', 'lineMarker');
        }
        if (this.grouping !== undefined) {
            group.ele('c:grouping').att('val', this.grouping);
        }
        if (this.type === 'pie') {
            group.ele('c:varyColors').att('val', 1);
        }
        this.series.forEach((s, i) => {
            const ser = group.ele('c:ser');
            ser.ele('c:idx').att('val', i);
            ser.ele('c:order').att('val', i);
            if (s.name !== undefined) {
                const tx = ser.ele('c:tx');
                if (typeof s.name === 'string') {
                    tx.ele('c:v').text(s.name);
                } else {
                    addRef(tx, 'c:strRef', s.name, cachedValues(s.name, wb), false);
                }
            }
            if (s.color !== undefined) {
                const fill = line ? ser.ele('c:spPr').ele('a:ln').ele('a:solidFill') : ser.ele('c:spPr').ele('a:solidFill');
                fill.ele('a:srgbClr').att('val', s.color);
            }
            if (this.type === 'scatter') {
                if (s.categories !== undefined) {
                    addRef(ser.ele('c:xVal'), 'c:numRef', s.categories, cachedValues(s.categories, wb), true);
                }
                addRef(ser.ele('c:yVal'), 'c:numRef', s.values, cachedValues(s.values, wb), true);
            } else {
                if (s.categories !== undefined) {
                    const cats = cachedValues(s.categories, wb);
                    const numeric = cats !== null && cats.every((v) => v === null || typeof v === 'number');
                    addRef(ser.ele('c:cat'), numeric ? 'c:numRef' : 'c:strRef', s.categories, cats, numeric);
                }
                addRef(ser.ele('c:val'), 'c:numRef', s.values, cachedValues(s.values, wb), true);
            }
        });
        if ((this.type === 'column' || this.type === 'bar') && this.grouping !== 'clustered') {
            group.ele('c:overlap').att('val', 100); // stacked bars sit on top of each other
        }
        if (this.type === 'line') {
            group.ele('c:marker').att('val', 1);
        }
        if (this.type === 'pie') {
            group.ele('c:firstSliceAng').att('val', 0);
        } else {
            axIds.forEach((id) => group.ele('c:axId').att('val', id));
            const horizontal = this.type === 'bar';
            const xPos = horizontal ? 'l' : 'b';
            const yPos = horizontal ? 'b' : 'l';
            if (this.type === 'scatter') {
                addValAx(plot, axIds[0], axIds[1], xPos, this.xTitle, 'midCat', false);
                addValAx(plot, axIds[1], axIds[0], yPos, this.yTitle, 'midCat', true);
            } else {
                addCatAx(plot, axIds[0], axIds[1], xPos, this.xTitle);
                addValAx(plot, axIds[1], axIds[0], yPos, this.yTitle, 'between', true);
            }
        }
        if (this.legend !== null) {
            const legend = chart.ele('c:legend');
            legend.ele('c:legendPos').att('val', this.legend);
            legend.ele('c:layout');
        }
        chart.ele('c:plotVisOnly').att('val', 1);
        return xml.doc().end();
    }
}

function addTitle(parent, text) {
    const title = parent.ele('c:title');
    const p = title.ele('c:tx').ele('c:rich');
    p.ele('a:bodyPr');
    p.ele('a:lstStyle');
    const para = p.ele('a:p');
    para.ele('a:pPr').ele('a:defRPr');
    const run = para.ele('a:r');
    run.ele('a:rPr').att('lang', 'en-US');
    run.ele('a:t').text(String(text));
    title.ele('c:layout');
}

function addRef(parent, refTag, range, values, numeric) {
    const ref = parent.ele(refTag);
    ref.ele('c:f').text(range.formula);
    if (values === null) {
        return;
    }
    const cache = ref.ele(numeric ? 'c:numCache' : 'c:strCache');
    if (numeric) {
        cache.ele('c:formatCode').text('General');
    }
    cache.ele('c:ptCount').att('val', values.length);
    values.forEach((v, i) => {
        if (v !== null && (!numeric || typeof v === 'number')) {
            cache.ele('c:pt').att('idx', i).ele('c:v').text(String(v));
        }
    });
}

function addCatAx(plot, id, cross, pos, title) {
    const ax = plot.ele('c:catAx');
    ax.ele('c:axId').att('val', id);
    ax.ele('c:scaling').ele('c:orientation').att('val', 'minMax');
    ax.ele('c:axPos').att('val', pos);
    if (title !== undefined) {
        addTitle(ax, title);
    }
    ax.ele('c:tickLblPos').att('val', 'nextTo');
    ax.ele('c:crossAx').att('val', cross);
    ax.ele('c:crosses').att('val', 'autoZero');
    ax.ele('c:auto').att('val', 1);
    ax.ele('c:lblAlgn').att('val', 'ctr');
    ax.ele('c:lblOffset').att('val', 100);
}

function addValAx(plot, id, cross, pos, title, crossBetween, gridlines) {
    const ax = plot.ele('c:valAx');
    ax.ele('c:axId').att('val', id);
    ax.ele('c:scaling').ele('c:orientation').att('val', 'minMax');
    ax.ele('c:axPos').att('val', pos);
    if (gridlines) {
        ax.ele('c:majorGridlines');
    }
    if (title !== undefined) {
        addTitle(ax, title);
    }
    ax.ele('c:numFmt').att('formatCode', 'General').att('sourceLinked', 1);
    ax.ele('c:tickLblPos').att('val', 'nextTo');
    ax.ele('c:crossAx').att('val', cross);
    ax.ele('c:crosses').att('val', 'autoZero');
    ax.ele('c:crossBetween').att('val', crossBetween);
}

module.exports = Chart;
