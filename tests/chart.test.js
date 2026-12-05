const test = require('node:test');
const path = require('path');
const xl = require('../source/index');
const { readParts, xml } = require('./helpers/xlsx.js');

// B3: charts (DrawingML charts, §21.2). Work in every Excel version.

const list = (doc, tag) => Array.from({ length: doc.getElementsByTagName(tag).length }, (_, i) => doc.getElementsByTagName(tag)[i]);
const val = (el, tag) => (el.getElementsByTagName(tag)[0] || { getAttribute: () => null }).getAttribute('val');
const text = (el, tag) => list(el, tag).map((e) => e.textContent);

function dataSheet(wbOpts = {}) {
    const wb = new xl.Workbook(wbOpts);
    const ws = wb.addWorksheet('S');
    ws.cell(1, 2).string('Sales');
    ws.cell(1, 3).string('Costs');
    [['Jan', 10, 4], ['Feb', 20, 8], ['Mar', 30, 9]].forEach((r, i) => {
        ws.cell(i + 2, 1).string(r[0]);
        ws.cell(i + 2, 2).number(r[1]);
        ws.cell(i + 2, 3).number(r[2]);
    });
    return { wb, ws };
}

test('column chart: title, series with references and cached values, axes, legend, drawing anchor', async (t) => {
    const { wb, ws } = dataSheet();
    t.assert.strictEqual(ws.addChart({
        type: 'column', title: 'Monthly', legend: 'bottom', xAxis: { title: 'Month' }, yAxis: { title: 'Amount' },
        series: [{ name: '=S!$B$1', categories: 'A2:A4', values: 'B2:B4' }, { name: 'Costs', categories: 'A2:A4', values: 'S!C2:C4', color: '#FF0000' }],
        position: { from: { col: 5, row: 2 }, to: { col: 12, row: 17 } },
    }), ws);
    const parts = await readParts(await wb.writeToBuffer());
    const chart = xml(parts, 'xl/charts/chart1.xml');
    t.assert.deepStrictEqual(text(chart.getElementsByTagName('c:title')[0], 'a:t'), ['Monthly']);
    const bar = chart.getElementsByTagName('c:barChart')[0];
    t.assert.deepStrictEqual([val(bar, 'c:barDir'), val(bar, 'c:grouping')], ['col', 'clustered']);
    const series = list(bar, 'c:ser');
    t.assert.strictEqual(series.length, 2);
    t.assert.deepStrictEqual(text(series[0], 'c:f'), ['S!$B$1', 'S!$A$2:$A$4', 'S!$B$2:$B$4']);
    t.assert.deepStrictEqual(text(series[0].getElementsByTagName('c:cat')[0], 'c:v'), ['Jan', 'Feb', 'Mar'], 'category cache');
    t.assert.deepStrictEqual(text(series[0].getElementsByTagName('c:val')[0], 'c:v'), ['10', '20', '30'], 'value cache');
    t.assert.deepStrictEqual(text(series[0].getElementsByTagName('c:tx')[0], 'c:v'), ['Sales'], 'name cache');
    t.assert.deepStrictEqual(text(series[1].getElementsByTagName('c:tx')[0], 'c:v'), ['Costs'], 'literal name');
    t.assert.strictEqual(series[1].getElementsByTagName('c:tx')[0].getElementsByTagName('c:f').length, 0);
    t.assert.strictEqual(series[1].getElementsByTagName('a:srgbClr')[0].getAttribute('val'), 'FF0000');
    const catAx = chart.getElementsByTagName('c:catAx')[0];
    const valAx = chart.getElementsByTagName('c:valAx')[0];
    t.assert.deepStrictEqual([val(catAx, 'c:axPos'), text(catAx, 'a:t')[0], val(valAx, 'c:axPos'), text(valAx, 'a:t')[0]], ['b', 'Month', 'l', 'Amount']);
    t.assert.deepStrictEqual(list(bar, 'c:axId').map((a) => a.getAttribute('val')), [val(catAx, 'c:axId'), val(valAx, 'c:axId')]);
    t.assert.strictEqual(val(chart.getElementsByTagName('c:legend')[0], 'c:legendPos'), 'b');

    const drawing = xml(parts, 'xl/drawings/drawing1.xml');
    const anchor = drawing.getElementsByTagName('xdr:twoCellAnchor')[0];
    const marker = (tag) => ['xdr:col', 'xdr:row'].map((n) => anchor.getElementsByTagName(tag)[0].getElementsByTagName(n)[0].textContent);
    t.assert.deepStrictEqual([marker('xdr:from'), marker('xdr:to')], [['4', '1'], ['11', '16']]);
    const rid = anchor.getElementsByTagName('c:chart')[0].getAttribute('r:id');
    const rels = list(xml(parts, 'xl/drawings/_rels/drawing1.xml.rels'), 'Relationship');
    const rel = rels.find((r) => r.getAttribute('Id') === rid);
    t.assert.deepStrictEqual([rel.getAttribute('Type'), rel.getAttribute('Target')], ['http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart', '../charts/chart1.xml']);
    const ct = list(xml(parts, '[Content_Types].xml'), 'Override').map((o) => `${o.getAttribute('PartName')} ${o.getAttribute('ContentType')}`);
    t.assert.ok(ct.includes('/xl/charts/chart1.xml application/vnd.openxmlformats-officedocument.drawingml.chart+xml'));
    t.assert.ok(ct.includes('/xl/drawings/drawing1.xml application/vnd.openxmlformats-officedocument.drawing+xml'));
});

test('chart types: bar, line, area, pie, scatter; stacked grouping', async (t) => {
    const { wb, ws } = dataSheet();
    const s = [{ name: 'Sales', categories: 'A2:A4', values: 'B2:B4' }];
    ws.addChart({ type: 'bar', series: s, grouping: 'stacked', position: { from: { col: 5, row: 1 } } });
    ws.addChart({ type: 'line', series: s, position: { from: { col: 5, row: 20 } } });
    ws.addChart({ type: 'area', series: s, grouping: 'percentStacked', position: { from: { col: 5, row: 40 } } });
    ws.addChart({ type: 'pie', series: s, position: { from: { col: 15, row: 1 } } });
    ws.addChart({ type: 'scatter', series: [{ name: 'XY', categories: 'B2:B4', values: 'C2:C4' }], position: { from: { col: 15, row: 20 } } });
    const parts = await readParts(await wb.writeToBuffer());
    const chart = (n) => xml(parts, `xl/charts/chart${n}.xml`);
    const bar = chart(1).getElementsByTagName('c:barChart')[0];
    t.assert.deepStrictEqual([val(bar, 'c:barDir'), val(bar, 'c:grouping'), val(bar, 'c:overlap')], ['bar', 'stacked', '100']);
    t.assert.deepStrictEqual([val(chart(1).getElementsByTagName('c:catAx')[0], 'c:axPos'), val(chart(1).getElementsByTagName('c:valAx')[0], 'c:axPos')], ['l', 'b']);
    const line = chart(2).getElementsByTagName('c:lineChart')[0];
    t.assert.deepStrictEqual([val(line, 'c:grouping'), val(line.getElementsByTagName('c:ser')[0], 'c:marker')], ['standard', null]);
    t.assert.strictEqual(val(chart(3).getElementsByTagName('c:areaChart')[0], 'c:grouping'), 'percentStacked');
    const pie = chart(4).getElementsByTagName('c:pieChart')[0];
    t.assert.strictEqual(val(pie, 'c:varyColors'), '1');
    t.assert.strictEqual(chart(4).getElementsByTagName('c:catAx').length + chart(4).getElementsByTagName('c:valAx').length, 0, 'pie has no axes');
    const scatter = chart(5).getElementsByTagName('c:scatterChart')[0];
    t.assert.strictEqual(val(scatter, 'c:scatterStyle'), 'lineMarker');
    t.assert.deepStrictEqual(text(scatter.getElementsByTagName('c:xVal')[0], 'c:f'), ['S!$B$2:$B$4']);
    t.assert.deepStrictEqual(text(scatter.getElementsByTagName('c:yVal')[0], 'c:f'), ['S!$C$2:$C$4']);
    t.assert.strictEqual(chart(5).getElementsByTagName('c:valAx').length, 2, 'scatter has two value axes');
    t.assert.strictEqual(list(xml(parts, 'xl/drawings/drawing1.xml'), 'xdr:graphicFrame').length, 5);
});

test('charts and images share one drawing; relationship ids stay unique; no cache for formulas', async (t) => {
    const { wb, ws } = dataSheet();
    ws.cell(5, 2).formula('SUM(B2:B4)');
    ws.addImage({ path: path.resolve(__dirname, '../sampleFiles/logo.png'), type: 'picture', position: { type: 'oneCellAnchor', from: { col: 8, colOff: 0, row: 1, rowOff: 0 } } });
    ws.addChart({ type: 'column', series: [{ categories: 'A2:A5', values: 'B2:B5' }], position: { from: { col: 5, row: 5 } } });
    const parts = await readParts(await wb.writeToBuffer());
    const drawing = xml(parts, 'xl/drawings/drawing1.xml');
    const used = [...list(drawing, 'a:blip').map((b) => b.getAttribute('r:embed')), ...list(drawing, 'c:chart').map((c) => c.getAttribute('r:id'))];
    const ids = list(xml(parts, 'xl/drawings/_rels/drawing1.xml.rels'), 'Relationship').map((r) => r.getAttribute('Id'));
    t.assert.deepStrictEqual(used.slice().sort(), ids.slice().sort());
    t.assert.strictEqual(new Set(ids).size, 2);
    const ser = xml(parts, 'xl/charts/chart1.xml').getElementsByTagName('c:ser')[0];
    t.assert.strictEqual(ser.getElementsByTagName('c:numCache').length, 0, 'values include a formula: no cache');
    t.assert.strictEqual(ser.getElementsByTagName('c:tx').length, 0, 'no name given');
});

test('charts: invalid options are rejected; legacy workbooks can use charts', (t) => {
    const { ws } = dataSheet();
    const s = [{ values: 'B2:B4' }];
    for (const bad of [{ type: 'radar', series: s }, { type: 'column', series: [] }, { type: 'column', series: [{ name: 'x' }] },
        { type: 'column', series: [{ values: 'nonsense' }] }, { type: 'column', series: s, grouping: 'stacked-ish' },
        { type: 'pie', series: s, grouping: 'stacked' }, { type: 'column', series: s, legend: 'middle' }]) {
        t.assert.throws(() => ws.addChart(Object.assign({ position: { from: { col: 5, row: 1 } } }, bad)), TypeError, JSON.stringify(bad));
    }
    t.assert.throws(() => ws.addChart({ type: 'column', series: s }), TypeError, 'position.from is required');
    t.assert.strictEqual(xl.compatibility.supports('Worksheet.addChart', 'legacy'), true);
});
