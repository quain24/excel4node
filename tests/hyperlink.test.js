const test = require('node:test');
let xl = require('../source/index');

test('Create Hyperlink', (t) => {
    let wb = new xl.Workbook();
    let ws = wb.addWorksheet('test');
    ws.cell(1, 1).link('http://iamnater.com', 'iAmNater', 'iAmNater.com');
    t.assert.ok(ws.hyperlinkCollection.links[0].location === 'http://iamnater.com', 'Link location set correctly');
    t.assert.ok(ws.hyperlinkCollection.links[0].display === 'iAmNater', 'Link display set correctly');
    t.assert.ok(ws.hyperlinkCollection.links[0].tooltip === 'iAmNater.com', 'Link tooltip set correctly');
    t.assert.ok(typeof ws.hyperlinkCollection.links[0].id === 'number', 'ID correctly set');
    t.assert.ok(ws.hyperlinkCollection.links[0].rId === 'rId' + ws.hyperlinkCollection.links[0].id, 'Link Ref ID set correctly');
});
test('Hyperlink XML uses only attributes defined by CT_Hyperlink (§18.3.1.47) and an external relationship', async (t) => {
    const { DOMParser } = require('@xmldom/xmldom');
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('test');
    ws.cell(1, 1).link('https://example.com/a?b=1', 'Example', 'tip');
    const doc = new DOMParser().parseFromString(await ws.generateXML(), 'text/xml');
    const link = doc.getElementsByTagName('hyperlink')[0];
    const allowed = ['ref', 'r:id', 'location', 'tooltip', 'display'];
    for (let i = 0; i < link.attributes.length; i++) {
        t.assert.ok(allowed.includes(link.attributes[i].name), `attribute ${link.attributes[i].name} is allowed on hyperlink`);
    }
    t.assert.strictEqual(link.getAttribute('ref'), 'A1');
    t.assert.strictEqual(link.getAttribute('display'), 'Example');
    t.assert.strictEqual(link.getAttribute('tooltip'), 'tip');

    const rels = new DOMParser().parseFromString(await ws.generateRelsXML(), 'text/xml');
    const rel = [...Array.from({ length: rels.getElementsByTagName('Relationship').length }, (_, i) => rels.getElementsByTagName('Relationship')[i])]
        .find((r) => r.getAttribute('Id') === link.getAttribute('r:id'));
    t.assert.ok(rel, 'r:id resolves to a relationship');
    t.assert.strictEqual(rel.getAttribute('Target'), 'https://example.com/a?b=1');
    t.assert.strictEqual(rel.getAttribute('TargetMode'), 'External');
});

test('Internal links (#Sheet!Cell) use the location attribute and need no relationship; web links still resolve', async (t) => {
    const { readParts, xml } = require('./helpers/xlsx.js');
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('Main');
    wb.addWorksheet('My Sheet');
    ws.cell(1, 1).link('https://one.example', 'one');
    ws.cell(2, 1).link("#'My Sheet'!B2", 'jump', 'go to My Sheet');
    ws.cell(3, 1).link('https://two.example', 'two');
    const parts = await readParts(await wb.writeToBuffer());
    const links = xml(parts, 'xl/worksheets/sheet1.xml').getElementsByTagName('hyperlink');
    const rels = xml(parts, 'xl/worksheets/_rels/sheet1.xml.rels').getElementsByTagName('Relationship');
    const targets = {};
    for (let i = 0; i < rels.length; i++) {
        targets[rels[i].getAttribute('Id')] = rels[i].getAttribute('Target');
    }
    const out = {};
    for (let i = 0; i < links.length; i++) {
        const l = links[i];
        out[l.getAttribute('ref')] = { target: targets[l.getAttribute('r:id')] || null, location: l.getAttribute('location'), display: l.getAttribute('display'), tooltip: l.getAttribute('tooltip') };
    }
    t.assert.deepStrictEqual(out, {
        A1: { target: 'https://one.example', location: null, display: 'one', tooltip: 'https://one.example' },
        A2: { target: null, location: "'My Sheet'!B2", display: 'jump', tooltip: 'go to My Sheet' },
        A3: { target: 'https://two.example', location: null, display: 'two', tooltip: 'https://two.example' },
    });
    t.assert.strictEqual(rels.length, 2, 'only web links have relationships');
});
