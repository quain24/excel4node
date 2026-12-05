const test = require('node:test');
const xl = require('../source/index');
const { readParts, xml } = require('./helpers/xlsx.js');

// B1: threaded comments (Office 365 "Comments"). Each thread also gets a legacy note for older Excel.

const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}\}$/;
const list = (doc, tag) => Array.from({ length: doc.getElementsByTagName(tag).length }, (_, i) => doc.getElementsByTagName(tag)[i]);

test('office365: thread with replies, persons and a legacy note for older Excel', async (t) => {
    const wb = new xl.Workbook({ compatibility: 'office365' });
    const ws = wb.addWorksheet('S');
    ws.cell(1, 1).string('x').threadedComment('Hello', { author: 'Ann', date: new Date('2024-01-02T03:04:05Z'), replies: [{ text: 'Reply', author: 'Bob' }] });
    ws.cell(2, 1).threadedComment('Second', { author: 'Ann', resolved: true });
    const parts = await readParts(await wb.writeToBuffer());

    const persons = list(xml(parts, 'xl/persons/person.xml'), 'person');
    t.assert.deepStrictEqual(persons.map((p) => [p.getAttribute('displayName'), p.getAttribute('userId'), p.getAttribute('providerId')]),
        [['Ann', 'Ann', 'None'], ['Bob', 'Bob', 'None']]);
    persons.forEach((p) => t.assert.match(p.getAttribute('id'), GUID));
    const personId = Object.fromEntries(persons.map((p) => [p.getAttribute('displayName'), p.getAttribute('id')]));

    const comments = list(xml(parts, 'xl/threadedComments/threadedComment1.xml'), 'threadedComment');
    t.assert.strictEqual(comments.length, 3);
    const [root, reply, second] = comments;
    comments.forEach((c) => t.assert.match(c.getAttribute('id'), GUID));
    t.assert.deepStrictEqual([root.getAttribute('ref'), root.getAttribute('personId'), root.getAttribute('parentId'), root.getAttribute('dT'), root.textContent],
        ['A1', personId.Ann, null, '2024-01-02T03:04:05.000Z', 'Hello']);
    t.assert.deepStrictEqual([reply.getAttribute('ref'), reply.getAttribute('personId'), reply.getAttribute('parentId'), reply.textContent],
        ['A1', personId.Bob, root.getAttribute('id'), 'Reply']);
    t.assert.deepStrictEqual([second.getAttribute('ref'), second.getAttribute('done')], ['A2', '1']);

    // legacy note: author tc={thread id}, text starts with [Threaded comment] and holds the thread
    const legacy = xml(parts, 'xl/comments1.xml');
    const authors = list(legacy, 'author').map((a) => a.textContent);
    const a1 = list(legacy, 'comment').find((c) => c.getAttribute('ref') === 'A1');
    t.assert.strictEqual(authors[Number(a1.getAttribute('authorId'))], `tc=${root.getAttribute('id')}`);
    t.assert.match(a1.textContent, /^\[Threaded comment\][\s\S]*Comment:\s+Hello[\s\S]*Reply:\s+Reply/);
    t.assert.match(await ws.generateCommentsVmlXML(), /<x:Row>0<\/x:Row>/);

    const ct = list(xml(parts, '[Content_Types].xml'), 'Override').map((o) => `${o.getAttribute('PartName')} ${o.getAttribute('ContentType')}`);
    t.assert.ok(ct.includes('/xl/threadedComments/threadedComment1.xml application/vnd.ms-excel.threadedcomments+xml'));
    t.assert.ok(ct.includes('/xl/persons/person.xml application/vnd.ms-excel.person+xml'));
    const sheetRels = list(xml(parts, 'xl/worksheets/_rels/sheet1.xml.rels'), 'Relationship').map((r) => `${r.getAttribute('Type')} ${r.getAttribute('Target')}`);
    t.assert.ok(sheetRels.includes('http://schemas.microsoft.com/office/2017/10/relationships/threadedComment ../threadedComments/threadedComment1.xml'));
    const wbRels = list(xml(parts, 'xl/_rels/workbook.xml.rels'), 'Relationship').map((r) => `${r.getAttribute('Type')} ${r.getAttribute('Target')}`);
    t.assert.ok(wbRels.includes('http://schemas.microsoft.com/office/2017/10/relationships/person persons/person.xml'));
});

test('threaded comments: default author is the workbook author; notes keep working next to threads', async (t) => {
    const wb = new xl.Workbook({ compatibility: 'office365', author: 'Owner' });
    const ws = wb.addWorksheet('S');
    ws.cell(1, 1).threadedComment('Hi');
    ws.cell(1, 2).note('a plain note');
    const parts = await readParts(await wb.writeToBuffer());
    t.assert.deepStrictEqual(list(xml(parts, 'xl/persons/person.xml'), 'person').map((p) => p.getAttribute('displayName')), ['Owner']);
    const legacy = xml(parts, 'xl/comments1.xml');
    const authors = list(legacy, 'author').map((a) => a.textContent);
    const b1 = list(legacy, 'comment').find((c) => c.getAttribute('ref') === 'B1');
    t.assert.strictEqual(authors[Number(b1.getAttribute('authorId'))], 'Owner');
    t.assert.strictEqual(b1.textContent, 'a plain note');
});

test('threaded comments: legacy error, one of note or thread per cell, invalid input', (t) => {
    t.assert.throws(() => new xl.Workbook().addWorksheet('S').cell(1, 1).threadedComment('x'),
        (e) => e instanceof xl.WorkbookError && e.code === 'E4N_COMPATIBILITY');
    const ws = new xl.Workbook({ compatibility: 'office365' }).addWorksheet('S');
    ws.cell(1, 1).note('note');
    t.assert.throws(() => ws.cell(1, 1).threadedComment('thread'), TypeError);
    ws.cell(2, 1).threadedComment('thread');
    t.assert.throws(() => ws.cell(2, 1).note('note'), TypeError);
    t.assert.throws(() => ws.cell(3, 1).threadedComment(''), TypeError);
    t.assert.throws(() => ws.cell(3, 1).threadedComment('x', { replies: [{ author: 'A' }] }), TypeError);
    t.assert.throws(() => ws.cell(3, 1).threadedComment('x', { date: 'soon' }), TypeError);
});
