const test = require('node:test');
const fs = require('fs');
const os = require('os');
const path = require('path');
const http = require('http');
const xl = require('../source/index');

// Result pattern: writeToBuffer() and write() resolve { ok: true, ... } or { ok: false, error } and never reject.
// Errors are xl.WorkbookError with message, code, fileName (when known) and cause.

const silent = { warn: () => {}, error: () => {} };
const boom = () => new TypeError('boom');

function workbook({ failing = false, logger = silent } = {}) {
    const wb = new xl.Workbook({ logger });
    const ws = wb.addWorksheet('s');
    ws.cell(1, 1).string('x');
    if (failing) {
        const cause = boom();
        ws.cells.A1.addToXMLele = () => {
            throw cause;
        };
        wb.cause = cause;
    }
    return wb;
}

const tmp = (name) => path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'e4n-')), name);
const missingDir = (name) => path.join(os.tmpdir(), 'no-such-dir-e4n', name);

test('writeToBuffer resolves { ok: true, buffer } with an xlsx package', async (t) => {
    const result = await workbook().writeToBuffer();
    t.assert.strictEqual(result.ok, true);
    t.assert.ok(Buffer.isBuffer(result.buffer));
    t.assert.strictEqual(result.buffer.subarray(0, 2).toString(), 'PK');
});

test('writeToBuffer resolves { ok: false, error } when generation fails', async (t) => {
    const wb = workbook({ failing: true });
    const result = await wb.writeToBuffer();
    t.assert.strictEqual(result.ok, false);
    t.assert.ok(result.error instanceof xl.WorkbookError);
    t.assert.ok(result.error instanceof Error);
    t.assert.strictEqual(result.error.code, 'E4N_GENERATE');
    t.assert.strictEqual(result.error.cause, wb.cause);
    t.assert.match(result.error.message, /Could not generate workbook: boom/);
    t.assert.strictEqual(result.buffer, undefined);
});

test('write(fileName) resolves { ok: true, fileName, stats } and writes the file', async (t) => {
    const file = tmp('ok.xlsx');
    const result = await workbook().write(file);
    t.assert.strictEqual(result.ok, true);
    t.assert.strictEqual(result.fileName, file);
    t.assert.strictEqual(result.stats.size, fs.statSync(file).size);
});

test('write(fileName, callback) calls back (null, stats) and resolves the same result', async (t) => {
    const file = tmp('cb.xlsx');
    let args;
    const called = new Promise((resolve) => {
        args = resolve;
    });
    const result = await workbook().write(file, (...a) => args(a));
    const [err, stats] = await called;
    t.assert.strictEqual(err, null);
    t.assert.strictEqual(stats.size, fs.statSync(file).size);
    t.assert.deepStrictEqual(result, { ok: true, fileName: file, stats: result.stats });
});

test('write(fileName, callback): file errors are WorkbookError E4N_WRITE with the file name and cause', async (t) => {
    const file = missingDir('out.xlsx');
    let done;
    const called = new Promise((resolve) => {
        done = resolve;
    });
    const result = await workbook().write(file, (err) => done(err));
    const err = await called;
    t.assert.ok(err instanceof xl.WorkbookError);
    t.assert.strictEqual(err.code, 'E4N_WRITE');
    t.assert.strictEqual(err.fileName, file);
    t.assert.strictEqual(err.cause.code, 'ENOENT');
    t.assert.match(err.message, new RegExp(`Could not write file ${file.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}`));
    t.assert.deepStrictEqual(result, { ok: false, error: err });
});

test('write(fileName, callback): generation errors are WorkbookError E4N_GENERATE', async (t) => {
    const wb = workbook({ failing: true });
    let done;
    const called = new Promise((resolve) => {
        done = resolve;
    });
    const result = await wb.write(tmp('gen.xlsx'), (err) => done(err));
    const err = await called;
    t.assert.strictEqual(err.code, 'E4N_GENERATE');
    t.assert.strictEqual(err.cause, wb.cause);
    t.assert.strictEqual(result.error, err);
});

test('write(fileName) without a handler also logs the error (the result may be ignored)', async (t) => {
    const logged = [];
    const wb = workbook({ logger: { warn: () => {}, error: (m) => logged.push(String(m)) } });
    const result = await wb.write(missingDir('x.xlsx'));
    t.assert.strictEqual(result.ok, false);
    t.assert.strictEqual(result.error.code, 'E4N_WRITE');
    t.assert.strictEqual(logged.length, 1);
    t.assert.match(logged[0], /ENOENT/);
});

test('write(fileName, unknownObject) resolves an E4N_HANDLER error', async (t) => {
    const result = await workbook().write('x.xlsx', {});
    t.assert.strictEqual(result.ok, false);
    t.assert.strictEqual(result.error.code, 'E4N_HANDLER');
});

test('write(fileName, httpResponse) resolves a result and sends 200 or 500', async (t) => {
    const results = {};
    const server = http.createServer((req, res) => {
        const wb = workbook({ failing: req.url === '/fail' });
        wb.write('Report.xlsx', res).then((r) => {
            results[req.url] = r;
        });
    });
    await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
    const base = `http://127.0.0.1:${server.address().port}`;
    try {
        const ok = await fetch(`${base}/ok`);
        t.assert.strictEqual(ok.status, 200);
        t.assert.strictEqual(ok.headers.get('content-type'), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        t.assert.match(ok.headers.get('content-disposition'), /^attachment; filename="Report\.xlsx"/);
        const zip = await require('jszip').loadAsync(Buffer.from(await ok.arrayBuffer()));
        t.assert.ok(zip.file('xl/workbook.xml'), 'response body is an xlsx package');
        const fail = await fetch(`${base}/fail`);
        t.assert.strictEqual(fail.status, 500);
        t.assert.strictEqual(await fail.text(), '500 Server Error');
    } finally {
        server.close();
    }
    t.assert.deepStrictEqual(results['/ok'], { ok: true, fileName: 'Report.xlsx' });
    t.assert.strictEqual(results['/fail'].ok, false);
    t.assert.strictEqual(results['/fail'].error.code, 'E4N_GENERATE');
});
