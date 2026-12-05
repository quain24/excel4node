'use strict';
// Usage: node producers/build.js <scenario> <output.xlsx>
// Builds one scenario with the excel4node package installed in this folder (see tools/prepare.sh).
const fs = require('fs');
const xl = require('excel4node');
const scenarios = require('./scenarios');

const [name, out] = process.argv.slice(2);
if (!scenarios[name] || !out) {
  console.error(`usage: build.js <${Object.keys(scenarios).join('|')}> <out.xlsx>`);
  process.exit(2);
}
// A scenario returns a Workbook, or the { ok, buffer, error } result of writeToBuffer()
Promise.resolve(scenarios[name](xl))
  .then((r) => (r instanceof xl.Workbook ? r.writeToBuffer() : r))
  .then((r) => {
    if (!r || !r.ok) {
      throw (r && r.error) || new Error(`scenario ${name} returned no result`);
    }
    fs.writeFileSync(out, r.buffer);
  })
  .catch((e) => {
    console.error(e && e.stack ? e.stack : e);
    process.exit(1);
  });
