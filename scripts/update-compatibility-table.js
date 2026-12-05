// Writes the compatibility table from source/lib/compatibility.js into README.md (between the markers).
const fs = require('fs');
const path = require('path');
const { markdownTable } = require('../source/lib/compatibility.js');

const file = path.resolve(__dirname, '../README.md');
const readme = fs.readFileSync(file, 'utf8');
const start = '<!-- compatibility:start -->';
const end = '<!-- compatibility:end -->';
const a = readme.indexOf(start);
const b = readme.indexOf(end);
if (a < 0 || b < a) {
    throw new Error('README.md has no compatibility markers');
}
fs.writeFileSync(file, `${readme.slice(0, a + start.length)}\n${markdownTable()}\n${readme.slice(b)}`);
console.log('README.md compatibility table updated');
