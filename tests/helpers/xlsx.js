// Test helpers: read parts of a generated .xlsx buffer as DOM documents.
const JSZip = require('jszip');
const { DOMParser } = require('@xmldom/xmldom');

// Accepts a Buffer or the { ok, buffer, error } result of Workbook.writeToBuffer()
async function readParts(bufferOrResult) {
    let buffer = bufferOrResult;
    if (!Buffer.isBuffer(bufferOrResult)) {
        if (!bufferOrResult.ok) {
            throw bufferOrResult.error;
        }
        buffer = bufferOrResult.buffer;
    }
    const zip = await JSZip.loadAsync(buffer);
    const parts = {};
    for (const name of Object.keys(zip.files)) {
        if (!zip.files[name].dir) {
            parts[name] = await zip.files[name].async('nodebuffer');
        }
    }
    return parts;
}

function xml(parts, name) {
    if (!parts[name]) {
        throw new Error(`part ${name} not found in package: ${Object.keys(parts).join(', ')}`);
    }
    return new DOMParser().parseFromString(parts[name].toString('utf8'), 'text/xml');
}

function childNames(element) {
    const names = [];
    for (let n = element.firstChild; n; n = n.nextSibling) {
        if (n.nodeType === 1) {
            names.push(n.localName || n.nodeName);
        }
    }
    return names;
}

module.exports = { readParts, xml, childNames };
