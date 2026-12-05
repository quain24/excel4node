/*
 * Metadata part (xl/metadata.xml), Office 365 only. Same structure as Excel / XlsxWriter write.
 *   XLDAPR      spill (dynamic array) formulas: cells with cm="1" -> cellMetadata
 *   XLRICHVALUE images in cells: cells with vm="n" -> valueMetadata entry n -> rich value n-1
 * When both are used, the metadata types are numbered 1 (XLDAPR) and 2 (XLRICHVALUE).
 */
const XLDAPR_TYPE = '<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" ' +
    'splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>';
const XLRICHVALUE_TYPE = '<metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" ' +
    'splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>';

/**
 * @param {Boolean} spill spill formulas are used
 * @param {Number} richValues number of rich values (images in cells)
 * @returns {String} metadata XML
 */
function metadataXML(spill, richValues) {
    const types = [];
    spill ? types.push(XLDAPR_TYPE) : null;
    richValues > 0 ? types.push(XLRICHVALUE_TYPE) : null;
    const spillType = 1;
    const richType = spill ? 2 : 1;
    let xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
        (spill ? ' xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"' : '') +
        (richValues > 0 ? ' xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"' : '') + '>' +
        `<metadataTypes count="${types.length}">${types.join('')}</metadataTypes>`;
    if (spill) {
        xml += '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">' +
            '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>';
    }
    if (richValues > 0) {
        xml += `<futureMetadata name="XLRICHVALUE" count="${richValues}">` +
            Array.from({ length: richValues }, (_, i) => `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="${i}"/></ext></extLst></bk>`).join('') +
            '</futureMetadata>';
    }
    if (spill) {
        xml += `<cellMetadata count="1"><bk><rc t="${spillType}" v="0"/></bk></cellMetadata>`;
    }
    if (richValues > 0) {
        xml += `<valueMetadata count="${richValues}">` +
            Array.from({ length: richValues }, (_, i) => `<bk><rc t="${richType}" v="${i}"/></bk>`).join('') + '</valueMetadata>';
    }
    return xml + '</metadata>';
}

/**
 * @returns {Boolean} true if any cell holds a spill formula
 */
function usesSpillFormulas(wb) {
    return wb.sheets.some((ws) => Object.keys(ws.cells).some((ref) => ws.cells[ref].f !== null && ws.cells[ref].spill === true));
}

// Spill-only metadata, kept for callers that need the fixed text
const METADATA_XML = metadataXML(true, 0);

module.exports = { METADATA_XML, metadataXML, usesSpillFormulas };
