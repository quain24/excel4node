/*
 * Compatibility registry: for every public function, does it work in older Excel and in Office 365?
 *
 *   legacy     the Excel 2007 file format, opens in every Excel version (the default)
 *   office365  Office 365 features enabled; files may lose those features in older Excel
 *
 * The registry is the single source for the checks in the code (assertSupported) and for the
 * table in README.md (npm run docs:compatibility). A test keeps both in sync.
 */
const WorkbookError = require('./errors.js');

const MODES = Object.freeze(['legacy', 'office365']);

// id: { api, legacy, office365, notes }
const ENTRIES = [
    ['xl.getExcelRowCol', 'xl.getExcelRowCol(ref)', true, ''],
    ['xl.getExcelAlpha', 'xl.getExcelAlpha(column)', true, ''],
    ['xl.getExcelCellRef', 'xl.getExcelCellRef(row, column)', true, ''],
    ['xl.getExcelTS', 'xl.getExcelTS(date)', true, ''],

    ['Workbook.options', 'new xl.Workbook(options)', true, 'Includes document properties (title, subject, company, ...).'],
    ['Workbook.addWorksheet', 'wb.addWorksheet(name, options)', true, ''],
    ['Workbook.createStyle', 'wb.createStyle(options)', true, 'Fills: pattern or gradient. Colours can be theme colours (\'accent 1\', ...) for fonts, fills, borders and rich text.'],
    ['Workbook.setSelectedTab', 'wb.setSelectedTab(id)', true, ''],
    ['Workbook.addDefinedName', 'wb.addDefinedName(name, refersTo, options)', true, 'Named ranges and named formulas.'],
    ['Workbook.write', 'wb.write(fileName, handler)', true, ''],
    ['Workbook.writeToBuffer', 'wb.writeToBuffer()', true, ''],

    ['Worksheet.options', 'worksheet options (margins, page setup, protection, ...)', true, ''],
    ['Protection.passwordHash', 'password hash for sheetProtection / workbookProtection (hashAlgorithm)', true,
        'Default: legacy 16-bit hash in legacy workbooks, SHA-512 in Office 365 workbooks. hashAlgorithm: \'SHA-512\' can be chosen in legacy workbooks too.'],
    ['Worksheet.cell', 'ws.cell(row, col, [row2, col2, merged])', true, ''],
    ['Worksheet.row', 'ws.row(row)', true, ''],
    ['Worksheet.column', 'ws.column(col)', true, ''],
    ['Worksheet.addImage', 'ws.addImage(options)', true, ''],
    ['Worksheet.addChart', 'ws.addChart(options)', true, 'Column, bar, line, pie, scatter and area charts.'],
    ['Worksheet.addDataValidation', 'ws.addDataValidation(options)', true, ''],
    ['Worksheet.addConditionalFormattingRule', 'ws.addConditionalFormattingRule(ref, options)', true,
        'Types: expression, cellIs, containsText, notContainsText, beginsWith, endsWith, containsBlanks, notContainsBlanks, containsErrors, notContainsErrors, top10, aboveAverage, duplicateValues, uniqueValues, colorScale, dataBar, iconSet.'],
    ['ConditionalFormatting.dataBarExtended', 'data bar options negativeColor, borderColor, axisColor, solid', false,
        'Office 365 only; a legacy workbook throws E4N_COMPATIBILITY. Plain data bars work everywhere.'],
    ['Worksheet.addTable', 'ws.addTable(options)', true, 'Tables with styles, totals row and calculated columns ([@Column]).'],
    ['Worksheet.addSparkline', 'ws.addSparkline(options)', false, 'Office 365 only (an Excel 2010 extension); a legacy workbook throws E4N_COMPATIBILITY.'],
    ['Worksheet.addPageBreak', 'ws.addPageBreak(type, position)', true, ''],
    ['Worksheet.setPrintArea', 'ws.setPrintArea(startRow, startCol, endRow, endCol)', true, ''],

    ['Cell.string', 'cell.string(text or rich text)', true, ''],
    ['Cell.number', 'cell.number(value)', true, ''],
    ['Cell.bool', 'cell.bool(value)', true, ''],
    ['Cell.date', 'cell.date(value)', true, ''],
    ['Cell.formula', 'cell.formula(formula)', true, ''],
    ['Formula.newerFunctions', 'newer functions in formulas (XLOOKUP, IFS, CONCAT, TEXTJOIN, ...)', false,
        'Functions added after Excel 2007. Office 365: stored with their _xlfn. prefix. Legacy: written as given and a warning is logged; older Excel shows #NAME?.'],
    ['Formula.spill', 'spill formulas: cell.formula(f, { dynamic: true }), or FILTER, SORT, UNIQUE, SEQUENCE, ...', false,
        'Office 365: detected automatically; { dynamic: false } turns detection off. Legacy: written as normal formulas; { dynamic: true } throws E4N_COMPATIBILITY.'],
    ['Cell.link', 'cell.link(url, text, tooltip)', true, 'A url starting with # links inside the workbook, e.g. \'#Sheet2!A1\'.'],
    ['Cell.style', 'cell.style(style)', true, ''],
    ['Cell.comment', 'cell.comment(text, options)', true, 'Shown as a "Note" in Office 365.'],
    ['Cell.note', 'cell.note(text, options)', true, 'Same as cell.comment(). Office 365 calls these "Notes".'],
    ['Cell.checkbox', 'cell.checkbox(checked)', false, 'Office 365 only. The cell holds TRUE/FALSE, which older Excel shows as text.'],
    ['Cell.threadedComment', 'cell.threadedComment(text, options)', false, 'Office 365 "Comments" with replies. Older Excel shows the thread as a note.'],
    ['Cell.image', 'cell.image(options)', false, 'Image placed in the cell. Office 365 only; older Excel shows #VALUE!.'],

    ['Row.setHeight', 'row.setHeight(height)', true, ''],
    ['Row.hide', 'row.hide()', true, ''],
    ['Row.group', 'row.group(level, collapsed)', true, ''],
    ['Row.filter', 'row.filter(options)', true, ''],
    ['Row.freeze', 'row.freeze(scrollTo)', true, ''],
    ['Column.setWidth', 'column.setWidth(width)', true, ''],
    ['Column.hide', 'column.hide()', true, ''],
    ['Column.group', 'column.group(level, collapsed)', true, ''],
    ['Column.freeze', 'column.freeze(scrollTo)', true, ''],
];

const FEATURES = Object.freeze(Object.fromEntries(ENTRIES.map(([id, api, legacy, notes]) =>
    [id, Object.freeze({ api, legacy, office365: true, notes })])));

function validateMode(mode) {
    if (MODES.indexOf(mode) < 0) {
        throw new TypeError(`compatibility must be one of ${MODES.join(', ')}; got ${JSON.stringify(mode)}`);
    }
    return mode;
}

function feature(id) {
    if (!Object.prototype.hasOwnProperty.call(FEATURES, id)) {
        throw new TypeError(`Unknown feature ${JSON.stringify(id)}`);
    }
    return FEATURES[id];
}

/**
 * @param {String} id Feature id, e.g. 'Cell.formula'
 * @param {String} mode 'legacy' or 'office365'
 * @returns {Boolean}
 */
function supports(id, mode) {
    validateMode(mode);
    return feature(id)[mode];
}

/**
 * Throws a WorkbookError (code E4N_COMPATIBILITY) if the workbook's compatibility mode does not support the feature.
 */
function assertSupported(wb, id) {
    if (!supports(id, wb.compatibility)) {
        throw new WorkbookError(`${feature(id).api} needs Office 365. Create the workbook with { compatibility: 'office365' }.`,
            { code: 'E4N_COMPATIBILITY' });
    }
}

function markdownTable() {
    const rows = Object.entries(FEATURES).map(([, f]) =>
        `| \`${f.api}\` | ${f.legacy ? 'yes' : 'no'} | ${f.office365 ? 'yes' : 'no'} | ${f.notes} |`);
    return ['| Function | Older Excel (legacy) | Office 365 | Notes |', '|---|---|---|---|', ...rows].join('\n');
}

module.exports = { MODES, FEATURES, validateMode, supports, assertSupported, markdownTable };
