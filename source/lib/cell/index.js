const deepmerge = require('deepmerge');
const Cell = require('./cell.js');
const Row = require('../row/row.js');
const Comment = require('../classes/comment');
const Style = require('../style/style.js');
const utils = require('../utils.js');
const util = require('util');
const formulas = require('../formula/index.js');
const compatibility = require('../compatibility.js');
const ThreadedComment = require('../classes/threadedComment.js');
const { randomUUID } = require('crypto');

/**
 * Removes characters that XML 1.0 does not allow. The valid characters are
 * #x9 | #xA | #xD | [#x20-#xD7FF] | [#xE000-#xFFFD] | [#x10000-#x10FFFF]
 */
function isValidXmlCodePoint(cp) {
    return cp === 0x9 || cp === 0xA || cp === 0xD ||
        (cp >= 0x20 && cp <= 0xD7FF) ||
        (cp >= 0xE000 && cp <= 0xFFFD) ||
        (cp >= 0x10000 && cp <= 0x10FFFF);
}

function removeInvalidXml(str) {
    return Array.from(str).filter((c) => isValidXmlCodePoint(c.codePointAt(0))).join('');
}

function stringSetter(val) {
    let logger = this.ws.wb.logger;

    if (typeof (val) !== 'string') {
        logger.warn('Value sent to String function of cells %s was not a string, it has type of %s',
            JSON.stringify(this.excelRefs),
            typeof (val));
        val = '';
    }
    val = removeInvalidXml(val);

    if (!this.merged) {
        this.cells.forEach((c) => {
            c.string(this.ws.wb.getStringIndex(val));
        });
    } else {
        let c = this.cells[0];
        c.string(this.ws.wb.getStringIndex(val));
    }
    return this;
}

function complexStringSetter(val) {
    if (!this.merged) {
        this.cells.forEach((c) => {
            c.string(this.ws.wb.getStringIndex(val));
        });
    } else {
        let c = this.cells[0];
        c.string(this.ws.wb.getStringIndex(val));
    }
    return this;
}

function numberSetter(val) {
    if (val === undefined || parseFloat(val) !== val) {
        throw new TypeError(util.format('Value sent to Number function of cells %s was not a number, it has type of %s and value of %s',
            JSON.stringify(this.excelRefs),
            typeof (val),
            val
        ));
    }
    val = parseFloat(val);

    if (!this.merged) {
        this.cells.forEach((c) => {
            c.number(val);
        });
    } else {
        var c = this.cells[0];
        c.number(val);
    }
    return this;
}

function booleanSetter(val) {
    if (val !== true && val !== false) {
        let valString = val.toString().toLowerCase();
        if (valString === "true") {
            val = true;
        } else if (valString === "false") {
            val = false;
        } else {
            throw new TypeError(util.format('Value sent to Bool function of cells %s was not a bool, it has type of %s and value of %s',
                JSON.stringify(this.excelRefs),
                typeof (val),
                val
            ));
        }
    }

    if (!this.merged) {
        this.cells.forEach((c) => {
            c.bool(val ? '1' : '0');
        });
    } else {
        var c = this.cells[0];
        c.bool(val ? '1' : '0');
    }
    return this;
}

function formulaSetter(val, options = {}) {
    if (typeof (val) !== 'string') {
        throw new TypeError(util.format('Value sent to Formula function of cells %s was not a string, it has type of %s', JSON.stringify(this.excelRefs), typeof (val)));
    }
    // Spill (dynamic array) formula: requested with { dynamic: true }, or detected in Office 365 workbooks
    let spill;
    if (options.dynamic === true) {
        compatibility.assertSupported(this.ws.wb, 'Formula.spill');
        spill = true;
    } else if (options.dynamic === false) {
        spill = false;
    } else {
        spill = this.ws.wb.compatibility === 'office365' && formulas.usesSpillFunction(val);
    }
    const refs = this.excelRefs.length > 1 ? `${this.excelRefs[0]}:${this.excelRefs[this.excelRefs.length - 1]}` : this.excelRefs[0];
    val = formulas.prepare(this.ws.wb, val, `${this.ws.name}!${refs}`);
    if (this.merged !== true) {
        this.cells.forEach((c) => {
            c.formula(val, spill);
        });
    } else {
        var c = this.cells[0];
        c.formula(val, spill);
    }

    return this;
}

function dateSetter(val) {
    let thisDate = new Date(val);
    if (isNaN(thisDate.getTime())) {
        throw new TypeError(util.format('Invalid date sent to date function of cells. %s could not be converted to a date.', val));
    }
    if (this.merged !== true) {
        this.cells.forEach((c) => {
            c.date(thisDate);
        });
    } else {
        var c = this.cells[0];
        c.date(thisDate);
    }
    const dtStyle = new Style(this.ws.wb, {
        numberFormat: '[$-409]' + this.ws.wb.opts.dateFormat
    });
    return styleSetter.bind(this)(dtStyle);
}

function styleSetter(val) {
    let thisStyle;
    if (val instanceof Style) {
        thisStyle = val.toObject();
    } else if (val instanceof Object) {
        thisStyle = val;
    } else {
        throw new TypeError(util.format('Parameter sent to Style function must be an instance of a Style or a style configuration object'));
    }

    let borderEdges = {};
    if (thisStyle.border && thisStyle.border.outline) {
        borderEdges.left = this.firstCol;
        borderEdges.right = this.lastCol;
        borderEdges.top = this.firstRow;
        borderEdges.bottom = this.lastRow;
    }

    this.cells.forEach((c) => {
        // With border.outline only the edges of the range get borders. Build a per-cell copy; never change thisStyle.
        let cellStyle = thisStyle;
        if (thisStyle.border && thisStyle.border.outline) {
            let thisCellsBorder = {};
            if (c.row === borderEdges.top && thisStyle.border.top) {
                thisCellsBorder.top = thisStyle.border.top;
            }
            if (c.row === borderEdges.bottom && thisStyle.border.bottom) {
                thisCellsBorder.bottom = thisStyle.border.bottom;
            }
            if (c.col === borderEdges.left && thisStyle.border.left) {
                thisCellsBorder.left = thisStyle.border.left;
            }
            if (c.col === borderEdges.right && thisStyle.border.right) {
                thisCellsBorder.right = thisStyle.border.right;
            }
            cellStyle = Object.assign({}, thisStyle, { border: thisCellsBorder });
        }

        if (c.s === 0) {
            let thisCellStyle = this.ws.wb.createStyle(cellStyle);
            c.style(thisCellStyle.ids.cellXfs);
        } else {
            let curStyle = this.ws.wb.styles[c.s];
            let newStyleOpts = deepmerge(curStyle.toObject(), cellStyle);
            let mergedStyle = this.ws.wb.createStyle(newStyleOpts);
            c.style(mergedStyle.ids.cellXfs);
        }
    });
    return this;
}

function hyperlinkSetter(url, displayStr, tooltip) {
    this.excelRefs.forEach((ref) => {
        displayStr = typeof displayStr === 'string' ? displayStr : url;
        this.ws.hyperlinkCollection.add({
            location: url,
            display: displayStr,
            tooltip: tooltip,
            ref: ref
        });
    });
    stringSetter.bind(this)(displayStr);
    return styleSetter.bind(this)({
        font: {
            color: 'Blue',
            underline: true
        }
    });
}

function commentSetter(comment, options) {
    const targets = this.merged !== true ? this.cells : [this.cells[0]];
    targets.forEach((c) => {
        if (this.ws.threadedComments[c.r]) {
            throw new TypeError(`Cell ${c.r} has a threaded comment; a cell has either a note or a threaded comment`);
        }
        this.ws.comments[c.r] = new Comment(c.r, comment, options);
    });
    return this;
}

function threadedCommentSetter(text, options = {}) {
    compatibility.assertSupported(this.ws.wb, 'Cell.threadedComment');
    const targets = this.merged !== true ? this.cells : [this.cells[0]];
    targets.forEach((c) => {
        const existing = this.ws.comments[c.r];
        if (existing && !existing.threaded) {
            throw new TypeError(`Cell ${c.r} has a note; a cell has either a note or a threaded comment`);
        }
        const tc = new ThreadedComment(c.r, text, options, this.ws.wb.author);
        // person id per author, created on first use (workbook-wide)
        tc.authors.forEach((a) => {
            if (!this.ws.wb.persons.has(a)) {
                this.ws.wb.persons.set(a, `{${randomUUID().toUpperCase()}}`);
            }
        });
        this.ws.threadedComments[c.r] = tc;
        // legacy note for older Excel, linked to the thread by its author tc={id}
        const note = new Comment(c.r, tc.legacyText);
        note.author = `tc=${tc.id}`;
        note.threaded = true;
        this.ws.comments[c.r] = note;
    });
    return this;
}

function mergeCells(cellBlock) {
    let excelRefs = cellBlock.excelRefs;
    if (excelRefs instanceof Array && excelRefs.length > 0) {
        excelRefs.sort(utils.sortCellRefs);

        let cellRange = excelRefs[0] + ':' + excelRefs[excelRefs.length - 1];
        let rangeCells = excelRefs;

        let okToMerge = true;
        cellBlock.ws.mergedCells.forEach((cr) => {
            // Check to see if currently merged cells contain cells in new merge request
            let curCells = utils.getAllCellsInExcelRange(cr);
            let intersection = utils.arrayIntersectSafe(rangeCells, curCells);
            if (intersection.length > 0) {
                okToMerge = false;
                cellBlock.ws.wb.logger.error(`Invalid Range for: ${cellRange}. Some cells in this range are already included in another merged cell range: ${cr}.`);
            }
        });
        if (okToMerge) {
            cellBlock.ws.mergedCells.push(cellRange);
        }
    } else {
        throw new TypeError(util.format('excelRefs variable sent to mergeCells function must be an array with length > 0'));
    }
}

/**
 * @class cellBlock
 */
class cellBlock {

    constructor() {
        this.ws;
        this.cells = [];
        this.excelRefs = [];
        this.merged = false;
    }

    get matrix() {
        let matrix = [];
        let tmpObj = {};
        this.cells.forEach((c) => {
            if (!tmpObj[c.row]) {
                tmpObj[c.row] = [];
            }
            tmpObj[c.row].push(c);
        });
        let rows = Object.keys(tmpObj);
        rows.forEach((r) => {
            tmpObj[r].sort((a, b) => {
                return a.col - b.col;
            });
            matrix.push(tmpObj[r]);
        });
        return matrix;
    }

    get firstRow() {
        let firstRow;
        this.cells.forEach((c) => {
            if (c.row < firstRow || firstRow === undefined) {
                firstRow = c.row;
            }
        });
        return firstRow;
    }

    get lastRow() {
        let lastRow;
        this.cells.forEach((c) => {
            if (c.row > lastRow || lastRow === undefined) {
                lastRow = c.row;
            }
        });
        return lastRow;
    }

    get firstCol() {
        let firstCol;
        this.cells.forEach((c) => {
            if (c.col < firstCol || firstCol === undefined) {
                firstCol = c.col;
            }
        });
        return firstCol;
    }

    get lastCol() {
        let lastCol;
        this.cells.forEach((c) => {
            if (c.col > lastCol || lastCol === undefined) {
                lastCol = c.col;
            }
        });
        return lastCol;
    }
}

/**
 * Module repesenting a Cell Accessor
 * @alias Worksheet.cell
 * @namespace
 * @func Worksheet.cell
 * @desc Access a range of cells in order to manipulate values
 * @param {Number} row1 Row of top left cell
 * @param {Number} col1 Column of top left cell
 * @param {Number} row2 Row of bottom right cell (optional)
 * @param {Number} col2 Column of bottom right cell (optional)
 * @param {Boolean} isMerged Merged the cell range into a single cell
 * @returns {cellBlock}
 */
function cellAccessor(row1, col1, row2, col2, isMerged) {
    let theseCells = new cellBlock();
    theseCells.ws = this;

    row2 = row2 ? row2 : row1;
    col2 = col2 ? col2 : col1;

    if (row2 > this.lastUsedRow) {
        this.lastUsedRow = row2;
    }

    if (col2 > this.lastUsedCol) {
        this.lastUsedCol = col2;
    }

    for (let r = row1; r <= row2; r++) {
        for (let c = col1; c <= col2; c++) {
            let ref = `${utils.getExcelAlpha(c)}${r}`;
            if (!this.cells[ref]) {
                this.cells[ref] = new Cell(r, c);
            }
            if (!this.rows[r]) {
                this.rows[r] = new Row(r, this);
            }
            if (this.rows[r].cellRefs.indexOf(ref) < 0) {
                this.rows[r].cellRefs.push(ref);
            }

            theseCells.cells.push(this.cells[ref]);
            theseCells.excelRefs.push(ref);
        }
    }
    if (isMerged) {
        theseCells.merged = true;
        mergeCells(theseCells);
    }

    return theseCells;
}

/**
 * @alias cellBlock.string
 * @func cellBlock.string
 * @param {String} val Value of String
 * @returns {cellBlock} Block of cells with attached methods
 */
cellBlock.prototype.string = function (val) {
    if (val instanceof Array) {
        return complexStringSetter.bind(this)(val);
    } else {
        return stringSetter.bind(this)(val);
    }
};

/**
 * @alias cellBlock.style
 * @func cellBlock.style
 * @param {Object} style One of a Style instance or an object with Style parameters
 * @returns {cellBlock} Block of cells with attached methods
 */
cellBlock.prototype.style = styleSetter;

/**
 * @alias cellBlock.number
 * @func cellBlock.number
 * @param {Number} val Value of Number
 * @returns {cellBlock} Block of cells with attached methods
 */
cellBlock.prototype.number = numberSetter;

/**
 * @alias cellBlock.bool
 * @func cellBlock.bool
 * @param {Boolean} val Value of Boolean
 * @returns {cellBlock} Block of cells with attached methods
 */
cellBlock.prototype.bool = booleanSetter;

/**
 * @alias cellBlock.formula
 * @func cellBlock.formula
 * @param {String} val Excel style formula as string
 * @param {Object} options
 * @param {Boolean} options.dynamic true: write as a spill (dynamic array) formula (Office 365 only).
 * false: never. Not set: detected in Office 365 workbooks from functions such as FILTER, SORT, UNIQUE
 * @returns {cellBlock} Block of cells with attached methods
 */
cellBlock.prototype.formula = formulaSetter;

/**
 * @alias cellBlock.date
 * @func cellBlock.date
 * @param {Date} val Value of Date
 * @returns {cellBlock} Block of cells with attached methods
 */
cellBlock.prototype.date = dateSetter;

/**
 * @alias cellBlock.link
 * @func cellBlock.link
 * @param {String} url Value of Hyperlink URL
 * @param {String} displayStr Value of String representation of URL
 * @param {String} tooltip Value of text to display as hover
 * @returns {cellBlock} Block of cells with attached methods
 */
cellBlock.prototype.link = hyperlinkSetter;

cellBlock.prototype.comment = commentSetter;

/**
 * @alias cellBlock.image
 * @func cellBlock.image
 * @desc Image placed in the cell (Office 365). Older Excel shows #VALUE!.
 * @param {Object} opts { path | image (Buffer), altText }
 * @returns {cellBlock} Block of cells with attached methods
 */
cellBlock.prototype.image = function (opts) {
    compatibility.assertSupported(this.ws.wb, 'Cell.image');
    const index = this.ws.wb.richImages.add(opts);
    (this.merged !== true ? this.cells : [this.cells[0]]).forEach((c) => c.richValue(index));
    return this;
};

/**
 * @alias cellBlock.checkbox
 * @func cellBlock.checkbox
 * @desc Checkbox in the cell (Office 365). The cell holds TRUE or FALSE; older Excel shows that value.
 * @param {Boolean} checked
 * @returns {cellBlock} Block of cells with attached methods
 */
cellBlock.prototype.checkbox = function (checked) {
    compatibility.assertSupported(this.ws.wb, 'Cell.checkbox');
    if (typeof checked !== 'boolean') {
        throw new TypeError('cell.checkbox() needs true or false');
    }
    booleanSetter.bind(this)(checked);
    return styleSetter.bind(this)({ checkbox: true });
};

/**
 * @alias cellBlock.note
 * @func cellBlock.note
 * @desc Same as cellBlock.comment. Office 365 calls these "Notes"; its "Comments" are threaded comments.
 */
cellBlock.prototype.note = commentSetter;

/**
 * @alias cellBlock.threadedComment
 * @func cellBlock.threadedComment
 * @desc Threaded comment (Office 365 "Comments") with optional replies. Older Excel shows it as a note.
 * @param {String} text
 * @param {Object} options { author, date, resolved, replies: [{ text, author, date }] }
 * @returns {cellBlock} Block of cells with attached methods
 */
cellBlock.prototype.threadedComment = threadedCommentSetter;

module.exports = cellAccessor;