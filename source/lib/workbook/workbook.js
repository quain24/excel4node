const deepmerge = require('deepmerge');
const fs = require('fs');
const Worksheet = require('../worksheet');
const Style = require('../style');
const Border = require('../style/classes/border.js');
const Fill = require('../style/classes/fill.js');
const DXFCollection = require('./dxfCollection.js');
const MediaCollection = require('./mediaCollection.js');
const DefinedNameCollection = require('../classes/definedNameCollection.js');
const builder = require('./builder.js');
const http = require('http');
const SimpleLogger = require('../logger');
const RichImages = require('./richImages.js');
const WorkbookError = require('../errors.js');
const utils = require('../utils.js');
const compatibility = require('../compatibility.js');
const formulas = require('../formula/index.js');

/* Available options for Workbook
{
    jszip : {
        compression : 'DEFLATE'
    },
    defaultFont : {
        size : 12,
        family : 'Calibri',
        color : 'FFFFFFFF'
    }
}
*/
// Default Options for Workbook
let workbookDefaultOpts = {
    jszip: {
        compression: 'DEFLATE'
    },
    defaultFont: {
        'color': 'FF000000',
        'name': 'Calibri',
        'size': 12,
        'family': 'roman'
    },
    dateFormat: 'm/d/yy',
    compatibility: 'legacy'
};


const PROPERTY_NAMES = ['title', 'subject', 'keywords', 'description', 'category', 'company', 'manager'];

// Document properties shown in Excel's File > Info (core.xml; company and manager in app.xml)
function validateProperties(props = {}) {
    Object.keys(props).forEach((k) => {
        if (PROPERTY_NAMES.indexOf(k) < 0) {
            throw new TypeError(`Unknown document property ${JSON.stringify(k)}. Use one of ${PROPERTY_NAMES.join(', ')}`);
        }
        if (typeof props[k] !== 'string') {
            throw new TypeError(`Document property ${k} must be a string`);
        }
    });
    return Object.assign({}, props);
}

// Protects the workbook structure (sheets cannot be added, moved, renamed) and/or windows
function validateWorkbookProtection(p) {
    if (p === undefined) {
        return;
    }
    const allowed = ['lockStructure', 'lockWindows', 'password', 'hashAlgorithm'];
    Object.keys(p).forEach((k) => {
        if (allowed.indexOf(k) < 0) {
            throw new TypeError(`Unknown workbookProtection option ${JSON.stringify(k)}. Use one of ${allowed.join(', ')}`);
        }
    });
    ['lockStructure', 'lockWindows'].forEach((k) => {
        if (p[k] !== undefined && typeof p[k] !== 'boolean') {
            throw new TypeError(`workbookProtection.${k} must be true or false`);
        }
    });
    if (p.password !== undefined && typeof p.password !== 'string') {
        throw new TypeError('workbookProtection.password must be a string');
    }
    if (p.hashAlgorithm !== undefined && utils.HASH_ALGORITHMS.indexOf(p.hashAlgorithm) < 0) {
        throw new TypeError('workbookProtection.hashAlgorithm must be legacy or SHA-512');
    }
}

class Workbook {

    /**
     * @class Workbook
     * @param {Object} opts Workbook settings
     * @param {Object} opts.jszip
     * @param {String} opts.jszip.compression JSZip compression type. defaults to 'DEFLATE'
     * @param {Object} opts.defaultFont
     * @param {String} opts.defaultFont.color HEX value of default font color. defaults to #000000
     * @param {String} opts.defaultFont.name Font name. defaults to Calibri
     * @param {Number} opts.defaultFont.size Font size. defaults to 12
     * @param {String} opts.defaultFont.family Font family. defaults to roman
     * @param {String} opts.dataFormat Specifies the format for dates in the Workbook. defaults to 'm/d/yy'
     * @param {Number} opts.workbookView.activeTab Specifies an unsignedInt that contains the index to the active sheet in this book view.
     * @param {Boolean} opts.workbookView.autoFilterDateGrouping Specifies a boolean value that indicates whether to group dates when presenting the user with filtering options in the user interface.
     * @param {Number} opts.workbookView.firstSheet Specifies the index to the first sheet in this book view.
     * @param {Boolean} opts.workbookView.minimized Specifies a boolean value that indicates whether the workbook window is minimized.
     * @param {Boolean} opts.workbookView.showHorizontalScroll Specifies a boolean value that indicates whether to display the horizontal scroll bar in the user interface.
     * @param {Boolean} opts.workbookView.showSheetTabs Specifies a boolean value that indicates whether to display the sheet tabs in the user interface.
     * @param {Boolean} opts.workbookView.showVerticalScroll Specifies a boolean value that indicates whether to display the vertical scroll bar.
     * @param {Number} opts.workbookView.tabRatio Specifies ratio between the workbook tabs bar and the horizontal scroll bar.
     * @param {String} opts.workbookView.visibility Specifies visible state of the workbook window. ('hidden', 'veryHidden', 'visible') (§18.18.89)
     * @param {Number} opts.workbookView.windowHeight Specifies the height of the workbook window. The unit of measurement for this value is twips.
     * @param {Number} opts.workbookView.windowWidth Specifies the width of the workbook window. The unit of measurement for this value is twips..
     * @param {Number} opts.workbookView.xWindow Specifies the X coordinate for the upper left corner of the workbook window. The unit of measurement for this value is twips.
     * @param {Number} opts.workbookView.yWindow Specifies the Y coordinate for the upper left corner of the workbook window. The unit of measurement for this value is twips.
     * @param {Boolean} opts.workbookView
     * @param {Object} opts.logger Logger that supports warn and error method, defaults to console
     * @param {String} opts.author Name displayed as document's author
     * @param {Object} opts.properties Document properties: title, subject, keywords, description, category, company, manager
     * @param {Object} opts.workbookProtection { lockStructure, lockWindows, password, hashAlgorithm: 'legacy' | 'SHA-512' }
     * @param {String} opts.compatibility 'legacy' (default, works in every Excel version) or 'office365' (enables Office 365 features)
     * @returns {Workbook}
     */
    constructor(opts = {}) {

        const hasCustomLogger = opts.logger !== undefined;
        const hasValidCustomLogger = hasCustomLogger && typeof opts.logger.warn === 'function' && typeof opts.logger.error === 'function';

        this.logger = hasValidCustomLogger ? opts.logger : new SimpleLogger({
            logLevel: Number.isNaN(parseInt(opts.logLevel)) ? 0 : parseInt(opts.logLevel)
        });
        if (hasCustomLogger && !hasValidCustomLogger) {
            this.logger.log('opts.logger is not a valid logger');
        }

        this.opts = deepmerge(workbookDefaultOpts, opts);
        // 'legacy' (default): Excel 2007 format, works in every Excel. 'office365': Office 365 features enabled.
        this.compatibility = compatibility.validateMode(this.opts.compatibility);
        this.author = this.opts.author || 'Microsoft Office User';
        this.properties = validateProperties(this.opts.properties);
        validateWorkbookProtection(this.opts.workbookProtection);

        this.sheets = [];
        this.tables = []; // all tables of all sheets; table id = index + 1
        this.charts = []; // all charts of all sheets; chart id = index + 1
        this.richImages = new RichImages(this); // images placed in cells (Office 365)
        this.persons = new Map(); // threaded comment authors: display name -> person id
        this.sharedStrings = [];
        this.sharedStringLookup = new Map();
        this.styles = [];
        this.stylesLookup = new Map();
        this.dxfCollection = new DXFCollection(this);
        this.mediaCollection = new MediaCollection();
        this.definedNameCollection = new DefinedNameCollection();
        this.styleData = {
            'numFmts': [],
            'fonts': [],
            'fills': [new Fill({
                type: 'pattern',
                patternType: 'none'
            }), new Fill({
                type: 'pattern',
                patternType: 'gray125'
            })],
            'borders': [new Border()],
            'cellXfs': [{
                'borderId': null,
                'fillId': null,
                'fontId': 0,
                'numFmtId': null
            }]
        };

        // Lookups for style components to quickly find existing entries
        // - Lookup keys are stringified JSON of a style's toObject result
        // - Lookup values are the indexes for the actual entry in the styleData arrays
        this.styleDataLookup = {
            'fonts': {},
            'fills': this.styleData.fills.reduce((ret, fill, index) => {
                ret[JSON.stringify(fill.toObject())] = index;
                return ret;
            }, {}),
            'borders': this.styleData.borders.reduce((ret, border, index) => {
                ret[JSON.stringify(border.toObject())] = index;
                return ret;
            }, {})
        };

        // Set Default Font and Style
        this.createStyle({
            font: this.opts.defaultFont
        });
    }

    /**
     * setSelectedTab
     * @param {Number} tab number of sheet that should be displayed when workbook opens. tabs are indexed starting with 1
     **/
    setSelectedTab(id) {
        // The workbook's activeTab decides which sheet opens; it must agree with tabSelected (§18.3.1.87)
        this.opts.workbookView = Object.assign({}, this.opts.workbookView, { activeTab: id - 1 });
        this.sheets.forEach((s) => {
            if (s.sheetId === id) {
                s.opts.sheetView.tabSelected = 1;
            } else {
                s.opts.sheetView.tabSelected = 0;
            }
        });
    }

    /**
     * Writes the workbook to a node Buffer.
     * Never rejects: resolves { ok: true, buffer } or { ok: false, error } where error is a WorkbookError (code E4N_GENERATE).
     * @returns {Promise<Object>}
     */
    writeToBuffer() {
        return builder.writeToBuffer(this).then(
            (buffer) => ({ ok: true, buffer }),
            (cause) => ({
                ok: false,
                error: new WorkbookError(`Could not generate workbook: ${cause && cause.message}`, { code: 'E4N_GENERATE', cause }),
            })
        );
    }

    /**
     * Generate .xlsx file.
     * @param {String} fileName Name of Excel workbook with .xlsx extension
     * @param {http.ServerResponse | Function} handler Optional.
     * If an http response is given, the file is sent in the response (status 500 if it cannot be generated).
     * If a callback is given, it is called with (error, fs.Stats); error is a WorkbookError or null.
     * Without a handler, the file is written and failures are also reported to the workbook logger.
     * @returns {Promise<Object>} Never rejects: { ok: true, fileName, stats } ({ ok: true, fileName } for http responses)
     * or { ok: false, error } where error is a WorkbookError with code E4N_GENERATE, E4N_WRITE or E4N_HANDLER.
     */
    write(fileName, handler) {
        const isResponse = handler instanceof http.ServerResponse;
        const isCallback = typeof handler === 'function';

        const result = builder.writeToBuffer(this)
            .catch((cause) => {
                throw new WorkbookError(`Could not generate workbook ${fileName}: ${cause && cause.message}`, { code: 'E4N_GENERATE', fileName, cause });
            })
            .then((buffer) => {
                if (isResponse) {
                    handler.writeHead(200, {
                        'Content-Length': buffer.length,
                        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                        'Content-Disposition': `attachment; filename="${encodeURIComponent(fileName)}"; filename*=utf-8''${encodeURIComponent(fileName)};`,
                    });
                    handler.end(buffer);
                    return { ok: true, fileName };
                }
                if (handler !== undefined && !isCallback) {
                    throw new WorkbookError('Unknown object sent to write function. Use an http.ServerResponse or a callback function.', { code: 'E4N_HANDLER', fileName });
                }
                return fs.promises.writeFile(fileName, buffer)
                    .then(() => fs.promises.stat(fileName))
                    .then((stats) => ({ ok: true, fileName, stats }), (cause) => {
                        throw new WorkbookError(`Could not write file ${fileName}: ${cause.message}`, { code: 'E4N_WRITE', fileName, cause });
                    });
            })
            .catch((error) => {
                if (isResponse) {
                    this.logger.error(error.stack);
                    handler.statusCode = 500;
                    handler.setHeader('Content-Type', 'text/plain');
                    handler.end('500 Server Error');
                } else if (!isCallback) {
                    this.logger.error(error.stack);
                }
                return { ok: false, error };
            });

        if (isCallback) {
            // Called outside the promise chain: an exception in the callback behaves as in any node callback API.
            result.then((r) => queueMicrotask(() => (r.ok ? handler(null, r.stats) : handler(r.error))));
        }
        return result;
    }

    /**
     * Add a worksheet to the Workbook
     * @param {String} name Name of the Worksheet
     * @param {Object} opts Options for Worksheet. See Worksheet class definition
     * @returns {Worksheet}
     */
    addWorksheet(name, opts) {
        let newLength = this.sheets.push(new Worksheet(this, name, opts));
        return this.sheets[newLength - 1];
    }

    /**
     * Add a Style to the Workbook
     * @param {Object} opts Options for the style. See Style class definition
     * @returns {Style}
     */
    createStyle(opts) {
        const thisStyle = new Style(this, opts);
        const lookupKey = JSON.stringify(thisStyle.toObject());

        // Use existing style if one exists
        if (this.stylesLookup.get(lookupKey)) {
            return this.stylesLookup.get(lookupKey);
        }

        this.stylesLookup.set(lookupKey, thisStyle);
        const index = this.styles.push(thisStyle) - 1;
        this.styles[index].ids.cellXfs = index;
        return this.styles[index];
    }

    /**
     * Adds a named range or named formula (defined name, §18.2.5)
     * @param {String} name Name following Excel's rules (letters, digits, _ . \\; not a cell reference)
     * @param {String} refersTo What the name refers to, e.g. "Data!$A$1:$A$10" or "0.2". A leading = is removed.
     * @param {Object} options
     * @param {String} options.scope Name of an existing sheet to make the name local to that sheet
     * @param {String} options.comment Comment shown in Excel's Name Manager
     * @param {Boolean} options.hidden Hide the name in Excel's Name Manager
     * @returns {Workbook}
     */
    addDefinedName(name, refersTo, options = {}) {
        DefinedNameCollection.validateDefinedName(name);
        if (typeof refersTo !== 'string' || refersTo.replace(/^=/, '') === '') {
            throw new TypeError('addDefinedName: refersTo must be a non-empty formula string');
        }
        let localSheetId;
        if (options.scope !== undefined) {
            const sheet = this.sheets.find((s) => s.name === options.scope);
            if (!sheet) {
                throw new TypeError(`addDefinedName: scope ${JSON.stringify(options.scope)} is not a sheet of this workbook`);
            }
            localSheetId = sheet.localSheetId;
        }
        const taken = this.definedNameCollection.items.some((d) => d.name.toLowerCase() === name.toLowerCase() && d.localSheetId === localSheetId) ||
            this.tables.some((t) => t.name.toLowerCase() === name.toLowerCase()); // tables and names share one name space
        if (taken) {
            throw new TypeError(`addDefinedName: ${JSON.stringify(name)} is already defined${options.scope ? ` for sheet ${options.scope}` : ''}`);
        }
        this.definedNameCollection.addDefinedName({
            name,
            refFormula: formulas.prepare(this, refersTo.replace(/^=/, ''), `defined name ${name}`),
            localSheetId,
            comment: options.comment,
            hidden: options.hidden === true ? 1 : undefined,
        });
        return this;
    }

    /**
     * Gets the index of a string from the shared string array if exists and adds the string if it does not and returns the new index
     * @param {String} val Text of string
     * @returns {Number} index of the string in the shared strings array
     */
    getStringIndex(val) {
        const lookupKey = typeof val === "string" ? val : JSON.stringify(val);
        const target = this.sharedStringLookup.get(lookupKey);
        if (target === undefined) {
            const index = this.sharedStrings.push(val) - 1;
            this.sharedStringLookup.set(lookupKey, index);
            return index;
        } else {
            return target;
        }
    }

    /**
     * @func Workbook._generateXML
     * @desc used for testing the Workbook XML generated by the builder
     * @return {Promise} resolves with Workbook XML 
     */
    _generateXML() {
        return builder.workbookXML(this);
    }
}

module.exports = Workbook;