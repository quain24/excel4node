const deepmerge = require('deepmerge');
const CfRulesCollection = require('./cf/cf_rules_collection');
const cellAccessor = require('../cell');
const rowAccessor = require('../row');
const colAccessor = require('../column');
const wsDefaultParams = require('./sheet_default_params.js');
const HyperlinkCollection = require('./classes/hyperlink.js').HyperlinkCollection;
const DataValidation = require('./classes/dataValidation.js');
const wsDrawing = require('../drawing/index.js');
const xmlBuilder = require('./builder.js');
const optsValidator = require('./optsValidator.js');
const utils = require('../utils.js');
const formulas = require('../formula/index.js');
const compatibility = require('../compatibility.js');
const CfRule = require('./cf/cf_rule');
const Table = require('./classes/table.js');
const Sparkline = require('./classes/sparkline.js');
const Chart = require('../drawing/chart.js');


class Worksheet {
    /**
     * Create a Worksheet.
     * @class Worksheet
     * @param {Workbook} wb Workbook that the Worksheet will belong to
     * @param {String} name Name of Worksheet
     * @param {Object} opts Worksheet settings
     * @param {Object} opts.margins
     * @param {Number} opts.margins.bottom Bottom margin in inches
     * @param {Number} opts.margins.footer Footer margin in inches
     * @param {Number} opts.margins.header Header margin in inches
     * @param {Number} opts.margins.left Left margin in inches
     * @param {Number} opts.margins.right Right margin in inches
     * @param {Number} opts.margins.top Top margin in inches
     * @param {Object} opts.printOptions Print Options object
     * @param {Boolean} opts.printOptions.centerHorizontal Should data be centered horizontally when printed
     * @param {Boolean} opts.printOptions.centerVertical Should data be centered vertically when printed
     * @param {Boolean} opts.printOptions.printGridLines Should gridlines by printed
     * @param {Boolean} opts.printOptions.printHeadings Should Heading be printed
     * @param {String} opts.headerFooter Set Header and Footer strings and options. 
     * @param {String} opts.headerFooter.evenFooter Even footer text
     * @param {String} opts.headerFooter.evenHeader Even header text
     * @param {String} opts.headerFooter.firstFooter First footer text
     * @param {String} opts.headerFooter.firstHeader First header text
     * @param {String} opts.headerFooter.oddFooter Odd footer text
     * @param {String} opts.headerFooter.oddHeader Odd header text
     * @param {Boolean} opts.headerFooter.alignWithMargins Should header/footer align with margins
     * @param {Boolean} opts.headerFooter.differentFirst Should header/footer show a different header/footer on first page
     * @param {Boolean} opts.headerFooter.differentOddEven Should header/footer show a different header/footer on odd and even pages
     * @param {Boolean} opts.headerFooter.scaleWithDoc Should header/footer scale when doc zoom is changed
     * @param {Object} opts.pageSetup
     * @param {Boolean} opts.pageSetup.blackAndWhite
     * @param {String} opts.pageSetup.cellComments one of 'none', 'asDisplayed', 'atEnd'
     * @param {Number} opts.pageSetup.copies How many copies to print
     * @param {Boolean} opts.pageSetup.draft Should quality be draft
     * @param {String} opts.pageSetup.errors One of 'displayed', 'blank', 'dash', 'NA'
     * @param {Number} opts.pageSetup.firstPageNumber Should the page number of the first page be printed
     * @param {Number} opts.pageSetup.fitToHeight Number of vertical pages to fit to
     * @param {Number} opts.pageSetup.fitToWidth Number of horizontal pages to fit to
     * @param {Number} opts.pageSetup.horizontalDpi 
     * @param {String} opts.pageSetup.orientation One of 'default', 'portrait', 'landscape'
     * @param {String} opts.pageSetup.pageOrder One of 'downThenOver', 'overThenDown'
     * @param {String} opts.pageSetup.paperHeight Value must a positive Float immediately followed by unit of measure from list mm, cm, in, pt, pc, pi. i.e. '10.5cm'
     * @param {String} opts.pageSetup.paperSize see lib/types/paperSize.js for all types and descriptions of types. setting paperSize overrides paperHeight and paperWidth settings
     * @param {String} opts.pageSetup.paperWidth Value must a positive Float immediately followed by unit of measure from list mm, cm, in, pt, pc, pi. i.e. '10.5cm'
     * @param {Number} opts.pageSetup.scale zoom of worksheet
     * @param {Boolean} opts.pageSetup.useFirstPageNumber
     * @param {Boolean} opts.pageSetup.usePrinterDefaults
     * @param {Number} opts.pageSetup.verticalDpi 
     * @param {Object} opts.sheetView 
     * @param {Object} opts.sheetView.pane 
     * @param {String} opts.sheetView.pane.activePane one of 'bottomLeft', 'bottomRight', 'topLeft', 'topRight'
     * @param {String} opts.sheetView.pane.state ne of 'split', 'frozen', 'frozenSplit'
     * @param {String} opts.sheetView.pane.topLeftCell Cell Reference i.e. 'A1'
     * @param {String} opts.sheetView.pane.xSplit Horizontal position of the split, in 1/20th of a point; 0 (zero) if none. If the pane is frozen, this value indicates the number of columns visible in the top pane.
     * @param {String} opts.sheetView.pane.ySplit Vertical position of the split, in 1/20th of a point; 0 (zero) if none. If the pane is frozen, this value indicates the number of rows visible in the left pane.
     * @param {Boolean} opts.sheetView.rightToLeft Flag indicating whether the sheet is in 'right to left' display mode. When in this mode, Column A is on the far right, Column B ;is one column left of Column A, and so on. Also, information in cells is displayed in the Right to Left format.
     * @param {Boolean} opts.sheetView.showGridLines Flag indicating whether the sheet should have gridlines enabled or disabled during view.
     * @param {Number} opts.sheetView.zoomScale  Defaults to 100
     * @param {Number} opts.sheetView.zoomScaleNormal Defaults to 100
     * @param {Number} opts.sheetView.zoomScalePageLayoutView Defaults to 100
     * @param {Object} opts.sheetFormat 
     * @param {Number} opts.sheetFormat.baseColWidth Defaults to 10. Specifies the number of characters of the maximum digit width of the normal style's font. This value does not include margin padding or extra padding for gridlines. It is only the number of characters.,
     * @param {Number} opts.sheetFormat.defaultColWidth
     * @param {Number} opts.sheetFormat.defaultRowHeight
     * @param {Boolean} opts.sheetFormat.thickBottom 'True' if rows have a thick bottom border by default.
     * @param {Boolean} opts.sheetFormat.thickTop 'True' if rows have a thick top border by default.
     * @param {Object} opts.sheetProtection same as "Protect Sheet" in Review tab of Excel 
     * @param {Boolean} opts.sheetProtection.autoFilter True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.deleteColumns True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.deleteRows True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.formatCells True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.formatColumns True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.formatRows True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.insertColumns True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.insertHyperlinks True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.insertRows True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.objects True means that that user will be unable to modify this setting
     * @param {String} opts.sheetProtection.password Password used to protect sheet
     * @param {Boolean} opts.sheetProtection.pivotTables True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.scenarios True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.selectLockedCells True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.selectUnlockedCells True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.sheet True means that that user will be unable to modify this setting
     * @param {Boolean} opts.sheetProtection.sort True means that that user will be unable to modify this setting
     * @param {Object} opts.outline 
     * @param {Boolean} opts.outline.summaryBelow Flag indicating whether summary rows appear below detail in an outline, when applying an outline/grouping.
     * @param {Boolean} opts.outline.summaryRight Flag indicating whether summary columns appear to the right of detail in an outline, when applying an outline/grouping.
     * @param {Boolean} opts.disableRowSpansOptimization Flag indicated whether to not include a spans attribute to the row definition in the XML. helps with very large documents.
     * @param {Boolean} opts.hidden Flag indicating whether to not hide the worksheet within the workbook.
     * @returns {Worksheet}
     */
    constructor(wb, name, opts = {}) {

        this.wb = wb;
        this.sheetId = this.wb.sheets.length + 1;
        this.localSheetId = this.wb.sheets.length;
        this.opts = deepmerge(wsDefaultParams, opts);
        optsValidator(opts);
        
        this.name = name ? name : `Sheet ${this.sheetId}`;
        this.hasGroupings = false;
        this.cols = {}; // Columns keyed by column, contains column properties
        this.rows = {}; // Rows keyed by row, contains row properties and array of cellRefs
        this.cells = {}; // Cells keyed by Excel ref
        this.mergedCells = [];
        this.pageBreaks = {
            row: [],
            column: [],
        };
        this.printArea = null;
        this.lastUsedRow = 1;
        this.lastUsedCol = 1;

        // conditional formatting rules hashed by sqref
        this.cfRulesCollection = new CfRulesCollection();
        this.hyperlinkCollection = new HyperlinkCollection();
        this.dataValidationCollection = new DataValidation.DataValidationCollection();
        this.drawingCollection = new wsDrawing.DrawingCollection();
        this.comments = {}; // Comments for cells keyed by excel ref
        this.threadedComments = {}; // Office 365 threaded comments keyed by excel ref
        this.tables = []; // Table instances on this sheet
        this.sparklines = []; // Sparkline instances (Office 365)
        this.author = this.wb.author;

    }

    get relationships() {
        let rels = [];
        this.hyperlinkCollection.links.forEach((l) => {
            if (!l.internal) {
                rels.push(l);
            }
        });
        if (!this.drawingCollection.isEmpty) {
            rels.push('drawing');
        }
        if(Object.keys(this.comments).length > 0) {
            rels.push('comments');
            rels.push('commentsVml');
        }
        this.tables.forEach((t) => rels.push(t));
        if (Object.keys(this.threadedComments).length > 0) {
            rels.push('threadedComments');
        }
        return rels;
    }

    /**
     * @func Worksheet.autoFilterRange
     * @desc Range covered by the autofilter, computed from the data present now. Does not change the worksheet.
     * If no last row was given, the filter ends at the row before the first missing row.
     * If no columns were given, the filter covers the columns of the filter row that contain data.
     * @returns {Object|null} { startRow, endRow, startCol, endCol } or null when no filter is set
     */
    autoFilterRange() {
        const o = this.opts.autoFilter;
        if (typeof o.startRow !== 'number') {
            return null;
        }
        let endRow = o.endRow;
        if (typeof endRow !== 'number') {
            let curRow = o.startRow;
            while (this.rows[curRow]) {
                curRow++;
            }
            endRow = curRow - 1;
        }
        let startCol = o.startCol;
        let endCol = o.endCol;
        if (typeof startCol !== 'number' || typeof endCol !== 'number') {
            const filterRow = this.rows[o.startRow];
            const cols = filterRow ? filterRow.cellRefs.map((ref) => utils.getExcelRowCol(ref).col) : [];
            startCol = cols.length ? Math.min(...cols) : 1;
            endCol = cols.length ? Math.max(...cols) : 1;
        }
        return { startRow: o.startRow, endRow, startCol, endCol };
    }

    get columnCount() {
        return Math.max.apply(Math, Object.keys(this.cols));
    }

    get rowCount() {
        return Math.max.apply(Math, Object.keys(this.rows));
    }

    /**
     * @func Worksheet.addConditionalFormattingRule
     * @param {String} sqref Text represetation of Cell range where the conditional formatting will take effect
     * @param {Object} options Options for conditional formatting
     * @param {String} options.type Type of conditional formatting
     * @param {String} options.priority Priority level for this rule
     * @param {String} options.formula Formula that returns nonzero or 0 value. If not 0 then rule will be applied
     * @param {Style} options.style Style that should be applied if rule passes
     * @returns {Worksheet}
     */
    addConditionalFormattingRule(sqref, options) {
        // Validate the rule first, then add its cell style (dxf) for the types that use one.
        // options.style may be a Style, a style options object or omitted (empty style). The caller's object is not changed.
        const usesStyle = CfRule.usesStyle(options.type);
        if (options.type === 'dataBar' && CfRule.DATA_BAR_EXTENDED.some((k) => options[k] !== undefined)) {
            compatibility.assertSupported(this.wb, 'ConditionalFormatting.dataBarExtended');
        }
        const where = `${this.name} conditional formatting ${sqref}`;
        let ruleOptions = Object.assign({}, options, { firstCell: String(sqref).trim().split(/\s+/)[0].split(':')[0].replace(/\$/g, '') });
        delete ruleOptions.style;
        if (ruleOptions.formula !== undefined) {
            ruleOptions.formula = formulas.prepare(this.wb, ruleOptions.formula, where);
        }
        if (ruleOptions.formulas instanceof Array) {
            ruleOptions.formulas = ruleOptions.formulas.map((f) => formulas.prepare(this.wb, String(f), where));
        }
        if (usesStyle) {
            ruleOptions.dxfId = 0; // placeholder while validating
        }
        const rule = new CfRule(ruleOptions);
        if (usesStyle) {
            rule.dxfId = this.wb.dxfCollection.add(options.style || {}).id;
        }
        this.cfRulesCollection.addRule(sqref, rule);
        return this;
    }
    /**
     * @func Worksheet.addDataValidation
     * @desc Add a data validation rule to the Worksheet
     * @param {Object} opts Options for Data Validation rule
     * @param {String} opts.sqref Required. Specifies range of cells to apply validate. i.e. "A1:A100"
     * @param {Boolean} opts.allowBlank Allows cells to be empty
     * @param {String} opts.errorStyle One of 'stop', 'warning', 'information'. You must specify an error string for this to take effect
     * @param {String} opts.error Message to show on error
     * @param {String} opts.errorTitle: String Title of message shown on error
     * @param {Boolean} opts.showErrorMessage Defaults to true if error or errorTitle is set
     * @param {String} opts.imeMode Restricts input to a specific set of characters. One of 'noControl', 'off', 'on', 'disabled', 'hiragana', 'fullKatakana', 'halfKatakana', 'fullAlpha', 'halfAlpha', 'fullHangul', 'halfHangul'
     * @param {String} opts.operator Must be one of 'between', 'notBetween', 'equal', 'notEqual', 'lessThan', 'lessThanOrEqual', 'greaterThan', 'greaterThanOrEqual'
     * @param {String} opts.prompt Message text of input prompt
     * @param {String} opts.promptTitle Title of input prompt
     * @param {Boolean} opts.showInputMessage Defaults to true if prompt or promptTitle is set
     * @param {Boolean} opts.showDropDown A boolean value indicating whether to display a dropdown combo box for a list type data validation.
     * @param {String} opts.type One of 'none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'
     * @param {Array.String} opts.formulas Minimum count 1, maximum count 2. Rules for validation
     */
    addDataValidation(opts) {
        if (opts && opts.formulas instanceof Array) {
            opts = Object.assign({}, opts, {
                formulas: opts.formulas.map((f) => formulas.prepare(this.wb, f, `${this.name} data validation ${opts.sqref}`)),
            });
        }
        let newValidation = this.dataValidationCollection.add(opts);
        return newValidation;
    }
    /**
     * @func Worksheet.generateRelsXML
     * @desc When Workbook is being built, generate the XML that will go into the Worksheet .rels file
     */
    generateRelsXML() {
        return xmlBuilder.relsXML(this);
    }

    generateCommentsXML() {
        if(Object.keys(this.comments).length === 0) {
            return;
        }
        return xmlBuilder.commentsXML(this);
    }

    generateThreadedCommentsXML() {
        if (Object.keys(this.threadedComments).length === 0) {
            return;
        }
        return xmlBuilder.threadedCommentsXML(this);
    }

    generateCommentsVmlXML() {
        if(Object.keys(this.comments).length === 0) {
            return;
        }
        return xmlBuilder.commentsVmlXML(this);
    }

    /**
     * @func Worksheet.generateXML
     * @desc When Workbook is being built, generate the XML that will go into the Worksheet xml file 
     */
    generateXML() {
        return xmlBuilder.sheetXML(this);
    }

    get cell() {
        return cellAccessor.bind(this);
    }

    row(row) {
        return rowAccessor(this, row);
    }

    column(col) {
        return colAccessor(this, col);
    }
    /**
     * @func Worksheet.addImage
     * @param {Object} opts
     * @param {String} opts.path File system path of image
     * @param {Buffer} opts.image Buffer with image (against read file from opts.path)
     * @param {String} opts.name Name of image
     * @param {String} opts.type Type of image. Currently only 'picture' is supported
     * @param {Object} opts.position Position object for image
     * @param {String} opts.position.type Type of positional anchor to use. One of 'absoluteAnchor', 'oneCellAnchor', 'twoCellAnchor'
     * @param {Object} opts.position.from Object containg position of top left corner of image.  Used with oneCellAnchor and twoCellAchor types
     * @param {Number} opts.position.from.col Left edge of image will align with left edge of this column
     * @param {String} opts.position.from.colOff Offset from left edge of column
     * @param {Number} opts.position.from.row Top edge of image will align with top edge of this row
     * @param {String} opts.position.from.rowOff Offset from top edge of row
     * @param {Object} opts.position.to Object containing position of bottom right corner of image
     * @param {Number} opts.position.to.col Right edge of image will align with Left edge of this column
     * @param {String} opts.position.to.colOff Offset of left edge of column
     * @param {Number} opts.position.to.row Bottom edge of image will align with Top edge of this row
     * @param {String} opts.position.to.rowOff Offset of top edge of row
     * @param {String} opts.position.x X position of top left corner of image. Used with absoluteAchor type
     * @param {String} opts.position.y Y position of top left corner of image
     */
    addImage(opts) {
        opts = opts ? opts : {};
        let mediaID = this.wb.mediaCollection.add(opts.path || opts.image);
        let newImage = this.drawingCollection.add(opts);
        newImage.id = mediaID;

        return newImage;
    }

    /**
     * @func Worksheet.addTable
     * @desc Adds a table (§18.5.1.2). Header names and totals row cells are written by the table.
     * @param {Object} opts
     * @param {String} opts.ref Range including header and totals rows, e.g. 'B2:E10'
     * @param {String} opts.name Table name (default Table1, Table2, ...); unique in the workbook
     * @param {String} opts.style Built-in style, e.g. 'TableStyleMedium9' (default) or 'none'
     * @param {Array} opts.columns [{ name, formula, totalsRowFunction, totalsRowFormula, totalsRowLabel }]; formula may use [@Column]
     * @param {Boolean} opts.headerRow Default true
     * @param {Boolean} opts.totalsRow Default false
     * @param {Boolean} opts.autoFilter Filter buttons in the header row, default true
     * @param {Boolean} opts.showRowStripes Default true (also showColumnStripes, showFirstColumn, showLastColumn, default false)
     * @returns {Worksheet}
     */
    addTable(opts = {}) {
        const table = new Table(this, opts);
        table.writeCells();
        this.tables.push(table);
        this.wb.tables.push(table);
        return this;
    }

    /**
     * @func Worksheet.addChart
     * @desc Adds a chart (column, bar, line, pie, scatter or area)
     * @param {Object} opts
     * @param {String} opts.type 'column', 'bar', 'line', 'pie', 'scatter' or 'area'
     * @param {Array} opts.series [{ name, categories, values, color }]; ranges like 'B2:B10' (this sheet) or 'Sheet2!B2:B10';
     * name is text or a cell reference starting with =
     * @param {String} opts.title Chart title
     * @param {Object} opts.xAxis { title }; also opts.yAxis
     * @param {String} opts.legend 'right' (default), 'left', 'top', 'bottom' or 'none'
     * @param {String} opts.grouping column/bar: clustered, stacked, percentStacked; line/area: standard, stacked, percentStacked
     * @param {Object} opts.position { from: { col, row, colOff, rowOff }, to: {...} } 1-based like images; to defaults to 8 columns x 15 rows
     * @returns {Worksheet}
     */
    addChart(opts) {
        const chart = new Chart(this, this.wb.charts.length + 1, opts);
        this.drawingCollection.drawings.push(chart);
        this.wb.charts.push(chart);
        return this;
    }

    /**
     * @func Worksheet.addSparkline
     * @desc Adds a sparkline (small chart in a cell). Office 365 only.
     * @param {Object} opts
     * @param {String} opts.location Cell for the sparkline, e.g. 'F1'
     * @param {String} opts.range Data, e.g. 'A1:D1' (this sheet) or 'Sheet2!A1:D1'
     * @param {String} opts.type 'line' (default), 'column' or 'winLoss'
     * @param {Boolean} opts.markers Also high, low, first, last, negative: highlight points
     * @param {String} opts.displayEmptyCellsAs 'gap' (default), 'zero' or 'span'
     * @param {String} opts.color Series colour; also negativeColor, axisColor, markersColor, firstColor, lastColor, highColor, lowColor
     * @returns {Worksheet}
     */
    addSparkline(opts) {
        compatibility.assertSupported(this.wb, 'Worksheet.addSparkline');
        this.sparklines.push(new Sparkline(this, opts));
        return this;
    }

    /**
     * @func Worksheet.addPageBreak
     * @param {string} type 
     * @param {number} position 
     * @returns {Worksheet}
     */
    addPageBreak(type, position) {
        if ((type !== 'row' && type !== 'column') || typeof position !== 'number') {
            this.wb.logger.warn('invalid option sent to addPageBreak method', type, position);
            return;
        }
        if (this.pageBreaks[type].indexOf(position) < 0) {
            this.pageBreaks[type].push(position);
        }
        return this;
    }

    /**
     * @method Worksheet.addPrintArea
     * @param {number} startRow 
     * @param {number} startCol 
     * @param {number} endRow 
     * @param {number} endCol 
     * @returns {Worksheet}
     */
    setPrintArea(startRow, startCol, endRow, endCol) {
        if (
            typeof startRow !== 'number' ||
            typeof startCol !== 'number' ||
            typeof endRow !== 'number' ||
            typeof endCol !== 'number'
        ) {
            this.wb.logger.warn('invalid option sent to setPrintArea method');
            return;
        }
        this.printArea = {
            startRow,
            startCol,
            endRow,
            endCol,
        }
        return this;
    }

}

module.exports = Worksheet;