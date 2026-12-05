# excel4node

A full featured xlsx file generation library allowing for the creation of advanced Excel files.

excel4node conforms to the ECMA-376 OOXML specification 2nd edition

**Requirements:** Node.js 24 or later. Version 2 has breaking changes, see [CHANGELOG.md](CHANGELOG.md).

REFERENCES  
[OpenXML White Paper](http://www.ecma-international.org/news/TC45_current_work/OpenXML%20White%20Paper.pdf)  
[ECMA-376 Website](http://www.ecma-international.org/publications/standards/Ecma-376.htm)  
[OpenOffice Excel File Format Reference](http://www.openoffice.org/sc/excelfileformat.pdf)  
[OpenOffice Anatomy of OOXML explanation](http://officeopenxml.com/anatomyofOOXML-xlsx.php)  
[MS-XSLX spec (pdf)](http://download.microsoft.com/download/D/3/3/D334A189-E51B-47FF-B0E8-C0479AFB0E3C/%5BMS-XLSX%5D.pdf)

Code references specifications sections from ECMA-376 2nd edition doc  
ECMA-376, Second Edition, Part 1 - Fundamentals And Markup Language Reference.pdf  
found in ECMA-376 2nd edition Part 1 download at [http://www.ecma-international.org/publications/standards/Ecma-376.htm](http://www.ecma-international.org/publications/standards/Ecma-376.htm)

### Basic Usage

```javascript
// Require library
var xl = require('excel4node');

// Create a new instance of a Workbook class
var wb = new xl.Workbook();

// Add Worksheets to the workbook
var ws = wb.addWorksheet('Sheet 1');
var ws2 = wb.addWorksheet('Sheet 2');

// Create a reusable style
var style = wb.createStyle({
  font: {
    color: '#FF0800',
    size: 12,
  },
  numberFormat: '$#,##0.00; ($#,##0.00); -',
});

// Set value of cell A1 to 100 as a number type styled with paramaters of style
ws.cell(1, 1)
  .number(100)
  .style(style);

// Set value of cell B1 to 200 as a number type styled with paramaters of style
ws.cell(1, 2)
  .number(200)
  .style(style);

// Set value of cell C1 to a formula styled with paramaters of style
ws.cell(1, 3)
  .formula('A1 + B1')
  .style(style);

// Set value of cell A2 to 'string' styled with paramaters of style
ws.cell(2, 1)
  .string('string')
  .style(style);

// Set value of cell A3 to true as a boolean type styled with paramaters of style but with an adjustment to the font size.
ws.cell(3, 1)
  .bool(true)
  .style(style)
  .style({font: {size: 14}});

wb.write('Excel.xlsx');
```

## Compatibility: older Excel and Office 365

Choose the Excel versions a workbook is made for:

```javascript
var wb = new xl.Workbook({ compatibility: 'legacy' });    // default: works in every Excel version (Excel 2007 format)
var wb = new xl.Workbook({ compatibility: 'office365' }); // enables Office 365 features
```

Functions marked "no" for older Excel throw an `xl.WorkbookError` with code `E4N_COMPATIBILITY` in a legacy
workbook. Check in code with `xl.compatibility.supports('Cell.formula', 'legacy')`.

<!-- compatibility:start -->
| Function | Older Excel (legacy) | Office 365 | Notes |
|---|---|---|---|
| `xl.getExcelRowCol(ref)` | yes | yes |  |
| `xl.getExcelAlpha(column)` | yes | yes |  |
| `xl.getExcelCellRef(row, column)` | yes | yes |  |
| `xl.getExcelTS(date)` | yes | yes |  |
| `new xl.Workbook(options)` | yes | yes | Includes document properties (title, subject, company, ...). |
| `wb.addWorksheet(name, options)` | yes | yes |  |
| `wb.createStyle(options)` | yes | yes | Fills: pattern or gradient. Colours can be theme colours ('accent 1', ...) for fonts, fills, borders and rich text. |
| `wb.setSelectedTab(id)` | yes | yes |  |
| `wb.addDefinedName(name, refersTo, options)` | yes | yes | Named ranges and named formulas. |
| `wb.write(fileName, handler)` | yes | yes |  |
| `wb.writeToBuffer()` | yes | yes |  |
| `worksheet options (margins, page setup, protection, ...)` | yes | yes |  |
| `password hash for sheetProtection / workbookProtection (hashAlgorithm)` | yes | yes | Default: legacy 16-bit hash in legacy workbooks, SHA-512 in Office 365 workbooks. hashAlgorithm: 'SHA-512' can be chosen in legacy workbooks too. |
| `ws.cell(row, col, [row2, col2, merged])` | yes | yes |  |
| `ws.row(row)` | yes | yes |  |
| `ws.column(col)` | yes | yes |  |
| `ws.addImage(options)` | yes | yes |  |
| `ws.addChart(options)` | yes | yes | Column, bar, line, pie, scatter and area charts. |
| `ws.addDataValidation(options)` | yes | yes |  |
| `ws.addConditionalFormattingRule(ref, options)` | yes | yes | Types: expression, cellIs, containsText, notContainsText, beginsWith, endsWith, containsBlanks, notContainsBlanks, containsErrors, notContainsErrors, top10, aboveAverage, duplicateValues, uniqueValues, colorScale, dataBar, iconSet. |
| `data bar options negativeColor, borderColor, axisColor, solid` | no | yes | Office 365 only; a legacy workbook throws E4N_COMPATIBILITY. Plain data bars work everywhere. |
| `ws.addTable(options)` | yes | yes | Tables with styles, totals row and calculated columns ([@Column]). |
| `ws.addSparkline(options)` | no | yes | Office 365 only (an Excel 2010 extension); a legacy workbook throws E4N_COMPATIBILITY. |
| `ws.addPageBreak(type, position)` | yes | yes |  |
| `ws.setPrintArea(startRow, startCol, endRow, endCol)` | yes | yes |  |
| `cell.string(text or rich text)` | yes | yes |  |
| `cell.number(value)` | yes | yes |  |
| `cell.bool(value)` | yes | yes |  |
| `cell.date(value)` | yes | yes |  |
| `cell.formula(formula)` | yes | yes |  |
| `newer functions in formulas (XLOOKUP, IFS, CONCAT, TEXTJOIN, ...)` | no | yes | Functions added after Excel 2007. Office 365: stored with their _xlfn. prefix. Legacy: written as given and a warning is logged; older Excel shows #NAME?. |
| `spill formulas: cell.formula(f, { dynamic: true }), or FILTER, SORT, UNIQUE, SEQUENCE, ...` | no | yes | Office 365: detected automatically; { dynamic: false } turns detection off. Legacy: written as normal formulas; { dynamic: true } throws E4N_COMPATIBILITY. |
| `cell.link(url, text, tooltip)` | yes | yes | A url starting with # links inside the workbook, e.g. '#Sheet2!A1'. |
| `cell.style(style)` | yes | yes |  |
| `cell.comment(text, options)` | yes | yes | Shown as a "Note" in Office 365. |
| `cell.note(text, options)` | yes | yes | Same as cell.comment(). Office 365 calls these "Notes". |
| `cell.checkbox(checked)` | no | yes | Office 365 only. The cell holds TRUE/FALSE, which older Excel shows as text. |
| `cell.threadedComment(text, options)` | no | yes | Office 365 "Comments" with replies. Older Excel shows the thread as a note. |
| `cell.image(options)` | no | yes | Image placed in the cell. Office 365 only; older Excel shows #VALUE!. |
| `row.setHeight(height)` | yes | yes |  |
| `row.hide()` | yes | yes |  |
| `row.group(level, collapsed)` | yes | yes |  |
| `row.filter(options)` | yes | yes |  |
| `row.freeze(scrollTo)` | yes | yes |  |
| `column.setWidth(width)` | yes | yes |  |
| `column.hide()` | yes | yes |  |
| `column.group(level, collapsed)` | yes | yes |  |
| `column.freeze(scrollTo)` | yes | yes |  |
<!-- compatibility:end -->

## excel4node

excel4node comes with some generic functions and types

xl.getExcelRowCol(cellRef)  
Accepts cell reference (i.e. 'A1') and returns object with corresponding row and column

```javascript
xl.getExcelRowCol('B5');
// returns { row: 5, col: 2}
```

xl.getExcelAlpha(column)  
Accepts column as integer and returns corresponding column reference as alpha

```javascript
xl.getExcelAlpha(10);
// returns 'J'
```

xl.getExcelCellRef(row, column)  
Accepts row and column as integers and returns Excel cell reference

```javascript
xl.getExcelCellRef(5, 3);
// returns 'C5'
```

xl.getExcelTS(date)  
Accepts Date object and returns an Excel timestamp

```javascript
var newDate = new Date('2015-01-01T00:00:00.0000Z');
xl.getExcelTS(newDate);
// Returns 42005
```

Types used in options are exported as well: `xl.PaperSize`, `xl.CellComment`, `xl.PrintError`, `xl.PageOrder`,
`xl.Orientation`, `xl.Pane`, `xl.PaneState`, `xl.HorizontalAlignment`, `xl.VerticalAlignment`, `xl.BorderStyle`,
`xl.PresetColorVal`, `xl.PatternType`, `xl.PositiveUniversalMeasure`.

## Workbook

An instance of the Workbook class contains all data and parameters for the Excel Workbook.

#### Constructor

Workbook constructor accepts an optional configuration object.

```javascript
var xl = require('excel4node');
var wb = new xl.Workbook({
  jszip: {
    compression: 'DEFLATE',
  },
  defaultFont: {
    size: 12,
    name: 'Calibri',
    color: 'FFFFFFFF',
  },
  dateFormat: 'm/d/yy hh:mm:ss',
  workbookView: {
    activeTab: 1, // Specifies an unsignedInt that contains the index to the active sheet in this book view.
    autoFilterDateGrouping: true, // Specifies a boolean value that indicates whether to group dates when presenting the user with filtering options in the user interface.
    firstSheet: 1, // Specifies the index to the first sheet in this book view.
    minimized: false, // Specifies a boolean value that indicates whether the workbook window is minimized.
    showHorizontalScroll: true, // Specifies a boolean value that indicates whether to display the horizontal scroll bar in the user interface.
    showSheetTabs: true, // Specifies a boolean value that indicates whether to display the sheet tabs in the user interface.
    showVerticalScroll: true, // Specifies a boolean value that indicates whether to display the vertical scroll bar.
    tabRatio: 600, // Specifies ratio between the workbook tabs bar and the horizontal scroll bar.
    visibility: 'visible', // Specifies visible state of the workbook window. ('hidden', 'veryHidden', 'visible') (§18.18.89)
    windowHeight: 17620, // Specifies the height of the workbook window. The unit of measurement for this value is twips.
    windowWidth: 28800, // Specifies the width of the workbook window. The unit of measurement for this value is twips..
    xWindow: 0, // Specifies the X coordinate for the upper left corner of the workbook window. The unit of measurement for this value is twips.
    yWindow: 440, // Specifies the Y coordinate for the upper left corner of the workbook window. The unit of measurement for this value is twips.
  },
  logLevel: 0, // 0 - 5. 0 (default) suppresses all logs, 1 shows errors only, 2 adds warnings, 5 is for debugging
  logger: myLogger, // Optional. An object with warn() and error() methods that receives log messages instead of the console
  author: 'Microsoft Office User', // Name for use in features such as comments
  compatibility: 'legacy', // 'legacy' (default, every Excel version) or 'office365'. See "Compatibility" above
  properties: { // Optional document properties shown in Excel's File > Info
    title: 'Report', subject: 'Sales', keywords: 'q1, sales', description: 'Quarterly report', category: 'Finance',
    company: 'ACME', manager: 'Bob',
  },
  workbookProtection: { // Optional. Locks the sheet structure (add, move, rename sheets) and/or windows
    lockStructure: true, lockWindows: false, password: 'secret',
    hashAlgorithm: 'SHA-512', // 'legacy' or 'SHA-512'. Default: legacy in legacy workbooks, SHA-512 in office365 workbooks
  },
});
```

#### Methods

wb.addWorksheet(name, options);  
Adds a new Worksheet to the Workbook  
Accepts name of new Worksheet and options object (see Worksheet section)  
Returns a Worksheet instance

wb.setSelectedTab(id);  
Sets which tab will be selected and active when the Workbook is opened  
Accepts Sheet ID (1-indexed sheet in order that sheets were added)

wb.addDefinedName(name, refersTo, [options]);  
Adds a named range or named formula (Excel's Name Manager). Returns the workbook.  
`options.scope` makes the name local to a sheet, `options.comment` and `options.hidden` are optional.  
Names follow Excel's rules (letters, digits, `_`, `.`, `\`; not a cell reference like `A1`) and are unique per scope, together with table names.

```javascript
wb.addDefinedName('Prices', "'Price List'!$B$2:$B$20");
wb.addDefinedName('VAT', '0.2', { comment: 'VAT rate' });
ws.cell(1, 1).formula('SUM(Prices)*VAT');
```

wb.createStyle(opts);  
Creates a new Style instance  
Accepts Style configuration object (see Style section)
Returns a new Style instance

wb.write(fileName, [handler]);  
The write() method accepts a file name, optionally with a callback function or an HTTP response object.
It returns a promise that never rejects and resolves with a result:

* `{ ok: true, fileName, stats }` — the file was written (`stats` is a node.js fs.Stats object)
* `{ ok: true, fileName }` — the file was sent in the HTTP response
* `{ ok: false, error }` — `error` is an `xl.WorkbookError` (see below)

```javascript
var xl = require('excel4node');
var wb = new xl.Workbook();

// Writes the file ExcelFile.xlsx to the process.cwd()
const result = await wb.write('ExcelFile.xlsx');
if (!result.ok) {
  console.error(result.error.code, result.error.message);
}
```

```javascript
// Callback style: callback(error, stats). error is an xl.WorkbookError or null.
wb.write('ExcelFile.xlsx', function(err, stats) {
  if (err) {
    console.error(err);
  } else {
    console.log(stats); // Prints out an instance of a node.js fs.Stats object
  }
});
```

```javascript
// sends Excel file to web client requesting the / route
// server will respond with 500 error if excel workbook cannot be generated
var express = require('express');
var app = express();
app.get('/', function(req, res) {
  wb.write('ExcelFile.xlsx', res);
});
app.listen(3000, function() {
  console.log('Example app listening on port 3000!');
});
```

Without a callback, failures are also reported to the workbook logger (see `logLevel` and `logger`), so they are
not lost when the result is ignored. With an HTTP response, failures are logged and the response is a 500 error.

wb.writeToBuffer();  
The writeToBuffer() method accepts no parameters and returns a promise that never rejects and resolves with a result:

* `{ ok: true, buffer }` — `buffer` is the node Buffer of the .xlsx file, ready to be sent to other streams
* `{ ok: false, error }` — `error` is an `xl.WorkbookError`

```javascript
var xl = require('excel4node');
var wb = new xl.Workbook();

const { ok, buffer, error } = await wb.writeToBuffer();
if (ok) {
  // Do something with buffer
} else {
  console.error(error);
}
```

xl.WorkbookError  
Errors from write() and writeToBuffer() are `xl.WorkbookError` instances (subclass of `Error`) with:

* `message` — what failed, e.g. `Could not write file report.xlsx: ENOENT: no such file or directory ...`
* `code` — `E4N_GENERATE` (the workbook could not be built), `E4N_WRITE` (the file could not be written) or
  `E4N_HANDLER` (write() received a handler that is neither a function nor an HTTP response)
* `fileName` — the file name given to write()
* `cause` — the original error

## Worksheet

An instance of the Worksheet class contains all information specific to that worksheet

#### Constructor

Worksheet constructor is called via Workbook class and accepts a name and configuration object

```javascript
var xl = require('excel4node');
var wb = new xl.Workbook();

var options = {
  margins: {
    left: 1.5,
    right: 1.5,
  },
};

var ws = wb.addWorksheet('sheetname', options);
```

Full Worksheet options. All options are optional.

```
{
    'margins': { // Accepts a Double in Inches
        'bottom': Double,
        'footer': Double,
        'header': Double,
        'left': Double,
        'right': Double,
        'top': Double
    },
    'printOptions': {
        'centerHorizontal': Boolean,
        'centerVertical': Boolean,
        'printGridLines': Boolean,
        'printHeadings': Boolean

    },
    'headerFooter': { // Set Header and Footer strings and options. See note below
        'evenFooter': String,
        'evenHeader': String,
        'firstFooter': String,
        'firstHeader': String,
        'oddFooter': String,
        'oddHeader': String,
        'alignWithMargins': Boolean,
        'differentFirst': Boolean,
        'differentOddEven': Boolean,
        'scaleWithDoc': Boolean
    },
    'pageSetup': {
        'blackAndWhite': Boolean,
        'cellComments': xl.CellComment, // one of 'none', 'asDisplayed', 'atEnd'
        'copies': Integer,
        'draft': Boolean,
        'errors': xl.PrintError, // One of 'displayed', 'blank', 'dash', 'NA'
        'firstPageNumber': Integer,
        'fitToHeight': Integer, // Number of vertical pages to fit to
        'fitToWidth': Integer, // Number of horizontal pages to fit to
        'horizontalDpi': Integer,
        'orientation': xl.Orientation, // One of 'default', 'portrait', 'landscape'
        'pageOrder': xl.PageOrder, // One of 'downThenOver', 'overThenDown'
        'paperHeight': xl.PositiveUniversalMeasure, // Value must a positive Float immediately followed by unit of measure from list mm, cm, in, pt, pc, pi. i.e. '10.5cm'
        'paperSize': xl.PaperSize, // see lib/types/paperSize.js for all types and descriptions of types. setting paperSize overrides paperHeight and paperWidth settings
        'paperWidth': xl.PositiveUniversalMeasure,
        'scale': Integer,
        'useFirstPageNumber': Boolean,
        'usePrinterDefaults': Boolean,
        'verticalDpi': Integer
    },
    'sheetView': {
        'pane': { // Note. Calling .freeze() on a row or column will adjust these values
            'activePane': xl.Pane, // one of 'bottomLeft', 'bottomRight', 'topLeft', 'topRight'
            'state': xl.PaneState, // one of 'split', 'frozen', 'frozenSplit'
            'topLeftCell': Cell Reference, // i.e. 'A1'
            'xSplit': Float, // Horizontal position of the split, in 1/20th of a point; 0 (zero) if none. If the pane is frozen, this value indicates the number of columns visible in the top pane.
            'ySplit': Float // Vertical position of the split, in 1/20th of a point; 0 (zero) if none. If the pane is frozen, this value indicates the number of rows visible in the left pane.
        },
        'rightToLeft': Boolean, // Flag indicating whether the sheet is in 'right to left' display mode. When in this mode, Column A is on the far right, Column B ;is one column left of Column A, and so on. Also, information in cells is displayed in the Right to Left format.
        'showGridLines': Boolean, // Flag indicating whether the sheet should have gridlines enabled or disabled during view
        'zoomScale': Integer, // Defaults to 100
        'zoomScaleNormal': Integer, // Defaults to 100
        'zoomScalePageLayoutView': Integer // Defaults to 100
    },
    'sheetFormat': {
        'baseColWidth': Integer, // Defaults to 10. Specifies the number of characters of the maximum digit width of the normal style's font. This value does not include margin padding or extra padding for gridlines. It is only the number of characters.,
        'defaultColWidth': Integer,
        'defaultRowHeight': Integer,
        'thickBottom': Boolean, // 'True' if rows have a thick bottom border by default.
        'thickTop': Boolean // 'True' if rows have a thick top border by default.
    },
    'sheetProtection': { // same as "Protect Sheet" in Review tab of Excel
        'autoFilter': Boolean, // True means that that user will be unable to modify this setting
        'deleteColumns': Boolean,
        'deleteRows': Boolean,
        'formatCells': Boolean,
        'formatColumns': Boolean,
        'formatRows': Boolean,
        'insertColumns': Boolean,
        'insertHyperlinks': Boolean,
        'insertRows': Boolean,
        'objects': Boolean,
        'password': String,
        'hashAlgorithm': String, // 'legacy' or 'SHA-512'. Default: legacy in legacy workbooks, SHA-512 in office365 workbooks
        'pivotTables': Boolean,
        'scenarios': Boolean,
        'selectLockedCells': Boolean,
        'selectUnlockedCells': Boolean,
        'sheet': Boolean,
        'sort': Boolean
    },
    'outline': {
        'summaryBelow': Boolean, // Flag indicating whether summary rows appear below detail in an outline, when applying an outline/grouping.
        'summaryRight': Boolean // Flag indicating whether summary columns appear to the right of detail in an outline, when applying an outline/grouping.
    },
    'disableRowSpansOptimization': Boolean // Flag indicating whether to remove the "spans" attribute on row definitions. Including spans in an optimization for Excel file readers but is not necessary,
    'hidden': Boolean // Flag indicating whether to not hide the worksheet within the workbook.
}
```

**Note:** headerFooter strings accept [Dynamic Formatting Strings](https://poi.apache.org/apidocs/org/apache/poi/xssf/usermodel/extensions/XSSFHeaderFooter.html). i.e. '&L&A&C&BCompany, Inc. Confidential&B&RPage &P of &N'

#### Methods

##### Worksheet data validations

ws.addDataValidation();  
Accepts a validation options object with these available options. All options are optional with exception of sqref.

```javascript
{
	sqref: String, // Required. Specifies range of cells to apply validate. i.e. "A1:A100"
	allowBlank: Boolean, // Allows cells to be empty
	errorStyle: String, // One of 'stop', 'warning', 'information'. You must specify an error string for this to take effect
	error: String, // Message to show on error
	errorTitle: String, // Title of message shown on error
	showErrorMessage: Boolean, // Defaults to true if error or errorTitle is set
	imeMode: String, // Restricts input to a specific set of characters. One of 'noControl', 'off', 'on', 'disabled', 'hiragana', 'fullKatakana', 'halfKatakana', 'fullAlpha', 'halfAlpha', 'fullHangul', 'halfHangul'
	operator: String, // Must be one of 'between', 'notBetween', 'equal', 'notEqual', 'lessThan', 'lessThanOrEqual', 'greaterThan', 'greaterThanOrEqual'
	prompt: String, // Message text of input prompt
	promptTitle: String, // Title of input prompt
	showInputMessage: Boolean, // Defaults to true if prompt or promptTitle is set
	showDropDown: Boolean, // A boolean value indicating whether to display a dropdown combo box for a list type data validation. Defaults to true for type:list
	type: String, // One of 'none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'
	formulas: Array // Minimum count 1, maximum count 2. Each formula is a string or a number.
}
```

```javascript
ws.addDataValidation({
  type: 'list',
  allowBlank: true,
  prompt: 'Choose from dropdown',
  error: 'Invalid choice was chosen',
  showDropDown: true,
  sqref: 'X2:X10',
  formulas: ['value1,value2'],
});

ws.addDataValidation({
  type: 'list',
  allowBlank: 1,
  sqref: 'B2:B10',
  formulas: ['=sheet2!$A$1:$A$2'],
});

ws.addDataValidation({
  type: 'whole',
  operator: 'between',
  allowBlank: 1,
  sqref: 'A1:A10',
  formulas: [0, 100],
});
```

##### Worksheet Conditional Formatting

Conditional formatting adds custom formats in response to cell reference state. A subset of conditional formatting features is currently supported by excel4node.  
Formatting rules apply at the worksheet level.  
The following example will highlight all cells between A1 and A10 that contain the string "ok" with bold, green text:

```javascript
var wb = new xl.Workbook();
var ws = wb.addWorksheet('Sheet 1');
var myStyle = wb.createStyle({
  font: {
    bold: true,
    color: '00FF00',
  },
});

ws.addConditionalFormattingRule('A1:A10', {
  // apply ws formatting ref 'A1:A10'
  type: 'expression', // the conditional formatting type
  priority: 1, // rule priority order (required)
  formula: 'NOT(ISERROR(SEARCH("ok", A1)))', // formula that returns nonzero or 0
  style: myStyle, // a Style from wb.createStyle() or a style options object. Optional.
});
```

For `expression`, the format is shown when the formula returns a nonzero value.

All rule types (every Excel version unless noted):

| type | options | style |
|---|---|---|
| `expression` | `formula` | yes |
| `cellIs` | `operator` (between, notBetween, equal, notEqual, greaterThan, lessThan, greaterThanOrEqual, lessThanOrEqual), `formula` or `formulas: [min, max]` | yes |
| `containsText`, `notContainsText`, `beginsWith`, `endsWith` | `text` | yes |
| `containsBlanks`, `notContainsBlanks`, `containsErrors`, `notContainsErrors`, `duplicateValues`, `uniqueValues` | — | yes |
| `top10` | `rank`, `percent`, `bottom` | yes |
| `aboveAverage` | `aboveAverage: false` for below, `equalAverage`, `stdDev` | yes |
| `colorScale` | `steps`: 2 or 3 of `{ type: min/max/num/percent/percentile/formula, value, color }` | no |
| `dataBar` | `color`, `min`, `max`, `showValue`; Office 365 only: `negativeColor`, `borderColor`, `axisColor`, `solid` | no |
| `iconSet` | `iconSet` (e.g. '3TrafficLights1', '3Arrows', '4Rating', '5Quarters'), `thresholds`, `reverse`, `showValue` | no |

```javascript
ws.addConditionalFormattingRule('B2:B20', { type: 'cellIs', priority: 1, operator: 'greaterThan', formula: '100', style: { font: { color: '#C00000' } } });
ws.addConditionalFormattingRule('C2:C20', { type: 'colorScale', priority: 2 });
ws.addConditionalFormattingRule('D2:D20', { type: 'iconSet', priority: 3, iconSet: '3Arrows' });
```

##### Worksheet Page Breaks

Worksheet page breaks can be added at rows and columns

`ws.addPageBreak(type, position)` where type is `row` or `column` and position is the last row/column before the page break.

```javascript

// Add page break after row 5
const wb = new xl.Workbook();
const ws = wb.addWorksheet('Sheet 1');
ws.cell(5, 1).string('Last row on this page');
ws.addPageBreak('row', 5);
```

##### Worksheet Print Area

Worksheet print areas can be set

`ws.setPrintArea(startRow, startCol, endRow, endCol)` where parameters are numbers corresponding to print area

```javascript

// Sets print area to include all cells between A1 and C5 including C5
const wb = new xl.Workbook();
const ws = wb.addWorksheet('Sheet 1');
ws.cell(5, 3).string('Included in print area');
ws.cell(6, 3).string('Outside of print area, not included in printing');
ws.setPrintArea(1, 1, 5, 3);

```

## Rows and Columns

Set custom widths and heights of columns/rows

```javascript
ws.column(3).setWidth(50);
ws.row(1).setHeight(20);
```

Set rows and/or columns to create a frozen pane with an optionall scrollTo

```javascript
ws.column(2).freeze(4); // Freezes the first two columns and scrolls the right view to column D
ws.row(4).freeze(); // Freezes the top four rows
```

Add Filters to a row
If not options are given to the filter function, a filter will be added to all columns that contain data.
Optionally, if you wish to restrict your filter to a specific range, you can specify start and end rows and columns for that range. The filter row should be included in this range.

```javascript
ws.row(1).filter();
ws2.row(1).filter({
  firstRow: 1,
  firstColumn: 1,
  lastRow: 20,
  lastColumn: 5,
});
```

Hide a row or column

```javascript
ws.row(5).hide();
ws.column(10).hide();
```

Create groupings of rows or columns and optionally state to collapse the grouping

```javascript
ws.row(2).group(1, true);
ws.row(3).group(1, true);
ws.row(5).group(1);
ws.row(6).group(1);

ws.column(4).group(1, true);
ws.column(5).group(1, true);
```

Multiple groupings can be nested as demonstrated in [this gist](https://gist.github.com/natergj/b548fe8d2ea00c5b9fa94597c2cf9fd2)

## Cells

The cell method accesses a single cell or range of cells to manipulate  
cell method takes two required parameters and 3 optional parameters  
.string() accepts a String or Array. Sending array allows for multiple font formattings within the same cell.  
.number(number) accepts a number  
.formula(formula, [options]) accepts an Excel formula. Newer functions (XLOOKUP, IFS, CONCAT, ...) get the prefix Excel needs in office365 workbooks; legacy workbooks write them as given and log a warning. Spill formulas (FILTER, SORT, UNIQUE, SEQUENCE, ...) are detected in office365 workbooks; `{ dynamic: true }` forces one, `{ dynamic: false }` turns detection off  
.date(date) accepts either a date or a date string  
.link(url, [displayStr, tooltip]) accepts a URL and optionally a displayStr and hover tooltip. A url starting with `#` links inside the workbook, e.g. `'#Sheet2!A1'`  
.bool(value) accepts a boolean (true or false)  
.style(object) accepts the same object as when creating a new style. When applied to a cell that already has style formatting, the original formatting will be kept and updated with the changes sent to the style function.
.comment(comment, options) Add a comment to the particular cell. Office 365 calls these "Notes"  
.note(comment, options) Same as .comment()  
.threadedComment(text, options) Office 365 only: a threaded comment with `{ author, date, resolved, replies: [{ text, author, date }] }`. Older Excel shows it as a note  
.checkbox(checked) Office 365 only: a checkbox in the cell (older Excel shows TRUE/FALSE)  
.image({ path or image, altText }) Office 365 only: an image placed in the cell (older Excel shows #VALUE!)

```javascript
// ws.cell(startRow, startColumn, [[endRow, endColumn], isMerged]);

ws.cell(1, 1).string('My simple string');
ws.cell(1, 2).number(5);
ws.cell(1, 3).formula('B1 * 10');
ws.cell(1, 4).date(new Date());
ws.cell(1, 5).link('http://iamnater.com');
ws.cell(1, 6).bool(true);

ws.cell(2, 1, 2, 6, true).string('One big merged cell');
ws.cell(3, 1, 3, 6).number(1); // All 6 cells set to number 1

var complexString = [
  'Workbook default font String\n',
  {
    bold: true,
    underline: true,
    italics: true,
    color: 'FF0000',
    size: 18,
    name: 'Courier',
    value: 'Hello',
  },
  ' World!',
  {
    color: '000000',
    underline: false,
    name: 'Arial',
    vertAlign: 'subscript',
  },
  ' All',
  ' these',
  ' strings',
  ' are',
  ' black subsript,',
  {
    color: '0000FF',
    value: '\nbut',
    vertAlign: 'baseline',
  },
  ' now are blue',
];
ws.cell(4, 1).string(complexString);
ws.cell(5, 1)
  .string('another simple string')
  .style({font: {name: 'Helvetica'}});
```

## Styles

Style objects can be applied to Cells  
Any combination of style values can be set  
Creating a preset style is much more efficient than applying styles to individual cells

```javascript
/*
Style Options Object:
{
    alignment: { // §18.8.1
        horizontal: ['center', 'centerContinuous', 'distributed', 'fill', 'general', 'justify', 'left', 'right'],
        indent: integer, // Number of spaces to indent = indent value * 3
        justifyLastLine: boolean,
        readingOrder: ['contextDependent', 'leftToRight', 'rightToLeft'], 
        relativeIndent: integer, // number of additional spaces to indent
        shrinkToFit: boolean,
        textRotation: integer, // number of degrees to rotate text counter-clockwise
        vertical: ['bottom', 'center', 'distributed', 'justify', 'top'],
        wrapText: boolean
    },
    font: { // §18.8.22
        bold: boolean,
        charset: integer,
        color: string,
        condense: boolean,
        extend: boolean,
        family: string,
        italics: boolean,
        name: string,
        outline: boolean,
        scheme: string, // §18.18.33 ST_FontScheme (Font scheme Styles)
        shadow: boolean,
        strike: boolean,
        size: integer,
        underline: boolean,
        vertAlign: string // §22.9.2.17 ST_VerticalAlignRun (Vertical Positioning Location)
    },
    border: { // §18.8.4 border (Border)
        left: {
            style: string, //§18.18.3 ST_BorderStyle (Border Line Styles) ['none', 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot']
            color: string // HTML style hex value
        },
        right: {
            style: string,
            color: string
        },
        top: {
            style: string,
            color: string
        },
        bottom: {
            style: string,
            color: string
        },
        diagonal: {
            style: string,
            color: string
        },
        diagonalDown: boolean,
        diagonalUp: boolean,
        outline: boolean
    },
    fill: { // §18.8.20 fill (Fill)
        type: string, // 'pattern', 'gradient' or 'none'
        patternType: string, //§18.18.55 ST_PatternType (Pattern Type)
        bgColor: string // colour (see below). defaults to black
        fgColor: string // colour (see below). defaults to black.
        // gradient fills (§18.8.24):
        gradientType: string, // 'linear' (default) or 'path'
        degree: number, // angle of a linear gradient
        left: number, right: number, top: number, bottom: number, // path gradient: inner rectangle, 0 to 1
        stops: [{ position: 0, color: '#FFFFFF' }, { position: 1, color: 'accent 1' }] // at least two, positions 0 to 1 ascending
    },
    numberFormat: integer or string // §18.8.30 numFmt (Number Format)
});
*/

/*
Colours can be given as an HTML hex value ('#FF0000'), an ARGB value ('FFFF0000') or a name from
xl.PresetColorVal ('red'). Fonts, fills, borders and rich text runs also accept theme colours:
'dark 1', 'light 1', 'dark 2', 'light 2', 'accent 1' ... 'accent 6', 'hyperlink', 'followed hyperlink'.
When a theme colour is used, the default Office theme is added to the workbook.

font.vertAlign is one of 'baseline', 'superscript', 'subscript'.

border.outline: true applied to a range of cells draws the given sides on the outer edges of the range only.
*/

var wb = new xl.Workbook();
var ws = wb.addWorksheet('Sheet 1');
var myStyle = wb.createStyle({
  font: {
    bold: true,
    underline: true,
  },
  alignment: {
    wrapText: true,
    horizontal: 'center',
  },
});

ws.cell(1, 1)
  .string('my \n multiline\n string')
  .style(myStyle);
ws.cell(2, 1).string('row 2 string');
ws.cell(3, 1).string('row 3 string');
ws.cell(2, 1, 3, 1).style(myStyle);
ws.cell(3, 1).style({font: {underline: false}});
ws.cell(4, 1)
  .date(new Date())
  .style({numberFormat: 'yyyy-mm-dd'});
// Since dates are stored as numbers in Excel, use the numberFormat option of the styles to set the date format as well.
```

## Comments
Comments (called "Notes" in Office 365; `.note()` is the same method) can be added to cells with some options.
Office 365 threaded comments are added with `.threadedComment()` (see Cells).

```
var wb = new xl.Workbook();
var ws = wb.addWorksheet('Sheet 1');
ws.cell(1, 1).comment('My Basic Comment');
ws.cell(2, 1).string('Cell A2').comment('My custom comment', {
  fillColor: '#ABABAB', // default #FFFFE1
  height: '100pt', // default 69pt
  width: '160pt', // default 104pt
  marginLeft: '200pt', // default is calculated from column
  marginTop: '120pt', // default is calculated from row
  visibility: 'visible', // default hidden
  zIndex: '2', // default 1
})
```

## Tables

```javascript
// data rows 3-4; the table writes the header names and the totals row itself
ws.addTable({
  ref: 'B2:E5', // header row, data rows, totals row
  name: 'Sales', // default Table1, Table2, ...
  style: 'TableStyleMedium9', // default; 'none' or TableStyleLight1-21, Medium1-28, Dark1-11
  totalsRow: true, // default false
  columns: [
    { name: 'Item', totalsRowLabel: 'Total' },
    { name: 'Qty', totalsRowFunction: 'sum' }, // sum, average, count, countNums, max, min, stdDev, var, custom (with totalsRowFormula)
    { name: 'Price', totalsRowFunction: 'average' },
    { name: 'Value', formula: '[@Qty]*[@Price]', totalsRowFunction: 'sum' }, // calculated column
  ],
  // also: headerRow (default true), autoFilter (default true), showRowStripes (default true), showColumnStripes, showFirstColumn, showLastColumn
});
```

## Charts

```javascript
ws.addChart({
  type: 'column', // column, bar, line, pie, scatter, area
  title: 'Sales',
  series: [
    { name: '=Sheet1!$B$1', categories: 'A2:A13', values: 'B2:B13' }, // ranges without a sheet name refer to this sheet
    { name: 'Costs', categories: 'A2:A13', values: 'C2:C13', color: '#C00000' },
  ],
  xAxis: { title: 'Month' },
  yAxis: { title: 'Amount' },
  legend: 'bottom', // right (default), left, top, bottom, none
  grouping: 'stacked', // column/bar: clustered (default), stacked, percentStacked; line/area: standard (default), stacked, percentStacked
  position: { from: { col: 5, row: 2 }, to: { col: 13, row: 18 } }, // like images; "to" defaults to 8 columns x 15 rows
});
```

## Sparklines (Office 365)

```javascript
var wb = new xl.Workbook({ compatibility: 'office365' });
ws.addSparkline({
  location: 'F2', // the cell that shows the sparkline
  range: 'A2:E2', // the data
  type: 'line', // line (default), column, winLoss
  markers: true, // also high, low, first, last, negative
  color: '#1F4E78', // also negativeColor, axisColor, markersColor, firstColor, lastColor, highColor, lowColor
  displayEmptyCellsAs: 'gap', // gap (default), zero, span
});
```

## Images

Adds and image to the worksheet.  
currently on 'picture' type is supported  
positioning has 3 types, 'absoluteAnchor', 'oneCellAnchor', 'twoCellAnchor'  
absoluteAnchor takes two position elements in either EMUs or measurements in cm, mm, or in  
Measurements are a number immediately followed by the unit, e.g. `10mm`, `0.5in` or `.5mm`; anything else throws a TypeError.  
Supported image files: png, jpeg, gif, bmp, tiff, svg, webp, ico, heic/heif, jp2 and the other formats
[image-size](https://www.npmjs.com/package/image-size) can measure. Other files throw a TypeError.  
x:0, y:0 is top left corner of worksheet  
oneCellAnchor and twoCellAnchor types will take positional objects:

```javascript
{  
	'col': 1, \\ left side of image will be placed on left edge of this column
	'colOff': '.5mm', \\ offset from left edge of column as EMU or measurment in cm, mm or in
	'row': 1, \\top of image will be place on the top edge of this row
	'rowOff': '.1in' or string \\ offset from top edge or row as EMU or measurement in cm, mm or in
}
```

position type of oneCellAnchor will take a single "from" position  
position type of twoCellAnchor will take a "from" and "to" position  
specifying a twoCellAnchor will automatically adjust the image to fit within the bounds of the two anchors.

```javascript
ws.addImage({
  path: './screenshot2.jpeg',
  type: 'picture',
  position: {
    type: 'absoluteAnchor',
    x: '1in',
    y: '2in',
  },
});

ws.addImage({
  path: './screenshot1.jpg',
  type: 'picture',
  position: {
    type: 'oneCellAnchor',
    from: {
      col: 1,
      colOff: '0.5in',
      row: 1,
      rowOff: 0,
    },
  },
});

ws.addImage({
  path: './screenshot1.png',
  type: 'picture',
  position: {
    type: 'twoCellAnchor',
    from: {
      col: 1,
      colOff: 0,
      row: 10,
      rowOff: 0,
    },
    to: {
      col: 4,
      colOff: 0,
      row: 13,
      rowOff: 0,
    },
  },
});
```

You can also pass buffer with loaded to memory image:

```javascript
ws.addImage({
  image: fs.readFileSync(path.resolve(__dirname, '../sampleFiles/logo.png')),
  name: 'logo', // name is not required param
  type: 'picture',
  position: {
    type: 'absoluteAnchor',
    x: '1in',
    y: '2in',
  },
});
```

## Development

```bash
npm test          # unit tests (node:test)
npm run lint      # ESLint
npm run cover     # unit tests with coverage (c8)
./validate.sh Excel.xlsx               # validate a file with the Open XML SDK (Office2007, Office2013, Microsoft365)
./validate.sh Excel.xlsx Office2016    # or for specific Office versions
```

An external harness in [`harness/`](harness) checks the generated files with the Open XML SDK,
openpyxl and headless LibreOffice (open, recalculate, edit, save, re-open).

### Repository layout

| Path | Contents |
|---|---|
| `source/` | the library (the only folder published to npm) |
| `tests/` | unit tests (`npm test`) |
| `sampleFiles/`, `sample.js` | sample workbook and its assets |
| `scripts/` | maintenance scripts (`npm run docs:compatibility`) |
| `validate.sh` | Open XML SDK validation of a single `.xlsx` file |
| `harness/` | external test harness (Python + Node), see [`harness/README.md`](harness/README.md) |
| `reports/baseline-1.8.2/` | test, coverage and sample output of the unchanged 1.8.2 code, for comparison |

