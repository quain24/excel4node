const xmlbuilder = require('xmlbuilder');
const utils = require('../../utils.js');
const formulas = require('../../formula/index.js');
const { validateDefinedName } = require('../../classes/definedNameCollection.js');

// Built-in table styles (§18.8.42 tableStyle; Excel's TableStyleLight1-21, Medium1-28, Dark1-11)
const STYLES = new Set([
    ...Array.from({ length: 21 }, (_, i) => `TableStyleLight${i + 1}`),
    ...Array.from({ length: 28 }, (_, i) => `TableStyleMedium${i + 1}`),
    ...Array.from({ length: 11 }, (_, i) => `TableStyleDark${i + 1}`),
]);
// ST_TotalsRowFunction (§18.18.80) -> SUBTOTAL function number used in the totals row cell
const TOTALS = { sum: 109, average: 101, count: 103, countNums: 102, max: 104, min: 105, stdDev: 107, var: 110, custom: null };

const fail = (why) => {
    throw new TypeError(`addTable: ${why}`);
};

function parseRange(ref) {
    const m = /^\$?([A-Za-z]{1,3})\$?([0-9]+):\$?([A-Za-z]{1,3})\$?([0-9]+)$/.exec(String(ref));
    if (!m) {
        fail(`ref ${JSON.stringify(ref)} must be a range such as A1:C10`);
    }
    const a = utils.getExcelRowCol(m[1] + m[2]);
    const b = utils.getExcelRowCol(m[3] + m[4]);
    return { r1: Math.min(a.row, b.row), c1: Math.min(a.col, b.col), r2: Math.max(a.row, b.row), c2: Math.max(a.col, b.col) };
}

const overlaps = (a, b) => !(a.r2 < b.r1 || a.r1 > b.r2 || a.c2 < b.c1 || a.c1 > b.c2);
const rangeRef = (r) => `${utils.getExcelCellRef(r.r1, r.c1)}:${utils.getExcelCellRef(r.r2, r.c2)}`;

class Table { // §18.5.1.2 table
    /**
     * @param {Worksheet} ws
     * @param {Object} opts See Worksheet.addTable
     */
    constructor(ws, opts) {
        const wb = ws.wb;
        this.ws = ws;
        this.range = parseRange(opts.ref);
        this.ref = rangeRef(this.range);
        this.headerRow = opts.headerRow !== false;
        this.totalsRow = opts.totalsRow === true;
        this.autoFilter = this.headerRow && opts.autoFilter !== false;
        const dataRows = this.range.r2 - this.range.r1 + 1 - (this.headerRow ? 1 : 0) - (this.totalsRow ? 1 : 0);
        if (dataRows < 1) {
            fail('the range needs at least one data row');
        }

        // name: unique across tables and defined names of the workbook, Excel name rules
        this.id = wb.tables.length + 1;
        let name = opts.name;
        if (name === undefined) {
            let n = this.id;
            while (Table.nameTaken(wb, `Table${n}`)) {
                n++;
            }
            name = `Table${n}`;
        }
        try {
            validateDefinedName(name);
        } catch (e) {
            fail(e.message);
        }
        if (Table.nameTaken(wb, name)) {
            fail(`name ${JSON.stringify(name)} is already used by a table or defined name`);
        }
        this.name = name;

        ws.tables.forEach((other) => {
            if (overlaps(this.range, other.range)) {
                fail(`${this.ref} overlaps table ${other.name} (${other.ref})`);
            }
        });
        ws.mergedCells.forEach((m) => {
            if (overlaps(this.range, parseRange(m))) {
                fail(`${this.ref} overlaps merged cells ${m}`);
            }
        });

        this.style = opts.style === undefined ? 'TableStyleMedium9' : opts.style;
        if (this.style !== 'none' && !STYLES.has(this.style)) {
            fail(`style must be none or a built-in style such as TableStyleMedium9; got ${JSON.stringify(this.style)}`);
        }
        this.showFirstColumn = opts.showFirstColumn === true;
        this.showLastColumn = opts.showLastColumn === true;
        this.showRowStripes = opts.showRowStripes !== false;
        this.showColumnStripes = opts.showColumnStripes === true;

        const width = this.range.c2 - this.range.c1 + 1;
        const columns = opts.columns || [];
        if (opts.columns !== undefined && columns.length !== width) {
            fail(`${width} columns expected for ${this.ref}, got ${columns.length}`);
        }
        this.columns = Array.from({ length: width }, (_, i) => {
            const c = columns[i] || {};
            const colName = c.name !== undefined ? c.name : (this.headerRow ? Table.headerText(ws, this.range.r1, this.range.c1 + i) : undefined) || `Column${i + 1}`;
            if (typeof colName !== 'string' || colName === '') {
                fail('column names must be non-empty strings');
            }
            if (c.totalsRowFunction !== undefined && !Object.prototype.hasOwnProperty.call(TOTALS, c.totalsRowFunction)) {
                fail(`totalsRowFunction must be one of ${Object.keys(TOTALS).join(', ')}`);
            }
            if (c.totalsRowFunction === 'custom' && typeof c.totalsRowFormula !== 'string') {
                fail('totalsRowFunction custom needs a totalsRowFormula');
            }
            const where = `${ws.name} table ${this.name} column ${colName}`;
            return {
                id: i + 1,
                name: colName,
                formula: c.formula !== undefined ? formulas.prepare(wb, Table.qualify(name, String(c.formula).replace(/^=/, '')), where) : undefined,
                totalsRowFunction: c.totalsRowFunction,
                totalsRowFormula: c.totalsRowFormula !== undefined ? formulas.prepare(wb, Table.qualify(name, String(c.totalsRowFormula).replace(/^=/, '')), where) : undefined,
                totalsRowLabel: c.totalsRowLabel,
            };
        });
        const lower = this.columns.map((c) => c.name.toLowerCase());
        if (new Set(lower).size !== lower.length) {
            fail('column names must be unique (ignoring case)');
        }
    }

    /**
     * Writes structured references in full, the form Excel files use and LibreOffice understands:
     * [@Col] and Table[@Col] -> Table[[#This Row],[Col]], [@[Col name]] -> Table[[#This Row],[Col name]], [Col] -> Table[Col].
     * Text in "quotes" and 'sheet names' are not changed; references with a table name are kept.
     * @param {String} table Table name used for references without one
     * @param {String} formula
     * @returns {String}
     */
    static qualify(table, formula) {
        const col = (x) => (x.startsWith('[') ? x : `[${x}]`);
        let out = '';
        let i = 0;
        while (i < formula.length) {
            const ch = formula[i];
            if (ch === '"' || ch === '\'') {
                let j = i + 1;
                while (j < formula.length && !(formula[j] === ch && formula[j + 1] !== ch)) {
                    j += formula[j] === ch ? 2 : 1;
                }
                out += formula.slice(i, j + 1);
                i = j + 1;
            } else if (ch === '[') {
                let depth = 0;
                let j = i;
                for (; j < formula.length; j++) {
                    if (formula[j] === '[') {
                        depth++;
                    } else if (formula[j] === ']' && --depth === 0) {
                        break;
                    }
                }
                const inner = formula.slice(i + 1, j);
                const hasTableName = i > 0 && /[A-Za-z0-9_.\\]/.test(formula[i - 1]);
                if (inner.startsWith('@')) {
                    out += `${hasTableName ? '' : table}[[#This Row],${col(inner.slice(1))}]`;
                } else if (hasTableName) {
                    out += `[${inner}]`;
                } else {
                    out += `${table}[${inner}]`;
                }
                i = j + 1;
            } else {
                out += ch;
                i++;
            }
        }
        return out;
    }

    static nameTaken(wb, name) {
        const n = name.toLowerCase();
        return wb.tables.some((t) => t.name.toLowerCase() === n) ||
            wb.definedNameCollection.items.some((d) => typeof d.name === 'string' && d.name.toLowerCase() === n);
    }

    static headerText(ws, row, col) {
        const cell = ws.cells[utils.getExcelCellRef(row, col)];
        if (cell && cell.t === 's' && typeof ws.wb.sharedStrings[cell.v] === 'string') {
            return ws.wb.sharedStrings[cell.v];
        }
        return undefined;
    }

    /** Writes header names, calculated column formulas and the totals row into the worksheet cells */
    writeCells() {
        const { r1, r2, c1 } = this.range;
        const firstData = this.headerRow ? r1 + 1 : r1;
        const lastData = this.totalsRow ? r2 - 1 : r2;
        this.columns.forEach((col, i) => {
            const c = c1 + i;
            if (this.headerRow) {
                this.ws.cell(r1, c).string(col.name);
            }
            if (col.formula !== undefined) {
                for (let r = firstData; r <= lastData; r++) {
                    this.ws.cell(r, c).formula(col.formula, { dynamic: false });
                }
            }
            if (this.totalsRow) {
                if (col.totalsRowLabel !== undefined) {
                    this.ws.cell(r2, c).string(String(col.totalsRowLabel));
                } else if (col.totalsRowFunction === 'custom') {
                    this.ws.cell(r2, c).formula(col.totalsRowFormula, { dynamic: false });
                } else if (col.totalsRowFunction !== undefined) {
                    this.ws.cell(r2, c).formula(`SUBTOTAL(${TOTALS[col.totalsRowFunction]},${this.name}[${col.name}])`, { dynamic: false });
                }
            }
        });
    }

    get partName() {
        return `xl/tables/table${this.id}.xml`;
    }

    toXML() {
        const { r1, c1, r2, c2 } = this.range;
        const xml = xmlbuilder.create('table', { 'version': '1.0', 'encoding': 'UTF-8', 'standalone': true, 'allowSurrogateChars': true })
            .att('xmlns', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
            .att('id', this.id)
            .att('name', this.name)
            .att('displayName', this.name)
            .att('ref', this.ref);
        if (!this.headerRow) {
            xml.att('headerRowCount', 0);
        }
        if (this.totalsRow) {
            xml.att('totalsRowCount', 1);
        } else {
            xml.att('totalsRowShown', 0); // as Excel writes for tables without a totals row
        }
        if (this.autoFilter) {
            xml.ele('autoFilter').att('ref', rangeRef({ r1, c1, r2: this.totalsRow ? r2 - 1 : r2, c2 }));
        }
        const cols = xml.ele('tableColumns').att('count', this.columns.length);
        this.columns.forEach((col) => {
            const c = cols.ele('tableColumn').att('id', col.id).att('name', col.name);
            if (this.totalsRow && col.totalsRowLabel !== undefined) {
                c.att('totalsRowLabel', String(col.totalsRowLabel));
            } else if (this.totalsRow && col.totalsRowFunction !== undefined) {
                c.att('totalsRowFunction', col.totalsRowFunction);
            }
            if (col.formula !== undefined) {
                c.ele('calculatedColumnFormula').text(col.formula);
            }
            if (this.totalsRow && col.totalsRowFunction === 'custom') {
                c.ele('totalsRowFormula').text(col.totalsRowFormula);
            }
        });
        const info = xml.ele('tableStyleInfo');
        if (this.style !== 'none') {
            info.att('name', this.style);
        }
        info.att('showFirstColumn', this.showFirstColumn ? 1 : 0)
            .att('showLastColumn', this.showLastColumn ? 1 : 0)
            .att('showRowStripes', this.showRowStripes ? 1 : 0)
            .att('showColumnStripes', this.showColumnStripes ? 1 : 0);
        return xml.doc().end();
    }
}

module.exports = Table;
