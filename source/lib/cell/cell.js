const utils = require('../utils.js');

// §18.3.1.4 c (Cell)
class Cell {
    /**
   * Create an Excel Cell
   * @private
   * @param {Number} row Row of cell.
   * @param {Number} col Column of cell
   */
    constructor(row, col) {
        if (row <= 0) throw 'Row parameter must not be zero or negative.';
        if (col <= 0) throw 'Col parameter must not be zero or negative.';
        this.r = `${utils.getExcelAlpha(col)}${row}`; // 'r' attribute
        this.s = 0; // 's' attribute refering to style index
        this.t = null; // 't' attribute stating Cell data type - §18.18.11 ST_CellType (Cell Type)
        this.f = null; // 'f' child element used for formulas
        this.v = null; // 'v' child element for values
        this.vm = null; // 'vm' attribute: rich value (image in cell), Office 365
        this.row = row; // used internally throughout code. Does not go into XML
        this.col = col; // used internally throughout code. Does not go into XML
    }

    string(index) {
        this.vm = null;
        this.t = 's';
        this.v = index;
        this.f = null;
    }

    number(val) {
        this.vm = null;
        this.t = 'n';
        this.v = val;
        this.f = null;
    }

    formula(formula, spill = false) {
        this.vm = null;
        this.t = null;
        this.v = null;
        this.f = formula;
        this.spill = spill; // spill (dynamic array) formula, Office 365
    }

    bool(val) {
        this.vm = null;
        this.t = 'b';
        this.v = val;
        this.f = null;
    }

    date(dt) {
        this.vm = null;
        this.t = null;
        this.v = utils.getExcelTS(dt);
        this.f = null;
    }

    richValue(index) {
        // image in cell (Office 365): error value #VALUE! linked to rich value index (vm is 1-based)
        this.t = 'e';
        this.v = '#VALUE!';
        this.f = null;
        this.vm = index + 1;
    }

    style(sId) {
        this.s = sId;
    }

    addToXMLele(ele) {
        if (this.v === null && this.is === null) {
            return;
        }

        let cEle = ele.ele('c').att('r', this.r).att('s', this.s);
        if (this.vm !== null) {
            cEle.att('vm', this.vm);
        }
        const spill = this.f !== null && this.spill === true;
        if (spill) {
            cEle.att('cm', 1); // first cellMetadata entry of xl/metadata.xml (XLDAPR)
        }
        if (this.t !== null) {
            cEle.att('t', this.t);
        }
        if (this.f !== null) {
            const fEle = cEle.ele('f');
            if (spill) {
                fEle.att('t', 'array').att('ref', this.r);
            }
            fEle.txt(this.f).up();
        }
        if (this.v !== null) {
            cEle.ele('v').txt(this.v).up();
        }
        cEle.up();
    }
}

module.exports = Cell;
