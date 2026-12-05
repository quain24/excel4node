const types = require('../../types/index.js');
const CTColor = require('./ctColor.js');

class Fill { //§18.8.20 fill (Fill)

    /** 
     * @class Fill
     * @desc Excel Fill: pattern fills (§18.8.32) and gradient fills (§18.8.24)
     * @param {Object} opts
     * @param {String} opts.type Type of Excel fill: 'pattern', 'gradient' or 'none'
     * @param {String} opts.patternType §18.18.55 ST_PatternType
     * @param {String} opts.fgColor Foreground colour
     * @param {String} opts.bgColor Background colour
     * @param {String} opts.gradientType Gradient: 'linear' (default) or 'path'
     * @param {Number} opts.degree Gradient: angle of a linear gradient
     * @param {Number} opts.left Gradient: inner rectangle of a path gradient, 0 to 1 (also right, top, bottom)
     * @param {Array} opts.stops Gradient: at least two { position: 0 to 1 ascending, color }
     * @returns {Fill}
     */
    constructor(opts) {
        if (['pattern', 'gradient', 'none'].indexOf(opts.type) >= 0) {
            this.type = opts.type;
        } else {
            throw new TypeError('Fill type must be one of pattern, gradient or none.');
        }

        switch (this.type) {
            case 'gradient': //§18.8.24
                this.setGradient(opts);
                break;

            case 'pattern': //§18.8.32
                if (opts.bgColor !== undefined) {
                    this.bgColor = new CTColor(opts.bgColor);
                }

                if (opts.fgColor !== undefined) {
                    this.fgColor = new CTColor(opts.fgColor);
                }

                if (opts.patternType !== undefined) {
                    types.fillPattern.validate(opts.patternType) === true ? this.patternType = opts.patternType : null;
                }
                break;

            case 'none':
                this.patternType = 'none';
                break;
        }
    }

    setGradient(opts) {
        const fail = (why) => {
            throw new TypeError(`Invalid gradient fill: ${why}`);
        };
        if (opts.gradientType !== undefined) {
            if (['linear', 'path'].indexOf(opts.gradientType) < 0) {
                fail('gradientType must be linear or path');
            }
            this.gradientType = opts.gradientType;
        }
        if (opts.degree !== undefined) {
            if (typeof opts.degree !== 'number') {
                fail('degree must be a number');
            }
            this.degree = opts.degree;
        }
        ['left', 'right', 'top', 'bottom'].forEach((side) => {
            if (opts[side] !== undefined) {
                if (typeof opts[side] !== 'number' || opts[side] < 0 || opts[side] > 1) {
                    fail(`${side} must be a number from 0 to 1`);
                }
                this[side] = opts[side];
            }
        });
        if (!(opts.stops instanceof Array) || opts.stops.length < 2) {
            fail('stops must be an array of at least two { position, color }');
        }
        let last = -1;
        this.stops = opts.stops.map((s) => {
            if (typeof s.position !== 'number' || s.position < 0 || s.position > 1 || s.position < last) {
                fail('stop positions must be numbers from 0 to 1 in ascending order');
            }
            last = s.position;
            if (typeof s.color !== 'string') {
                fail('every stop needs a color');
            }
            return { position: s.position, color: new CTColor(s.color) };
        });
    }

    /** 
     * @func Fill.toObject
     * @desc Converts the Fill instance to a javascript object
     * @returns {Object}
     */
    toObject() {
        let obj = {};

        this.type !== undefined ? obj.type = this.type : null;
        this.bgColor !== undefined ? obj.bgColor = this.bgColor.toObject() : null;
        this.fgColor !== undefined ? obj.fgColor = this.fgColor.toObject() : null;
        this.patternType !== undefined ? obj.patternType = this.patternType : null;
        if (this.type === 'gradient') {
            ['gradientType', 'degree', 'left', 'right', 'top', 'bottom'].forEach((k) => {
                this[k] !== undefined ? obj[k] = this[k] : null;
            });
            obj.stops = this.stops.map((s) => ({ position: s.position, color: s.color.toObject() }));
        }

        return obj;
    }

    /**
     * @alias Fill.addToXMLele
     * @desc When generating Workbook output, attaches style to the styles xml file
     * @func Fill.addToXMLele
     * @param {xmlbuilder.Element} ele Element object of the xmlbuilder module
     */
    addToXMLele(fXML) {
        if (this.type === 'gradient') {
            const g = fXML.ele('gradientFill');
            this.gradientType === 'path' ? g.att('type', 'path') : null;
            ['degree', 'left', 'right', 'top', 'bottom'].forEach((k) => {
                this[k] !== undefined ? g.att(k, this[k]) : null;
            });
            this.stops.forEach((s) => s.color.addToXMLele(g.ele('stop').att('position', s.position)));
            return;
        }
        let pFill = fXML.ele('patternFill').att('patternType', this.patternType);

        if (this.fgColor instanceof CTColor) {
            pFill.ele('fgColor').att(this.fgColor.type, this.fgColor.xmlValue);
        }

        if (this.bgColor instanceof CTColor) {
            pFill.ele('bgColor').att(this.bgColor.type, this.bgColor.xmlValue);
        }
    }
}

module.exports = Fill;
