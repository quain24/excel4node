//§22.9.2.12 ST_PositiveUniversalMeasure (Positive Universal Measurement)

function measure() {
}

measure.prototype.validate = function (val) {
    // XSD pattern [0-9]+(\.[0-9]+)?(mm|cm|in|pt|pc|pi); XSD patterns match the whole value
    if (typeof val !== 'string' || !/^[0-9]+(\.[0-9]+)?(mm|cm|in|pt|pc|pi)$/.test(val)) {
        throw new TypeError('Invalid value for universal positive measure. Value must a positive Float immediately followed by unit of measure from list mm, cm, in, pt, pc, pi. i.e. 10.5cm');
    } else {
        return true;
    }
};

module.exports = new measure();