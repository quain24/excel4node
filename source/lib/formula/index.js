const { PREFIXES, SPILL } = require('./functions.js');

const isIdentChar = (ch) => /[A-Za-z0-9_.\\]/.test(ch);

/**
 * Function calls in a formula, skipping "text", 'sheet names' and [table references].
 * @param {String} formula
 * @returns {Array<{start: Number, end: Number, text: String, name: String, prefixed: Boolean}>}
 *   text is the call name as written, name is the upper-case name without _xlfn./_xlws. prefix
 */
function functionCalls(formula) {
    const calls = [];
    let i = 0;
    while (i < formula.length) {
        const ch = formula[i];
        if (ch === '"' || ch === '\'') {
            // quoted text or sheet name; a doubled quote is an escaped quote
            i++;
            while (i < formula.length) {
                if (formula[i] === ch && formula[i + 1] === ch) {
                    i += 2;
                } else if (formula[i] === ch) {
                    break;
                } else {
                    i++;
                }
            }
            i++;
        } else if (ch === '[') {
            let depth = 0;
            while (i < formula.length) {
                if (formula[i] === '[') {
                    depth++;
                } else if (formula[i] === ']' && --depth === 0) {
                    break;
                }
                i++;
            }
            i++;
        } else if (isIdentChar(ch) && (i === 0 || !isIdentChar(formula[i - 1]))) {
            let end = i;
            while (end < formula.length && isIdentChar(formula[end])) {
                end++;
            }
            if (formula[end] === '(') {
                const text = formula.slice(i, end);
                const name = text.toUpperCase().replace(/^_XLFN\.(_XLWS\.)?/, '');
                calls.push({ start: i, end, text, name, prefixed: /^_xlfn\./i.test(text) });
            }
            i = end;
        } else {
            i++;
        }
    }
    return calls;
}

/**
 * @returns {Array<String>} newer functions used (added after the Excel 2007 format), upper case, no prefix
 */
function newerFunctions(formula) {
    return [...new Set(functionCalls(formula).filter((c) => PREFIXES[c.name] !== undefined).map((c) => c.name))];
}

/**
 * Adds the _xlfn. (or _xlfn._xlws.) prefix that Excel stores for newer functions. Already prefixed calls are kept.
 */
function addPrefixes(formula) {
    let out = '';
    let last = 0;
    for (const call of functionCalls(formula)) {
        if (!call.prefixed && PREFIXES[call.name] !== undefined) {
            out += formula.slice(last, call.start) + PREFIXES[call.name] + call.text;
            last = call.end;
        }
    }
    return out + formula.slice(last);
}

/**
 * @returns {Boolean} true if the formula uses a function that returns an array (spill formula)
 */
function usesSpillFunction(formula) {
    return functionCalls(formula).some((c) => SPILL.has(c.name));
}

/**
 * Prepares a formula for the workbook's compatibility mode.
 * office365: adds prefixes. legacy: unchanged, newer functions are reported to the logger.
 * @param {Workbook} wb
 * @param {String} formula
 * @param {String} where Description for the warning, e.g. 'Sheet1!A1'
 */
function prepare(wb, formula, where) {
    if (typeof formula !== 'string') {
        return formula;
    }
    if (wb.compatibility === 'office365') {
        return addPrefixes(formula);
    }
    const newer = newerFunctions(formula);
    if (newer.length > 0) {
        wb.logger.warn(`Formula in ${where} uses ${newer.join(', ')}, which older Excel does not have. Use { compatibility: 'office365' } to write it for Office 365.`);
    }
    return formula;
}

module.exports = { functionCalls, newerFunctions, addPrefixes, usesSpillFunction, prepare };
