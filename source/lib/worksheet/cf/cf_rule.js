const { randomUUID } = require('crypto');
const CF_RULE_TYPES = require('./cf_rule_types');
const CTColor = require('../../style/classes/ctColor.js');

const OPERATORS = ['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'];
const CFVO_TYPES = ['min', 'max', 'num', 'percent', 'percentile', 'formula']; // §18.18.13 ST_CfvoType
const ICON_SETS = ['3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs', '3Symbols', '3Symbols2',
    '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters']; // §18.18.42
const DEFAULT_THRESHOLDS = { 3: [0, 33, 67], 4: [0, 25, 50, 75], 5: [0, 20, 40, 60, 80] };
// Excel's default colours
const SCALE_COLORS = { 2: ['FFFF7128', 'FFFFEF9C'], 3: ['FFF8696B', 'FFFFEB84', 'FF63BE7B'] };
const DATA_BAR_COLOR = 'FF638EC6';
const DATA_BAR_EXTENDED = ['negativeColor', 'borderColor', 'axisColor', 'solid'];

const quote = (text) => `"${text.replace(/"/g, '""')}"`;
const TEXT_RULES = {
    containsText: { operator: 'containsText', formula: (cell, text) => `NOT(ISERROR(SEARCH(${quote(text)},${cell})))` },
    notContainsText: { operator: 'notContains', formula: (cell, text) => `ISERROR(SEARCH(${quote(text)},${cell}))` },
    beginsWith: { operator: 'beginsWith', formula: (cell, text) => `LEFT(${cell},${text.length})=${quote(text)}` },
    endsWith: { operator: 'endsWith', formula: (cell, text) => `RIGHT(${cell},${text.length})=${quote(text)}` },
};
const FIXED_FORMULAS = {
    containsBlanks: (cell) => `LEN(TRIM(${cell}))=0`,
    notContainsBlanks: (cell) => `LEN(TRIM(${cell}))>0`,
    containsErrors: (cell) => `ISERROR(${cell})`,
    notContainsErrors: (cell) => `NOT(ISERROR(${cell}))`,
};

const fail = (why) => {
    throw new TypeError(`Conditional formatting rule: ${why}`);
};

function cfvo(step, what) {
    if (!step || CFVO_TYPES.indexOf(step.type) < 0) {
        fail(`${what} type must be one of ${CFVO_TYPES.join(', ')}`);
    }
    if (['min', 'max'].indexOf(step.type) < 0 && step.value === undefined) {
        fail(`${what} of type ${step.type} needs a value`);
    }
    return { type: step.type, value: step.value === undefined ? 0 : step.value };
}

class CfRule { // §18.3.1.10 cfRule (Conditional Formatting Rule)
    /**
     * @param {Object} ruleConfig Rule options (see README). firstCell: top-left cell of the range, used in generated formulas.
     */
    constructor(ruleConfig) {
        this.type = ruleConfig.type;
        this.priority = ruleConfig.priority;
        this.formula = ruleConfig.formula;
        this.dxfId = ruleConfig.dxfId;

        let foundType = CF_RULE_TYPES[this.type];
        if (!foundType) {
            throw new TypeError('"' + this.type + '" is not a valid conditional formatting rule type');
        }
        if (!foundType.supported) {
            throw new TypeError('Conditional formatting type "' + this.type + '" is not yet supported');
        }

        const firstCell = ruleConfig.firstCell || 'A1';
        if (this.type === 'cellIs') {
            if (OPERATORS.indexOf(ruleConfig.operator) < 0) {
                fail(`operator must be one of ${OPERATORS.join(', ')}`);
            }
            this.operator = ruleConfig.operator;
            const formulas = ruleConfig.formulas !== undefined ? ruleConfig.formulas : (ruleConfig.formula !== undefined ? [ruleConfig.formula] : undefined);
            this.formulas = formulas === undefined ? undefined : formulas.map(String);
            this.formula = undefined;
        } else if (TEXT_RULES[this.type]) {
            if (typeof ruleConfig.text !== 'string' || ruleConfig.text === '') {
                fail(`${this.type} needs text`);
            }
            this.text = ruleConfig.text;
            this.operator = TEXT_RULES[this.type].operator;
            this.formula = TEXT_RULES[this.type].formula(firstCell, this.text);
        } else if (FIXED_FORMULAS[this.type]) {
            this.formula = FIXED_FORMULAS[this.type](firstCell);
        } else if (this.type === 'top10') {
            if (!Number.isInteger(ruleConfig.rank) || ruleConfig.rank < 1) {
                fail('top10 rank must be a positive integer');
            }
            this.rank = ruleConfig.rank;
            this.percent = ruleConfig.percent === true;
            this.bottom = ruleConfig.bottom === true;
        } else if (this.type === 'aboveAverage') {
            this.aboveAverage = ruleConfig.aboveAverage;
            this.equalAverage = ruleConfig.equalAverage;
            this.stdDev = ruleConfig.stdDev;
        } else if (this.type === 'colorScale') {
            const steps = ruleConfig.steps || [{ type: 'min' }, { type: 'percentile', value: 50 }, { type: 'max' }];
            if (!(steps instanceof Array) || steps.length < 2 || steps.length > 3) {
                fail('colorScale needs 2 or 3 steps');
            }
            this.cfvos = steps.map((s, i) => cfvo(s, `step ${i + 1}`));
            this.colors = steps.map((s, i) => new CTColor(s.color !== undefined ? s.color : SCALE_COLORS[steps.length][i]));
        } else if (this.type === 'dataBar') {
            this.cfvos = [cfvo(ruleConfig.min || { type: 'min' }, 'min'), cfvo(ruleConfig.max || { type: 'max' }, 'max')];
            this.colors = [new CTColor(ruleConfig.color !== undefined ? ruleConfig.color : DATA_BAR_COLOR)];
            this.showValue = ruleConfig.showValue;
            if (DATA_BAR_EXTENDED.some((k) => ruleConfig[k] !== undefined)) {
                this.extended = {
                    negativeColor: ruleConfig.negativeColor !== undefined ? new CTColor(ruleConfig.negativeColor) : undefined,
                    borderColor: ruleConfig.borderColor !== undefined ? new CTColor(ruleConfig.borderColor) : undefined,
                    axisColor: ruleConfig.axisColor !== undefined ? new CTColor(ruleConfig.axisColor) : undefined,
                    solid: ruleConfig.solid === true,
                };
                this.x14Id = `{${randomUUID().toUpperCase()}}`;
            }
        } else if (this.type === 'iconSet') {
            this.iconSet = ruleConfig.iconSet !== undefined ? ruleConfig.iconSet : '3TrafficLights1';
            if (ICON_SETS.indexOf(this.iconSet) < 0) {
                fail(`iconSet must be one of ${ICON_SETS.join(', ')}`);
            }
            const count = Number(this.iconSet[0]);
            const thresholds = ruleConfig.thresholds || DEFAULT_THRESHOLDS[count].map((value) => ({ type: 'percent', value }));
            if (!(thresholds instanceof Array) || thresholds.length !== count) {
                fail(`${this.iconSet} needs ${count} thresholds`);
            }
            this.cfvos = thresholds.map((s, i) => cfvo(s, `threshold ${i + 1}`));
            this.reverse = ruleConfig.reverse;
            this.showValue = ruleConfig.showValue;
        }

        let missingProps = foundType.requiredProps.filter((prop) => this[prop] === undefined || this[prop] === null);
        if (missingProps.length) {
            throw new TypeError('Conditional formatting rule is missing required properties: ' + missingProps.join(', '));
        }
    }

    /** Colours used by the rule (for theme detection) */
    get allColors() {
        const out = (this.colors || []).slice();
        if (this.extended) {
            ['negativeColor', 'borderColor', 'axisColor'].forEach((k) => this.extended[k] ? out.push(this.extended[k]) : null);
        }
        return out;
    }

    // The worksheet XML is streamed: every element opened with ele() must be closed with up().
    addToXMLele(ele) {
        let thisRule = ele.ele('cfRule');
        thisRule.att('type', this.type);
        if (this.dxfId !== undefined) {
            thisRule.att('dxfId', this.dxfId);
        }
        if (this.priority !== undefined) {
            thisRule.att('priority', this.priority);
        }
        if (this.operator !== undefined) {
            thisRule.att('operator', this.operator);
        }
        if (this.text !== undefined) {
            thisRule.att('text', this.text);
        }
        if (this.type === 'top10') {
            this.percent ? thisRule.att('percent', 1) : null;
            this.bottom ? thisRule.att('bottom', 1) : null;
            thisRule.att('rank', this.rank);
        }
        if (this.type === 'aboveAverage') {
            this.aboveAverage === false ? thisRule.att('aboveAverage', 0) : null;
            this.equalAverage === true ? thisRule.att('equalAverage', 1) : null;
            this.stdDev !== undefined ? thisRule.att('stdDev', this.stdDev) : null;
        }

        if (this.formulas !== undefined) {
            this.formulas.forEach((f) => thisRule.ele('formula').text(f).up());
        } else if (this.formula !== undefined) {
            thisRule.ele('formula').text(this.formula).up();
        }
        const addCfvos = (parent) => this.cfvos.forEach((c) => parent.ele('cfvo').att('type', c.type).att('val', c.value).up());
        const addColor = (parent, c) => parent.ele('color').att(c.type, c.xmlValue).up();
        if (this.type === 'colorScale') {
            const cs = thisRule.ele('colorScale');
            addCfvos(cs);
            this.colors.forEach((c) => addColor(cs, c));
            cs.up();
        }
        if (this.type === 'dataBar') {
            const db = thisRule.ele('dataBar');
            this.showValue === false ? db.att('showValue', 0) : null;
            addCfvos(db);
            addColor(db, this.colors[0]);
            db.up();
            if (this.extended) {
                thisRule.ele('extLst').ele('ext')
                    .att('xmlns:x14', 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main')
                    .att('uri', '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}')
                    .ele('x14:id').text(this.x14Id).up()
                    .up()
                    .up();
            }
        }
        if (this.type === 'iconSet') {
            const is = thisRule.ele('iconSet');
            this.iconSet !== '3TrafficLights1' ? is.att('iconSet', this.iconSet) : null;
            this.showValue === false ? is.att('showValue', 0) : null;
            this.reverse === true ? is.att('reverse', 1) : null;
            addCfvos(is);
            is.up();
        }
        thisRule.up();
    }

    /**
     * Office 365 part of an extended data bar (x14:cfRule), written in the worksheet extLst
     */
    addX14ToXMLele(parent) {
        const e = this.extended;
        const rule = parent.ele('x14:cfRule').att('type', 'dataBar').att('id', this.x14Id);
        const db = rule.ele('x14:dataBar').att('minLength', 0).att('maxLength', 100);
        e.borderColor ? db.att('border', 1) : null;
        e.solid ? db.att('gradient', 0) : null;
        e.negativeColor ? db.att('negativeBarBorderColorSameAsPositive', 0) : null;
        const color = (tag, c) => db.ele(tag).att(c.type, c.xmlValue).up();
        db.ele('x14:cfvo').att('type', 'autoMin').up();
        db.ele('x14:cfvo').att('type', 'autoMax').up();
        e.borderColor ? color('x14:borderColor', e.borderColor) : null;
        if (e.negativeColor) {
            color('x14:negativeFillColor', e.negativeColor);
            color('x14:negativeBorderColor', e.negativeColor);
        }
        e.axisColor ? color('x14:axisColor', e.axisColor) : null;
        db.up();
        rule.up();
    }
}

CfRule.usesStyle = (type) => CF_RULE_TYPES[type] !== undefined && CF_RULE_TYPES[type].dxf === true;
CfRule.DATA_BAR_EXTENDED = DATA_BAR_EXTENDED;

module.exports = CfRule;
