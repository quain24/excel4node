// Conditional formatting rule types (§18.18.12 ST_CfType).
// dxf: the rule applies a cell style (dxfId); required: options the rule needs.
module.exports = {
    expression: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority', 'formula'] },
    cellIs: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority', 'operator', 'formulas'] },
    containsText: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority', 'text'] },
    notContainsText: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority', 'text'] },
    beginsWith: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority', 'text'] },
    endsWith: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority', 'text'] },
    containsBlanks: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority'] },
    notContainsBlanks: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority'] },
    containsErrors: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority'] },
    notContainsErrors: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority'] },
    top10: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority', 'rank'] },
    aboveAverage: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority'] },
    duplicateValues: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority'] },
    uniqueValues: { supported: true, dxf: true, requiredProps: ['dxfId', 'priority'] },
    colorScale: { supported: true, dxf: false, requiredProps: ['priority'] },
    dataBar: { supported: true, dxf: false, requiredProps: ['priority'] },
    iconSet: { supported: true, dxf: false, requiredProps: ['priority'] },
    timePeriod: { supported: false },
};
