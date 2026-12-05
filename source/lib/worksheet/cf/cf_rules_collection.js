const CfRule = require('./cf_rule');

// -----------------------------------------------------------------------------

class CfRulesCollection { // §18.3.1.18 conditionalFormatting (Conditional Formatting)
    constructor() {
        // rules are indexed by cell refs
        this.rulesBySqref = {};
    }

    get count() {
        return Object.keys(this.rulesBySqref).length;
    }

    add(sqref, ruleConfig) {
        return this.addRule(sqref, new CfRule(ruleConfig));
    }

    addRule(sqref, rule) {
        let rules = this.rulesBySqref[sqref] || [];
        rules.push(rule);
        this.rulesBySqref[sqref] = rules;
        return this;
    }

    /** All rules as [sqref, rule] pairs */
    get entries() {
        const out = [];
        Object.keys(this.rulesBySqref).forEach((sqref) => this.rulesBySqref[sqref].forEach((rule) => out.push([sqref, rule])));
        return out;
    }

    addToXMLele(ele) {
        Object.keys(this.rulesBySqref).forEach((sqref) => {
            let thisEle = ele.ele('conditionalFormatting').att('sqref', sqref);
            this.rulesBySqref[sqref].forEach((rule) => {
                rule.addToXMLele(thisEle);
            });
            thisEle.up();
        });
    }

    /**
     * Office 365 extension part for extended data bars (x14:conditionalFormattings), or nothing
     * @param {xmlbuilder.Element} extLst worksheet extLst element
     */
    addX14ToXMLele(extLst) {
        const extended = this.entries.filter(([, rule]) => rule.extended);
        if (extended.length === 0) {
            return;
        }
        // streamed XML: close every element with up()
        const ext = extLst.ele('ext')
            .att('xmlns:x14', 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main')
            .att('uri', '{78C0D931-6437-407d-A8EE-F0AAD7539E65}');
        const list = ext.ele('x14:conditionalFormattings');
        extended.forEach(([sqref, rule]) => {
            const cf = list.ele('x14:conditionalFormatting').att('xmlns:xm', 'http://schemas.microsoft.com/office/excel/2006/main');
            rule.addX14ToXMLele(cf);
            cf.ele('xm:sqref').text(sqref).up();
            cf.up();
        });
        list.up();
        ext.up();
    }

    get hasX14() {
        return this.entries.some(([, rule]) => rule.extended);
    }
}


module.exports = CfRulesCollection;
