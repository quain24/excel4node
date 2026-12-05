//§ST_PaneState (Pane State)

function items() {
    let opts = ['split', 'frozen', 'frozenSplit'];
    opts.forEach((o, i) => {
        this[o] = i + 1;
    });
}


items.prototype.validate = function (val) {
    if (this[val] === undefined) {
        let opts = [];
        for (let name in this) {
            if (Object.prototype.hasOwnProperty.call(this, name)) {
                opts.push(name);
            }
        }
        throw new TypeError('Invalid value for sheetView.pane.state; Value must be one of ' + opts.join(', '));
    } else {
        return true;
    }
};

module.exports = new items();