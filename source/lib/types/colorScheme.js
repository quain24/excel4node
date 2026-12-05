function items() {
    this.opts = [//§20.1.6.2 clrScheme (Color Scheme)
        'dark 1', 
        'light 1', 
        'dark 2', 
        'light 2', 
        'accent 1', 
        'accent 2', 
        'accent 3', 
        'accent 4', 
        'accent 5', 
        'accent 6', 
        'hyperlink', 
        'followed hyperlink'
    ];
    this.opts.forEach((o, i) => {
        this[o] = i + 1;
    });
}


items.prototype.validate = function (val) {
    if (this[val.toLowerCase()] === undefined) {
        let opts = [];
        for (let name in this) {
            if (Object.prototype.hasOwnProperty.call(this, name)) {
                opts.push(name);
            }
        }
        throw new TypeError('Invalid value for clrScheme; Value must be one of ' + this.opts.join(', '));
    } else {
        return true;
    }
};

// Index used by the theme attribute of CT_Color (§18.8.3). Spreadsheet applications resolve
// indexes 0-3 as light 1, dark 1, light 2, dark 2 (the clrScheme lists dk1 before lt1).
const THEME_INDEX = {
    'light 1': 0,
    'dark 1': 1,
    'light 2': 2,
    'dark 2': 3,
    'accent 1': 4,
    'accent 2': 5,
    'accent 3': 6,
    'accent 4': 7,
    'accent 5': 8,
    'accent 6': 9,
    'hyperlink': 10,
    'followed hyperlink': 11
};

items.prototype.isThemeName = function (val) {
    return typeof val === 'string' && Object.prototype.hasOwnProperty.call(THEME_INDEX, val.toLowerCase());
};

items.prototype.themeIndex = function (val) {
    this.validate(val);
    return THEME_INDEX[val.toLowerCase()];
};

module.exports = new items();