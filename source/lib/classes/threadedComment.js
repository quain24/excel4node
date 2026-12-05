const { randomUUID } = require('crypto');

const guid = () => `{${randomUUID().toUpperCase()}}`;

// Text Excel puts in the legacy note of a threaded comment, so older Excel can show the thread
const LEGACY_INTRO = '[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed ' +
    'if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\n';

function checkDate(date, what) {
    if (date === undefined) {
        return new Date();
    }
    const d = new Date(date);
    if (isNaN(d.getTime())) {
        throw new TypeError(`threadedComment: ${what} date is not a valid date`);
    }
    return d;
}

function checkText(text, what) {
    if (typeof text !== 'string' || text === '') {
        throw new TypeError(`threadedComment: ${what} text must be a non-empty string`);
    }
    return text;
}

class ThreadedComment { // Office 365 threaded comment ([MS-XLSX] threadedComments part) with replies
    /**
     * @param {String} ref Cell reference
     * @param {String} text
     * @param {Object} options { author, date, resolved, replies: [{ text, author, date }] }
     * @param {String} defaultAuthor Workbook author
     */
    constructor(ref, text, options = {}, defaultAuthor) {
        this.ref = ref;
        this.id = guid();
        this.text = checkText(text, 'comment');
        this.author = options.author !== undefined ? String(options.author) : defaultAuthor;
        this.date = checkDate(options.date, 'comment');
        this.resolved = options.resolved === true;
        const replies = options.replies || [];
        if (!Array.isArray(replies)) {
            throw new TypeError('threadedComment: replies must be an array');
        }
        this.replies = replies.map((r) => ({
            id: guid(),
            text: checkText(r && r.text, 'reply'),
            author: r.author !== undefined ? String(r.author) : defaultAuthor,
            date: checkDate(r.date, 'reply'),
        }));
    }

    /** Authors in order of appearance */
    get authors() {
        return [this.author, ...this.replies.map((r) => r.author)];
    }

    /** Text of the legacy note written for older Excel */
    get legacyText() {
        return LEGACY_INTRO + `Comment:\n    ${this.text}` + this.replies.map((r) => `\nReply:\n    ${r.text}`).join('');
    }

    addToXMLele(parent, personIds) {
        const add = (c, parentId) => {
            const e = parent.ele('threadedComment').att('ref', this.ref).att('dT', c.date.toISOString())
                .att('personId', personIds.get(c.author)).att('id', c.id);
            parentId ? e.att('parentId', parentId) : null;
            !parentId && this.resolved ? e.att('done', 1) : null;
            e.ele('text').text(c.text);
        };
        add(this, null);
        this.replies.forEach((r) => add(r, this.id));
    }
}

module.exports = ThreadedComment;
