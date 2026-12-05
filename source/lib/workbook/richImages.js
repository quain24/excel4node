/*
 * Images placed in cells (Office 365 rich values). Parts follow Excel / XlsxWriter:
 * xl/richData/rdrichvalue.xml, rdrichvaluestructure.xml, rdRichValueTypes.xml, richValueRel.xml (+ rels),
 * and XLRICHVALUE entries in xl/metadata.xml. Identical images are stored once.
 */
const fs = require('fs');
const crypto = require('crypto');
const { imageSize } = require('image-size');
const Picture = require('../drawing/picture.js');

const RICH_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
const TYPES_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<rvTypesInfo xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
    'mc:Ignorable="x" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><global><keyFlags>' +
    '<key name="_Self"><flag name="ExcludeFromFile" value="1"/><flag name="ExcludeFromCalcComparison" value="1"/></key>' +
    ['_DisplayString', '_Flags', '_Format', '_SubLabel', '_Attribution', '_Icon', '_Display', '_CanonicalPropertyNames', '_ClassificationId']
        .map((k) => `<key name="${k}"><flag name="ExcludeFromCalcComparison" value="1"/></key>`).join('') +
    '</keyFlags></global></rvTypesInfo>';
const STRUCTURES = {
    plain: '<s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s>',
    text: '<s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/><k n="Text" t="s"/></s>',
};
const escape = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

class RichImages {
    constructor(wb) {
        this.wb = wb;
        this.images = []; // { hash, extension, data, mediaId }
        this.values = []; // { image, altText, structure }
        this.structures = []; // 'plain' | 'text' in first-use order
    }

    get isEmpty() {
        return this.values.length === 0;
    }

    /**
     * @param {Object} opts { path | image, altText }
     * @returns {Number} rich value index (0-based)
     */
    add(opts = {}) {
        if (opts.altText !== undefined && typeof opts.altText !== 'string') {
            throw new TypeError('cell.image: altText must be a string');
        }
        let data;
        if (opts.path !== undefined) {
            data = fs.readFileSync(opts.path);
        } else if (Buffer.isBuffer(opts.image)) {
            data = opts.image;
        } else {
            throw new TypeError('cell.image needs a path or an image Buffer');
        }
        let size;
        try {
            size = imageSize(data);
        } catch (e) {
            throw new TypeError(`cell.image: not a supported image (${e.message})`, { cause: e });
        }
        const extension = size.type;
        Picture.contentTypeFor(extension); // unsupported types throw
        const hash = crypto.createHash('sha256').update(data).digest('hex');
        let image = this.images.findIndex((i) => i.hash === hash);
        if (image < 0) {
            image = this.images.push({ hash, extension, data, mediaId: this.wb.mediaCollection.add(data) }) - 1;
        }
        const altText = opts.altText === undefined ? null : opts.altText;
        let value = this.values.findIndex((v) => v.image === image && v.altText === altText);
        if (value < 0) {
            const kind = altText === null ? 'plain' : 'text';
            if (this.structures.indexOf(kind) < 0) {
                this.structures.push(kind);
            }
            value = this.values.push({ image, altText, structure: this.structures.indexOf(kind) }) - 1;
        }
        return value;
    }

    mediaName(img) {
        return `image${img.mediaId}.${img.extension}`;
    }

    /** { partName: content } for the rich data parts and media */
    parts() {
        const out = {};
        out['xl/richData/rdRichValueTypes.xml'] = TYPES_XML;
        out['xl/richData/rdrichvaluestructure.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            `<rvStructures xmlns="${RICH_NS}" count="${this.structures.length}">${this.structures.map((s) => STRUCTURES[s]).join('')}</rvStructures>`;
        out['xl/richData/rdrichvalue.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            `<rvData xmlns="${RICH_NS}" count="${this.values.length}">` +
            this.values.map((v) => `<rv s="${v.structure}"><v>${v.image}</v><v>5</v>${v.altText === null ? '' : `<v>${escape(v.altText)}</v>`}</rv>`).join('') +
            '</rvData>';
        out['xl/richData/richValueRel.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
            this.images.map((img, i) => `<rel r:id="rId${i + 1}"/>`).join('') + '</richValueRels>';
        out['xl/richData/_rels/richValueRel.xml.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            this.images.map((img, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${this.mediaName(img)}"/>`).join('') +
            '</Relationships>';
        this.images.forEach((img) => {
            out[`xl/media/${this.mediaName(img)}`] = img.data;
        });
        return out;
    }
}

RichImages.CONTENT_TYPES = {
    '/xl/richData/rdRichValueTypes.xml': 'application/vnd.ms-excel.rdrichvaluetypes+xml',
    '/xl/richData/rdrichvalue.xml': 'application/vnd.ms-excel.rdrichvalue+xml',
    '/xl/richData/rdrichvaluestructure.xml': 'application/vnd.ms-excel.rdrichvaluestructure+xml',
    '/xl/richData/richValueRel.xml': 'application/vnd.ms-excel.richvaluerel+xml',
};
RichImages.WORKBOOK_RELS = [
    ['richData/richValueRel.xml', 'http://schemas.microsoft.com/office/2022/10/relationships/richValueRel'],
    ['richData/rdrichvalue.xml', 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue'],
    ['richData/rdrichvaluestructure.xml', 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure'],
    ['richData/rdRichValueTypes.xml', 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes'],
];

module.exports = RichImages;
