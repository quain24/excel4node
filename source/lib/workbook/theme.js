/*
 * Minimal default theme part (§14.2.7 Theme Part, §20.1.6.9 theme).
 * Written only when a workbook uses theme colours, so that the theme indexes resolve to colours.
 * Colour values are those of the default "Office" theme of Excel 2007-2010.
 */
const types = require('../types/index.js');

const SOLID = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
const THEME_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">' +
    '<a:themeElements>' +
    '<a:clrScheme name="Office">' +
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>' +
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>' +
    '<a:dk2><a:srgbClr val="1F497D"/></a:dk2>' +
    '<a:lt2><a:srgbClr val="EEECE1"/></a:lt2>' +
    '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1>' +
    '<a:accent2><a:srgbClr val="C0504D"/></a:accent2>' +
    '<a:accent3><a:srgbClr val="9BBB59"/></a:accent3>' +
    '<a:accent4><a:srgbClr val="8064A2"/></a:accent4>' +
    '<a:accent5><a:srgbClr val="4BACC6"/></a:accent5>' +
    '<a:accent6><a:srgbClr val="F79646"/></a:accent6>' +
    '<a:hlink><a:srgbClr val="0000FF"/></a:hlink>' +
    '<a:folHlink><a:srgbClr val="800080"/></a:folHlink>' +
    '</a:clrScheme>' +
    '<a:fontScheme name="Office">' +
    '<a:majorFont><a:latin typeface="Cambria"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
    '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>' +
    '</a:fontScheme>' +
    '<a:fmtScheme name="Office">' +
    `<a:fillStyleLst>${SOLID}${SOLID}${SOLID}</a:fillStyleLst>` +
    `<a:lnStyleLst>${[1, 2, 3].map(() => `<a:ln w="9525">${SOLID}</a:ln>`).join('')}</a:lnStyleLst>` +
    `<a:effectStyleLst>${[1, 2, 3].map(() => '<a:effectStyle><a:effectLst/></a:effectStyle>').join('')}</a:effectStyleLst>` +
    `<a:bgFillStyleLst>${SOLID}${SOLID}${SOLID}</a:bgFillStyleLst>` +
    '</a:fmtScheme>' +
    '</a:themeElements>' +
    '<a:objectDefaults/><a:extraClrSchemeLst/>' +
    '</a:theme>';

const isThemeColor = (c) => c !== undefined && c !== null && c.type === 'theme';
const isThemeName = (v) => types.colorScheme.isThemeName(v);

/**
 * @param {Workbook} wb
 * @returns {Boolean} true if any font, fill, border or rich text run uses a theme colour
 */
function usesThemeColors(wb) {
    const fonts = wb.styleData.fonts.some((f) => f.themeColor === true);
    const fills = wb.styleData.fills.some((f) => isThemeColor(f.fgColor) || isThemeColor(f.bgColor) ||
        (f.stops !== undefined && f.stops.some((s) => isThemeColor(s.color))));
    const borders = wb.styleData.borders.some((b) => ['left', 'right', 'top', 'bottom', 'diagonal']
        .some((o) => b[o] !== undefined && isThemeColor(b[o].color)));
    const runs = wb.sharedStrings.some((s) => Array.isArray(s) && s.some((r) => r !== null && typeof r === 'object' && isThemeName(r.color)));
    const cf = wb.sheets.some((ws) => ws.cfRulesCollection.entries.some(([, rule]) => rule.allColors.some(isThemeColor)));
    const sparklines = wb.sheets.some((ws) => ws.sparklines.length > 0); // default sparkline colours are theme colours
    return fonts || fills || borders || runs || cf || sparklines;
}

module.exports = { THEME_XML, usesThemeColors };
