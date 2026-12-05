/*
 * Feature property bag part for checkboxes in cells (Office 365). Same content as Excel / XlsxWriter write.
 * A cell style (xf) refers to the checkbox feature with xfpb:xfComplement i="0".
 */
const FEATURE_PROPERTY_BAG_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><bag type="Checkbox"/>' +
    '<bag type="XFControls"><bagId k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag>' +
    '<bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag></FeaturePropertyBags>';

const usesCheckboxes = (wb) => wb.styles.some((s) => s.checkbox === true);

module.exports = { FEATURE_PROPERTY_BAG_XML, usesCheckboxes };
