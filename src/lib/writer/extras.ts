/** Writer parts needed only by some workbooks; loaded on demand so plain exports stay small. */
export const FEATURE_BAG: string =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag">' +
  '<bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag>' +
  '<bag type="XFComplement"><bagId k="XFControls">1</bagId></bag>' +
  '<bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag></FeaturePropertyBags>';
const META_FLAGS = 'minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"';

/**
 * xl/metadata.xml: cell metadata index 1 (`cm="1"`) = dynamic array; value metadata 1..n (`vm`) =
 * rich value 0..n-1 (images in cells).
 */
export function metadataXml(dynamic: boolean, richValues: number): string {
  const types: string[] = [];
  if (dynamic) types.push(`<metadataType name="XLDAPR" ${META_FLAGS} cellMeta="1"/>`);
  if (richValues) types.push(`<metadataType name="XLRICHVALUE" ${META_FLAGS}/>`);
  let x = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"><metadataTypes count="${types.length}">${types.join('')}</metadataTypes>`;
  if (dynamic) x += '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>';
  if (richValues) {
    let bks = '';
    for (let i = 0; i < richValues; i++) bks += `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="${i}"/></ext></extLst></bk>`;
    x += `<futureMetadata name="XLRICHVALUE" count="${richValues}">${bks}</futureMetadata>`;
  }
  if (dynamic) x += '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>';
  if (richValues) {
    const t = dynamic ? 2 : 1;
    let bks = '';
    for (let i = 0; i < richValues; i++) bks += `<bk><rc t="${t}" v="${i}"/></bk>`;
    x += `<valueMetadata count="${richValues}">${bks}</valueMetadata>`;
  }
  return `${x}</metadata>`;
}
