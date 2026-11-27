import { invalid, unsupported } from './errors.js';
import { inspectImage, type ImageBytes } from './images.js';
import { attribute, escapeXml, integer, nodes, NS, object, parseXml, relationships, textValue, xmlBytes, xmlText, type XlsxParts, type XmlNode } from './package.js';

export const RICH_REL = {
  metadata: `${NS.documentRels}/sheetMetadata`,
  values: 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue',
  structures: 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure',
  types: 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes',
  images: 'http://schemas.microsoft.com/office/2022/10/relationships/richValueRel',
};

export interface CellPicture { address: string; image: ImageBytes; altText?: string }
export interface CellPictureSheet { part: string; sheet: XmlNode }
export interface CellPictureOutput { part: string; pictures: CellPicture[] }

/** MS-XLSX _localImage is a rich cell value, independent of DrawingML anchors. */
export function readCellPictures(parts: XlsxParts, sheet: XmlNode): CellPicture[] {
  return readWorkbookCellPictures(parts, [{ part: 'sheet', sheet }]).get('sheet')!;
}

/** Rich-value indices are workbook-global, including sheets without cell images. */
export function readWorkbookCellPictures(parts: XlsxParts, sheets: CellPictureSheet[]): Map<string, CellPicture[]> {
  const result = new Map(sheets.map(({ part }) => [part, [] as CellPicture[]]));
  const refs = sheets.flatMap(({ part, sheet }) => nodes(object(sheet.sheetData).row).flatMap(row => nodes(row.c))
    .filter(cell => attribute(cell, 'vm')).map(cell => ({ part, cell })));
  const workbookRels = relationships(parts, 'xl/workbook.xml');
  const find = (type: string): string => {
    const matches = [...workbookRels.values()].filter(rel => rel.type === type);
    if (matches.length !== 1 || matches[0]!.external || !parts[matches[0]!.target]) invalid('The native cell-image metadata relationship is missing or ambiguous.');
    return matches[0]!.target;
  };
  if (!refs.length) {
    if ([...workbookRels.values()].some(rel => rel.type === RICH_REL.metadata)) unsupported('Unused or non-image workbook metadata is not supported.');
    return result;
  }
  const metadata = parseXml(parts[find(RICH_REL.metadata)]!, 'metadata', NS.sheet);
  if (metadata.cellMetadata) unsupported('Cell metadata other than local images is not supported.');
  const types = nodes(object(metadata.metadataTypes).metadataType);
  if (types.some(t => attribute(t, 'name') !== 'XLRICHVALUE')) unsupported('Only local-image rich values are supported.');
  const future = nodes(metadata.futureMetadata);
  if (future.length !== 1 || attribute(future[0]!, 'name') !== 'XLRICHVALUE') unsupported('The workbook uses unsupported future metadata.');
  const futureBlocks = nodes(future[0]!.bk);
  const valueBlocks = nodes(object(metadata.valueMetadata).bk);
  const valuePart = parseXml(parts[find(RICH_REL.values)]!, 'rvData', NS.rich);
  const values = nodes(valuePart.rv);
  const structures = nodes(parseXml(parts[find(RICH_REL.structures)]!, 'rvStructures', NS.rich).s);
  const imagePart = find(RICH_REL.images);
  const imageRefs = nodes(parseXml(parts[imagePart]!, 'richValueRels', NS.richRel).rel);
  const imageRels = relationships(parts, imagePart);
  const usedValues = new Set<number>();
  for (const { part, cell } of refs) {
    // Office deliberately uses ONE-based vm, unlike the zero-based inner rich-value indices.
    const vm = integer(attribute(cell, 'vm'), 'cell vm') - 1;
    const rc = nodes(valueBlocks[vm]?.rc);
    if (vm < 0 || rc.length !== 1) invalid('A cell image refers to missing value metadata.');
    const metadataType = types[integer(attribute(rc[0]!, 't'), 'metadata type') - 1];
    if (!metadataType || attribute(metadataType, 'name') !== 'XLRICHVALUE') unsupported('A cell uses a non-image metadata type.');
    const block = futureBlocks[integer(attribute(rc[0]!, 'v'), 'future metadata index')];
    const extensions = nodes(object(block?.extLst).ext);
    if (extensions.length !== 1 || !extensions[0]!.rvb) invalid('The cell image has no rich-value binding.');
    const index = integer(attribute(object(extensions[0]!.rvb), 'i'), 'rich value index');
    const value = values[index];
    if (!value) invalid('A cell image refers to a missing rich value.');
    usedValues.add(index);
    const structure = structures[integer(attribute(value, 's'), 'rich structure index')];
    if (!structure || attribute(structure, 't') !== '_localImage') unsupported('Only embedded local-image cell values are supported.');
    const keys = nodes(structure.k);
    const raw = value.v === undefined ? [] : Array.isArray(value.v) ? value.v : [value.v];
    if (keys.length !== raw.length) invalid('The image rich-value structure does not match its values.');
    const fields = new Map<string, string>();
    keys.forEach((key, i) => {
      const name = attribute(key, 'n');
      if (!['_rvRel:LocalImageIdentifier', 'CalcOrigin', 'Text'].includes(name)) unsupported('The cell image has an unsupported rich-value field.');
      if (attribute(key, 't') !== (name === 'Text' ? 's' : 'i')) invalid('The image rich-value field has the wrong type.');
      if (fields.has(name)) invalid('The image rich value has duplicate fields.');
      fields.set(name, textValue(raw[i]));
    });
    const origin = fields.get('CalcOrigin');
    if (origin !== undefined && origin !== '5' && origin !== '6') unsupported('Formula-generated cell pictures are not supported.');
    const imageRef = imageRefs[integer(fields.get('_rvRel:LocalImageIdentifier'), 'local image index')];
    const rel = imageRef && imageRels.get(attribute(imageRef, 'id'));
    if (!rel || rel.external || rel.type !== `${NS.documentRels}/image` || !parts[rel.target]) invalid('The native cell picture has no embedded image.');
    const address = attribute(cell, 'r');
    if (attribute(cell, 't') !== 'e' || textValue(cell.v) !== '#VALUE!' || cell.f) unsupported('Only standalone native cell pictures are supported.');
    result.get(part)!.push({ address, image: inspectImage(parts[rel.target]!), ...(fields.has('Text') ? { altText: fields.get('Text')! } : {}) });
  }
  if (usedValues.size !== values.length) unsupported('The workbook contains additional unsupported rich values.');
  return result;
}

/** Add Office-native rich image values to an ExcelJS-generated package. */
export function writeCellPictures(parts: XlsxParts, sheetPart: string, pictures: CellPicture[]): void {
  writeWorkbookCellPictures(parts, [{ part: sheetPart, pictures }]);
}

export function writeWorkbookCellPictures(parts: XlsxParts, sheets: CellPictureOutput[]): void {
  const pictures = sheets.flatMap(({ part, pictures: images }) => images.map(picture => ({ ...picture, part })));
  if (!pictures.length) return;
  const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const count = pictures.length;
  pictures.forEach((picture, i) => {
    let sheet = xmlText(parts[picture.part]!);
    // ExcelJS has already written a typed #VALUE! placeholder at every target cell.
    const pattern = new RegExp(`<c\\b([^>]*\\br="${picture.address}"[^>]*)>`,'g');
    let replaced = 0;
    sheet = sheet.replace(pattern, (_match, attrs: string) => { replaced++; return `<c${attrs} vm="${i + 1}">`; });
    if (replaced !== 1) invalid('The generated cell-image placeholder is missing.');
    parts[`xl/media/cell-image-${i + 1}.${picture.image.extension}`] = picture.image.bytes;
    parts[picture.part] = xmlBytes(sheet);
  });
  const metadata = `<metadata xmlns="${NS.sheet}" xmlns:xlrd="${NS.rich}"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="${count}">${pictures.map((_, i) => `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="${i}"/></ext></extLst></bk>`).join('')}</futureMetadata><valueMetadata count="${count}">${pictures.map((_, i) => `<bk><rc t="1" v="${i}"/></bk>`).join('')}</valueMetadata></metadata>`;
  parts['xl/metadata.xml'] = xmlBytes(declaration + metadata);
  parts['xl/richData/rdrichvalue.xml'] = xmlBytes(declaration + `<rvData xmlns="${NS.rich}" count="${count}">${pictures.map((p, i) => `<rv s="0"><v>${i}</v><v>5</v><v>${escapeXml(p.altText ?? '')}</v></rv>`).join('')}</rvData>`);
  parts['xl/richData/rdrichvaluestructure.xml'] = xmlBytes(declaration + `<rvStructures xmlns="${NS.rich}" count="1"><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/><k n="Text" t="s"/></s></rvStructures>`);
  const flags = ['_Self', '_DisplayString', '_Flags', '_Format', '_SubLabel', '_Attribution', '_Icon', '_Display', '_CanonicalPropertyNames', '_ClassificationId'];
  parts['xl/richData/rdRichValueTypes.xml'] = xmlBytes(declaration + `<rvTypesInfo xmlns="${NS.rich2}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" xmlns:x="${NS.sheet}"><global><keyFlags>${flags.map(key => `<key name="${key}">${key === '_Self' ? '<flag name="ExcludeFromFile" value="1"/>' : ''}<flag name="ExcludeFromCalcComparison" value="1"/></key>`).join('')}</keyFlags></global></rvTypesInfo>`);
  parts['xl/richData/richValueRel.xml'] = xmlBytes(declaration + `<richValueRels xmlns="${NS.richRel}" xmlns:r="${NS.documentRels}">${pictures.map((_, i) => `<rel r:id="rId${i + 1}"/>`).join('')}</richValueRels>`);
  parts['xl/richData/_rels/richValueRel.xml.rels'] = xmlBytes(declaration + `<Relationships xmlns="${NS.rels}">${pictures.map((p, i) => `<Relationship Id="rId${i + 1}" Type="${NS.documentRels}/image" Target="../media/cell-image-${i + 1}.${p.image.extension}"/>`).join('')}</Relationships>`);
  const descriptors: [string, string, string][] = [
    ['xl/metadata.xml', RICH_REL.metadata, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml'],
    ['xl/richData/rdrichvalue.xml', RICH_REL.values, 'application/vnd.ms-excel.rdrichvalue+xml'],
    ['xl/richData/rdrichvaluestructure.xml', RICH_REL.structures, 'application/vnd.ms-excel.rdrichvaluestructure+xml'],
    ['xl/richData/rdRichValueTypes.xml', RICH_REL.types, 'application/vnd.ms-excel.rdrichvaluetypes+xml'],
    ['xl/richData/richValueRel.xml', RICH_REL.images, 'application/vnd.ms-excel.richvaluerel+xml'],
  ];
  const relationshipsPart = 'xl/_rels/workbook.xml.rels';
  let rels = xmlText(parts[relationshipsPart]!);
  const existingIds = relationships(parts, 'xl/workbook.xml');
  let id = 1;
  const additions = descriptors.map(([path, type]) => {
    while (existingIds.has(`rId${id}`)) id++;
    return `<Relationship Id="rId${id++}" Type="${type}" Target="${path.slice(3)}"/>`;
  }).join('');
  rels = rels.replace('</Relationships>', additions + '</Relationships>');
  parts[relationshipsPart] = xmlBytes(rels);
  const typeRoot = parseXml(parts['[Content_Types].xml']!, 'Types', NS.types);
  const defaults = new Set(nodes(typeRoot.Default).map(node => attribute(node, 'Extension')));
  const imageDefaults = pictures.filter(p => !defaults.has(p.image.extension) && (defaults.add(p.image.extension), true)).map(p => `<Default Extension="${p.image.extension}" ContentType="${p.image.mimeType}"/>`).join('');
  parts['[Content_Types].xml'] = xmlBytes(xmlText(parts['[Content_Types].xml']!).replace('</Types>', imageDefaults + descriptors.map(([path, , type]) => `<Override PartName="/${path}" ContentType="${type}"/>`).join('') + '</Types>'));
}
