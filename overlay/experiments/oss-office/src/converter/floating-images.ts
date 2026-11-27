import { invalid, unsupported } from './errors.js';
import { inspectImage, type ImageBytes } from './images.js';
import { attribute, escapeXml, integer, nodes, NS, object, parseXml, relationships, textValue, xmlBytes, xmlText, type XmlNode, type XlsxParts } from './package.js';

const EMU = 9525;
export interface FloatingPicture { row: number; col: number; offsetX: number; offsetY: number; width: number; height: number; anchorMode: 'oneCell' | 'twoCell' | 'absolute'; altText?: string; image: ImageBytes }
export interface Grid { rowHeights: number[]; columnWidths: number[] }

function readNumber(node: XmlNode, key: string): number { return integer(textValue(node[key]), `drawing ${key}`, 2_000_000_000); }
function locate(distance: number, sizes: number[]): { index: number; offset: number } {
  if (distance < 0 || !Number.isFinite(distance)) invalid('A picture has an invalid position.');
  for (let i = 0; i < sizes.length; i++) {
    if (distance < sizes[i]! || (i === sizes.length - 1 && distance <= sizes[i]!)) return { index: i, offset: distance };
    distance -= sizes[i]!;
  }
  unsupported('A floating picture extends outside the supported worksheet grid.');
}

export function readFloatingPictures(parts: XlsxParts, sheetPart: string, sheet: XmlNode, grid: Grid): FloatingPicture[] {
  if (!sheet.drawing) return [];
  const drawingReference = object(sheet.drawing);
  const rel = relationships(parts, sheetPart).get(attribute(drawingReference, 'id'));
  if (!rel || rel.external || rel.type !== `${NS.documentRels}/drawing` || !parts[rel.target]) invalid('The sheet drawing relationship is missing.');
  const root = parseXml(parts[rel.target]!, 'wsDr', NS.drawing);
  if (Object.keys(root).some(key => !['oneCellAnchor', 'twoCellAnchor', 'absoluteAnchor'].includes(key))) unsupported('This worksheet drawing type is not supported.');
  const imageRels = relationships(parts, rel.target);
  const result: FloatingPicture[] = [];
  for (const anchorName of ['oneCellAnchor', 'twoCellAnchor', 'absoluteAnchor'] as const) {
    for (const anchor of nodes(root[anchorName])) {
      if (Object.keys(anchor).some(key => !['@_editAs', 'from', 'to', 'pos', 'ext', 'pic', 'clientData'].includes(key)) || !anchor.pic || Array.isArray(anchor.pic)) unsupported('Only ordinary picture drawings are supported.');
      const pic = object(anchor.pic);
      const blipFill = object(pic.blipFill);
      const blip = object(blipFill.blip);
      if (Object.keys(blip).some(key => !['@_embed', '@_cstate'].includes(key))) unsupported('Linked or transformed floating pictures are not supported.');
      const crop = object(blipFill.srcRect);
      if (Object.values(crop).some(v => Number(v) !== 0)) unsupported('Cropped floating pictures are not supported.');
      const props = object(pic.spPr);
      const transform = object(props.xfrm);
      if (['rot', 'flipH', 'flipV'].some(key => attribute(transform, key) && attribute(transform, key) !== '0')) unsupported('Rotated or flipped pictures are not supported.');
      if (Object.keys(props).some(key => !['xfrm', 'prstGeom', '@_bwMode'].includes(key))) unsupported('Floating pictures with effects or custom outlines are not supported.');
      const imageRel = imageRels.get(attribute(blip, 'embed'));
      if (!imageRel || imageRel.external || imageRel.type !== `${NS.documentRels}/image` || !parts[imageRel.target]) invalid('A floating picture has no embedded image.');
      const nonVisual = object(object(pic.nvPicPr).cNvPr);
      if (nonVisual.hlinkClick || nonVisual.hlinkHover) unsupported('Picture hyperlinks are not supported.');
      let row: number, col: number, offsetX: number, offsetY: number, width: number, height: number;
      if (anchorName === 'absoluteAnchor') {
        const pos = object(anchor.pos);
        const x = locate(integer(attribute(pos, 'x'), 'picture x', 2_000_000_000) / EMU, grid.columnWidths);
        const y = locate(integer(attribute(pos, 'y'), 'picture y', 2_000_000_000) / EMU, grid.rowHeights);
        col = x.index; row = y.index; offsetX = x.offset; offsetY = y.offset;
      } else {
        const from = object(anchor.from);
        col = readNumber(from, 'col'); row = readNumber(from, 'row');
        offsetX = readNumber(from, 'colOff') / EMU; offsetY = readNumber(from, 'rowOff') / EMU;
      }
      if (row >= grid.rowHeights.length || col >= grid.columnWidths.length) unsupported('A floating picture is outside the supported worksheet grid.');
      if (anchorName === 'twoCellAnchor') {
        const end = object(anchor.to);
        const endCol = readNumber(end, 'col'), endRow = readNumber(end, 'row');
        if (endCol >= grid.columnWidths.length || endRow >= grid.rowHeights.length || endCol < col || endRow < row) unsupported('A picture anchor is outside the supported grid.');
        width = grid.columnWidths.slice(col, endCol).reduce((a, b) => a + b, 0) + readNumber(end, 'colOff') / EMU - offsetX;
        height = grid.rowHeights.slice(row, endRow).reduce((a, b) => a + b, 0) + readNumber(end, 'rowOff') / EMU - offsetY;
      } else {
        const ext = object(anchor.ext);
        width = integer(attribute(ext, 'cx'), 'picture width', 2_000_000_000) / EMU;
        height = integer(attribute(ext, 'cy'), 'picture height', 2_000_000_000) / EMU;
      }
      if (width <= 0 || height <= 0 || width > 4096 || height > 4096 || offsetX > 4096 || offsetY > 4096) unsupported('A picture has unsupported dimensions.');
      const editAs = attribute(anchor, 'editAs');
      if (editAs && !['oneCell', 'twoCell', 'absolute'].includes(editAs)) unsupported('A picture has an unknown anchor mode.');
      const anchorMode = anchorName === 'absoluteAnchor' ? 'absolute' : anchorName === 'oneCellAnchor' ? 'oneCell' : (editAs || 'twoCell') as FloatingPicture['anchorMode'];
      result.push({ row, col, offsetX, offsetY, width, height, anchorMode, image: inspectImage(parts[imageRel.target]!), ...(attribute(nonVisual, 'descr') ? { altText: attribute(nonVisual, 'descr') } : {}) });
    }
  }
  return result;
}

export function writeFloatingPictures(parts: XlsxParts, sheetPart: string, pictures: FloatingPicture[], grid: Grid, drawingIndex = 1): void {
  if (!pictures.length) return;
  const drawingPart = `xl/drawings/drawing${drawingIndex}.xml`;
  if (parts[drawingPart]) invalid('The generated drawing part already exists.');
  const emu = (n: number) => Math.round(n * EMU);
  const marker = (name: string, row: number, col: number, x: number, y: number) => `<xdr:${name}><xdr:col>${col}</xdr:col><xdr:colOff>${emu(x)}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${emu(y)}</xdr:rowOff></xdr:${name}>`;
  const anchors = pictures.map((picture, i) => {
    const { row, col, offsetX, offsetY, width, height, anchorMode, image } = picture;
    parts[`xl/media/floating-image-${drawingIndex}-${i + 1}.${image.extension}`] = image.bytes;
    const pic = `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${i + 1}" name="Picture ${i + 1}" descr="${escapeXml(picture.altText ?? '')}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId${i + 1}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(width)}" cy="${emu(height)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`;
    const tail = pic + '<xdr:clientData/>';
    if (anchorMode === 'absolute') {
      const x = grid.columnWidths.slice(0, col).reduce((a, b) => a + b, 0) + offsetX;
      const y = grid.rowHeights.slice(0, row).reduce((a, b) => a + b, 0) + offsetY;
      return `<xdr:absoluteAnchor><xdr:pos x="${emu(x)}" y="${emu(y)}"/><xdr:ext cx="${emu(width)}" cy="${emu(height)}"/>${tail}</xdr:absoluteAnchor>`;
    }
    const start = marker('from', row, col, offsetX, offsetY);
    if (anchorMode === 'oneCell') return `<xdr:oneCellAnchor>${start}<xdr:ext cx="${emu(width)}" cy="${emu(height)}"/>${tail}</xdr:oneCellAnchor>`;
    const x = locate(grid.columnWidths.slice(0, col).reduce((a, b) => a + b, 0) + offsetX + width, grid.columnWidths);
    const y = locate(grid.rowHeights.slice(0, row).reduce((a, b) => a + b, 0) + offsetY + height, grid.rowHeights);
    return `<xdr:twoCellAnchor>${start}${marker('to', y.index, x.index, x.offset, y.offset)}${tail}</xdr:twoCellAnchor>`;
  }).join('');
  parts[drawingPart] = xmlBytes(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="${NS.drawing}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${NS.documentRels}">${anchors}</xdr:wsDr>`);
  parts[`xl/drawings/_rels/drawing${drawingIndex}.xml.rels`] = xmlBytes(`<Relationships xmlns="${NS.rels}">${pictures.map((p, i) => `<Relationship Id="rId${i + 1}" Type="${NS.documentRels}/image" Target="../media/floating-image-${drawingIndex}-${i + 1}.${p.image.extension}"/>`).join('')}</Relationships>`);
  const sheetRels = `${sheetPart.slice(0, sheetPart.lastIndexOf('/') + 1)}_rels/${sheetPart.slice(sheetPart.lastIndexOf('/') + 1)}.rels`;
  const existing = relationships(parts, sheetPart);
  let relationshipId = 'officeDrawing';
  for (let suffix = 1; existing.has(relationshipId); suffix++) relationshipId = `officeDrawing${suffix}`;
  const relationship = `<Relationship Id="${relationshipId}" Type="${NS.documentRels}/drawing" Target="../drawings/drawing${drawingIndex}.xml"/>`;
  parts[sheetRels] = xmlBytes(parts[sheetRels] ? xmlText(parts[sheetRels]!).replace('</Relationships>', relationship + '</Relationships>')
    : `<Relationships xmlns="${NS.rels}">${relationship}</Relationships>`);
  let sheetXml = xmlText(parts[sheetPart]!);
  if (/<drawing(?:\s|>)/u.test(sheetXml)) invalid('The generated worksheet already has a drawing.');
  const element = `<drawing r:id="${relationshipId}"/>`;
  const later = /<(?:legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)(?:\s|>)/u.exec(sheetXml);
  sheetXml = later ? sheetXml.slice(0, later.index) + element + sheetXml.slice(later.index)
    : sheetXml.replace('</worksheet>', element + '</worksheet>');
  parts[sheetPart] = xmlBytes(sheetXml);
  const typeRoot = parseXml(parts['[Content_Types].xml']!, 'Types', NS.types);
  const defaults = new Set(nodes(typeRoot.Default).map(node => attribute(node, 'Extension')));
  const imageDefaults = pictures.filter(p => !defaults.has(p.image.extension) && (defaults.add(p.image.extension), true)).map(p => `<Default Extension="${p.image.extension}" ContentType="${p.image.mimeType}"/>`).join('');
  parts['[Content_Types].xml'] = xmlBytes(xmlText(parts['[Content_Types].xml']!).replace('</Types>', imageDefaults + `<Override PartName="/${drawingPart}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>`));
}
