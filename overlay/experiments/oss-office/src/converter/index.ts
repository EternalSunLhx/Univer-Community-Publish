import { randomUUID } from 'node:crypto';
import ExcelJS from 'exceljs';
import { cellImageId, cellKey, composeDocument, DEFAULT_COLUMNS, DEFAULT_ROWS, LIMITS, listSheets, splitCellKey, validateDocument, visibleImages, type CellData, type NormalizedDoc, type NormalizedSheet, type OfficeImage } from '../shared/model.js';
import { invalid, limit, unsupported, XlsxConversionError } from './errors.js';
import { readFloatingPictures, writeFloatingPictures, type FloatingPicture, type Grid } from './floating-images.js';
import { inspectImage, type ImageBytes } from './images.js';
import { attribute, integer, nodes, NS, object, openPackage, parseXml, relationships, savePackage, textValue, type XmlNode, type XlsxParts } from './package.js';
import { readWorkbookCellPictures, writeWorkbookCellPictures, type CellPicture, type CellPictureOutput } from './rich-images.js';
import { fromExcelStyle, themeColors, toExcelStyle } from './styles.js';
import { exportNativeFeatures, importNativeFeatures, patchNativeFeatures, readCommunityExtension, readCommunitySheetIds, readRichCell, writeCommunityExtension, writeRichCell, type FeatureSheet } from './features.js';
import { importConditionalFormatting, patchConditionalFormatting, seedConditionalFormatting } from './conditional-formatting.js';

export { XlsxConversionError } from './errors.js';
export interface ImportOptions {
  writeAsset(bytes: Uint8Array, info: { mimeType: string; filename: string }): Promise<{ assetId: string; url: string }>;
  createId?: () => string;
}
export interface ExportOptions { readAsset(assetId: string): Promise<Uint8Array> }

function address(row: number, col: number): string {
  let letters = '';
  for (let c = col + 1; c > 0; c = Math.floor((c - 1) / 26)) letters = String.fromCharCode(65 + (c - 1) % 26) + letters;
  return letters + (row + 1);
}

function coordinates(value: string): { row: number; col: number } {
  const match = /^([A-Z]{1,3})([1-9]\d*)$/.exec(value);
  if (!match) invalid('The XLSX contains an invalid cell address.');
  const col = [...match[1]!].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
  const row = Number(match[2]) - 1;
  if (row >= LIMITS.rows || col >= LIMITS.columns) limit(`This prototype supports at most ${LIMITS.rows} rows and ${LIMITS.columns} columns.`);
  return { row, col };
}

/** Excel character widths use Calibri 11's seven-pixel maximum digit width. */
export function columnWidthToPixels(width: number): number { return width < 1 ? Math.round(width * 12) : Math.round(width * 7 + 5); }
function pixelsToColumnWidth(width: number): number { return width < 12 ? width / 12 : (width - 5) / 7; }

interface WorksheetInfo { id: string; name: string; part: string; sheet: XmlNode; hidden: 0 | 1 | 2 }

function worksheetInfo(parts: XlsxParts): WorksheetInfo[] {
  for (const name of Object.keys(parts)) {
    if (/^xl\/(?:charts|pivotTables|pivotCache|externalLinks|activeX|embeddings|ctrlProps|slicer|connections|queryTables|featurePropertyBag)/i.test(name)
      || /vbaProject|customUI/i.test(name)) unsupported('Charts, macros, external data and advanced workbook objects are not supported.');
    if (/^xl\/(?:threadedComments|person)/iu.test(name)) unsupported('Native Excel threaded comments require a dedicated mapping. Community discussions round-trip through the application extension and legacy Excel notes.');
    if (/vmlDrawing[^/]*\.vml$/iu.test(name)) {
      const vml = parseXml(parts[name]!, 'xml');
      for (const shape of nodes(vml.shape)) if (attribute(object(shape.ClientData), 'ObjectType') !== 'Note' || shape.imagedata) unsupported('Only legacy note shapes are supported in VML drawings.');
    }
    if (name.endsWith('.rels')) {
      const root = parseXml(parts[name]!, 'Relationships', NS.rels);
      for (const rel of nodes(root.Relationship)) if (attribute(rel, 'TargetMode') === 'External') {
        if (attribute(rel, 'Type') !== `${NS.documentRels}/hyperlink`) unsupported('Linked assets and external workbook data are not supported.');
        safeHyperlink(attribute(rel, 'Target'));
      }
    }
  }
  const workbook = parseXml(parts['xl/workbook.xml']!, 'workbook', NS.sheet);
  if (workbook.workbookProtection || workbook.externalReferences) unsupported('Workbook protection and external references are not supported.');
  if (workbook.definedNames && nodes(object(workbook.definedNames).definedName).some(node => !['_xlnm._FilterDatabase'].includes(attribute(node, 'name')))) unsupported('User-defined named ranges are not supported.');
  if (attribute(object(workbook.workbookPr), 'date1904') === '1' || attribute(object(workbook.workbookPr), 'date1904') === 'true') unsupported('The 1904 date system is not supported in this prototype.');
  const sheets = nodes(object(workbook.sheets).sheet);
  if (!sheets.length || sheets.length > 20) limit('This application supports 1–20 worksheets per workbook.');
  const names = new Set<string>();
  const results = sheets.map((info, index): WorksheetInfo => {
  const name = attribute(info, 'name');
  if (!name || names.has(name.toLowerCase())) invalid('Worksheet names must be present and unique.');
  names.add(name.toLowerCase());
  const state = attribute(info, 'state') || 'visible';
  if (!['visible', 'hidden', 'veryHidden'].includes(state)) invalid('A worksheet hiding state is invalid.');
  const rel = relationships(parts, 'xl/workbook.xml').get(attribute(info, 'id'));
  if (!rel || rel.external || rel.type !== `${NS.documentRels}/worksheet` || !parts[rel.target]) unsupported('Only a normal XLSX worksheet is supported.');
  const sheet = parseXml(parts[rel.target]!, 'worksheet', NS.sheet);
  for (const key of ['sheetProtection', 'legacyDrawingHF', 'picture', 'rowBreaks', 'colBreaks', 'extLst']) {
    if (sheet[key]) unsupported(`Worksheet ${key} is not supported in this prototype.`);
  }
  for (const view of nodes(object(sheet.sheetViews).sheetView)) {
    const pane = object(view.pane);
    if (view.pane && !['frozen', 'frozenSplit'].includes(attribute(pane, 'state'))) unsupported('Split panes are not supported.');
  }
  if (attribute(object(sheet.sheetPr), 'codeName')) unsupported('Macro worksheet code names are not supported.');
  return { id: `sheet-${index + 1}`, name, part: rel.target, sheet, hidden: state === 'visible' ? 0 : state === 'hidden' ? 1 : 2 };
  });
  if (!results.some(sheet => sheet.hidden === 0)) invalid('At least one worksheet must remain visible.');
  return results;
}

function safeHyperlink(value: string): string {
  if (value.startsWith('#') && !/[\\\u0000-\u001f\u007f]/u.test(value)) return value;
  try {
    const url = new URL(value);
    if (!['https:', 'http:', 'mailto:'].includes(url.protocol) || url.username || url.password || /[\\\u0000-\u001f\u007f]/u.test(value)) throw new Error();
    return value;
  } catch { unsupported('A workbook hyperlink uses an unsafe or unsupported URL.'); }
}

function readRawCell(node: XmlNode, strings: unknown[], expandedFormula?: string): CellData {
  const result: CellData = {};
  const type = attribute(node, 't');
  if (attribute(node, 'cm')) unsupported('Cell metadata other than standalone local images is not supported.');
  if (node.f !== undefined) {
    const formula = object(node.f);
    if (attribute(formula, 't') === 'shared') {
      if (!expandedFormula || Object.keys(formula).some(key => !['#text', '@_t', '@_si', '@_ref'].includes(key))) unsupported('The shared formula could not be expanded safely.');
      result.f = '=' + expandedFormula.replace(/^=/u, '');
    } else {
      if (Object.keys(formula).some(key => key !== '#text') || !textValue(node.f)) unsupported('Array and data-table formulas are not supported.');
      result.f = '=' + textValue(node.f);
    }
  }
  if (node.v !== undefined) {
    const raw = textValue(node.v);
    if (type === 's') {
      const shared = strings[integer(raw, 'shared string index', 1_000_000)];
      if (shared === undefined) invalid('A cell refers to a missing shared string.');
      result.v = String(shared); result.t = 1;
    } else if (type === 'b') {
      if (raw !== '0' && raw !== '1') invalid('A boolean cell has an invalid value.');
      result.v = raw === '1'; result.t = 3;
    } else if (type === 'str') { result.v = raw; result.t = 1; }
    else if (!type || type === 'n') {
      if (!raw.trim() || !Number.isFinite(Number(raw))) invalid('A numeric cell has an invalid value.');
      result.v = Number(raw); result.t = 2;
    } else if (type === 'e') { if (!Object.values(ExcelJS.ErrorValue).includes(raw as ExcelJS.ErrorValue)) unsupported('This Excel error value is not supported.'); result.v = raw; result.t = 4; }
    else unsupported('This XLSX cell value type is not supported.');
  } else if (type === 'inlineStr') {
    const value = object(node.is);
    if (value.rPh || value.phoneticPr) unsupported('Phonetic cell strings are not supported.');
    result.v = value.r ? nodes(value.r).map(run => textValue(run.t)).join('') : textValue(value.t); result.t = 1;
  } else if (type && !['n', 'str'].includes(type)) unsupported('This XLSX cell type has no supported value.');
  return result;
}

export async function importXlsx(bytes: Uint8Array, options: ImportOptions): Promise<NormalizedDoc> {
  const parts = openPackage(bytes);
  const infos = worksheetInfo(parts);
  const restoredIds = readCommunitySheetIds(parts, infos.length);
  if (restoredIds) infos.forEach((info, index) => { info.id = restoredIds[index]!; });
  const picturesBySheet = readWorkbookCellPictures(parts, infos);
  const createId = options.createId ?? randomUUID;
  const workbook = new ExcelJS.Workbook();
  try { await workbook.xlsx.load(new Uint8Array(bytes).buffer); }
  catch { invalid('ExcelJS could not parse this XLSX workbook.'); }
  const strings = parts['xl/sharedStrings.xml'] ? nodes(parseXml(parts['xl/sharedStrings.xml']!, 'sst', NS.sheet).si).map(si => {
    if (si.rPh || si.phoneticPr) unsupported('Phonetic cell strings are not supported.');
    return si.r ? nodes(si.r).map(run => textValue(run.t)).join('') : textValue(si.t);
  }) : [];
  const theme = themeColors(parts);
  const imported: { id: string; sheet: NormalizedSheet }[] = [];
  const featureSheets: FeatureSheet[] = [];
  const staged: { picture: CellPicture | FloatingPicture; image: OfficeImage }[] = [];
  for (const [index, info] of infos.entries()) {
  const { id, name, part, sheet } = info;
  const worksheet = workbook.worksheets[index];
  if (!worksheet) invalid('The XLSX is missing a declared worksheet.');
  const rawRows = nodes(object(sheet.sheetData).row);
  let rowCount = DEFAULT_ROWS, colCount = DEFAULT_COLUMNS;
  const seen = new Set<string>();
  for (const row of rawRows) {
    const rowIndex = integer(attribute(row, 'r'), 'row number') - 1;
    if (rowIndex < 0 || rowIndex >= LIMITS.rows) limit('The XLSX has too many rows.');
    if (['outlineLevel', 'collapsed', 's', 'customFormat'].some(key => attribute(row, key) && attribute(row, key) !== '0')) unsupported('Grouped or row-formatted cells are not supported.');
    rowCount = Math.max(rowCount, rowIndex + 1);
    for (const cell of nodes(row.c)) {
      const ref = attribute(cell, 'r');
      if (seen.has(ref)) invalid('The worksheet contains duplicate cell addresses.');
      seen.add(ref);
      const coords = coordinates(ref);
      if (coords.row !== rowIndex) invalid('A cell is in the wrong worksheet row.');
      colCount = Math.max(colCount, coords.col + 1);
    }
  }
  if (seen.size > LIMITS.cells) limit('The XLSX contains too many cells.');
  const merges = nodes(object(sheet.mergeCells).mergeCell).map(merge => {
    const endpoints = attribute(merge, 'ref').split(':');
    if (endpoints.length !== 2) invalid('A merged range is malformed.');
    const start = coordinates(endpoints[0]!), end = coordinates(endpoints[1]!);
    if (end.row < start.row || end.col < start.col) invalid('A merged range is inverted.');
    rowCount = Math.max(rowCount, end.row + 1); colCount = Math.max(colCount, end.col + 1);
    return { start, end };
  });
  for (const col of nodes(object(sheet.cols).col)) {
    const max = integer(attribute(col, 'max'), 'column range', 16384);
    if (max > LIMITS.columns) limit('Formatted columns exceed the supported worksheet width.');
    colCount = Math.max(colCount, max);
    if (['outlineLevel', 'collapsed', 'style'].some(key => attribute(col, key) && attribute(col, key) !== '0')) unsupported('Grouped or column-formatted cells are not supported.');
  }
  const extendRange = (value: string) => {
    for (const reference of value.trim().split(/\s+/u)) for (const endpoint of reference.split(':')) {
      if (!endpoint) continue;
      const point = coordinates(endpoint.replaceAll('$', ''));
      rowCount = Math.max(rowCount, point.row + 1); colCount = Math.max(colCount, point.col + 1);
    }
  };
  if (sheet.autoFilter) extendRange(attribute(object(sheet.autoFilter), 'ref'));
  for (const validation of nodes(object(sheet.dataValidations).dataValidation)) extendRange(attribute(validation, 'sqref'));
  for (const formatting of nodes(sheet.conditionalFormatting)) extendRange(attribute(formatting, 'sqref'));
  for (const link of nodes(object(sheet.hyperlinks).hyperlink)) extendRange(attribute(link, 'ref'));
  for (const view of nodes(object(sheet.sheetViews).sheetView)) if (attribute(object(view.pane), 'topLeftCell')) extendRange(attribute(object(view.pane), 'topLeftCell'));
  for (const rel of relationships(parts, part).values()) if (!rel.external && parts[rel.target]) {
    if (rel.type === `${NS.documentRels}/table`) extendRange(attribute(parseXml(parts[rel.target]!, 'table', NS.sheet), 'ref'));
    if (rel.type === `${NS.documentRels}/comments`) for (const comment of nodes(object(parseXml(parts[rel.target]!, 'comments', NS.sheet).commentList).comment)) extendRange(attribute(comment, 'ref'));
  }
  const format = object(sheet.sheetFormatPr);
  const defaultHeight = Number(attribute(format, 'defaultRowHeight') || 15) * 96 / 72;
  const defaultWidth = attribute(format, 'defaultColWidth') ? columnWidthToPixels(Number(attribute(format, 'defaultColWidth'))) : 64;
  const grid: Grid = { rowHeights: Array.from({ length: LIMITS.rows }, () => defaultHeight), columnWidths: Array.from({ length: LIMITS.columns }, () => defaultWidth) };
  for (const row of rawRows) if (attribute(row, 'ht')) {
    const height = Number(attribute(row, 'ht')) * 96 / 72;
    grid.rowHeights[integer(attribute(row, 'r'), 'row number') - 1] = height > 0 ? height : defaultHeight;
  }
  for (const col of nodes(object(sheet.cols).col)) {
    const width = Number(attribute(col, 'width'));
    if (!Number.isFinite(width) || width < 0 || width === 0 && attribute(col, 'hidden') !== '1') unsupported('Zero-width visible or invalid columns are not supported.');
    const first = integer(attribute(col, 'min'), 'first column') - 1, last = integer(attribute(col, 'max'), 'last column') - 1;
    if (first < 0 || last < first) invalid('A worksheet column range is invalid.');
    for (let c = first; c <= last; c++) grid.columnWidths[c] = width > 0 ? columnWidthToPixels(width) : defaultWidth;
  }
  const cellPictures = picturesBySheet.get(part)!;
  const floating = readFloatingPictures(parts, part, sheet, grid);
  if (cellPictures.length + floating.length > LIMITS.images) limit('The XLSX contains too many pictures.');
  for (const picture of floating) { rowCount = Math.max(rowCount, picture.row + 1); colCount = Math.max(colCount, picture.col + 1); }
  const rows = Array.from({ length: rowCount }, createId), columns = Array.from({ length: colCount }, createId);
  const model: NormalizedSheet = { name, rows, columns, protectedRowId: rows[0]!, protectedColId: columns[0]!, cells: {}, images: {}, merges: [], rowHeights: {}, columnWidths: {}, hidden: info.hidden, rowHidden: {}, columnHidden: {} };
  rows.forEach((id, i) => { model.rowHeights[id] = grid.rowHeights[i]!; });
  columns.forEach((id, i) => { model.columnWidths[id] = grid.columnWidths[i]!; });
  for (const row of rawRows) if (attribute(row, 'hidden') === '1') model.rowHidden![rows[integer(attribute(row, 'r'), 'row number') - 1]!] = true;
  for (const col of nodes(object(sheet.cols).col)) if (attribute(col, 'hidden') === '1') {
    for (let c = integer(attribute(col, 'min'), 'first column') - 1; c < integer(attribute(col, 'max'), 'last column'); c++) model.columnHidden![columns[c]!] = true;
  }
  const pane = object(nodes(object(sheet.sheetViews).sheetView)[0]?.pane);
  if (Object.keys(pane).length) {
    const xSplit = integer(attribute(pane, 'xSplit') || '0', 'frozen columns', LIMITS.columns);
    const ySplit = integer(attribute(pane, 'ySplit') || '0', 'frozen rows', LIMITS.rows);
    const start = attribute(pane, 'topLeftCell') ? coordinates(attribute(pane, 'topLeftCell')) : { row: ySplit, col: xSplit };
    model.freeze = { xSplit, ySplit, startRow: start.row, startColumn: start.col };
  }
  const imageAddresses = new Set(cellPictures.map(picture => picture.address));
  for (const row of rawRows) for (const node of nodes(row.c)) {
    const ref = attribute(node, 'r'), { row: r, col: c } = coordinates(ref);
    const native = worksheet.getCell(ref);
    const cell: CellData = imageAddresses.has(ref) ? {} : readRawCell(node, strings, native.formula);
    const rich = imageAddresses.has(ref) ? undefined : readRichCell(native.value, theme);
    if (rich) cell.p = rich;
    const style = fromExcelStyle(worksheet.getCell(ref).style, theme);
    if (style) cell.s = style;
    if (Object.keys(cell).length) model.cells[cellKey(rows[r]!, columns[c]!)] = cell;
  }
  for (const { start, end } of merges) model.merges.push({ startRowId: rows[start.row]!, endRowId: rows[end.row]!, startColId: columns[start.col]!, endColId: columns[end.col]! });
  for (const picture of cellPictures) {
    const { row, col } = coordinates(picture.address);
    const rowId = rows[row]!, colId = columns[col]!, id = cellImageId(rowId, colId);
    model.cells[cellKey(rowId, colId)] = { ...model.cells[cellKey(rowId, colId)], imageId: id };
    const image: OfficeImage = { id, kind: 'cell', rowId, colId, assetId: 'staged', url: '', width: picture.image.width, height: picture.image.height, offsetX: 0, offsetY: 0, ...(picture.altText !== undefined ? { altText: picture.altText } : {}) };
    model.images[id] = image; staged.push({ picture, image });
  }
  for (const picture of floating) {
    const id = createId();
    const image: OfficeImage = { id, kind: 'floating', rowId: rows[picture.row]!, colId: columns[picture.col]!, assetId: 'staged', url: '', width: picture.width, height: picture.height, offsetX: picture.offsetX, offsetY: picture.offsetY, anchorMode: picture.anchorMode, ...(picture.altText !== undefined ? { altText: picture.altText } : {}) };
    model.images[id] = image; staged.push({ picture, image });
  }
  validateMerges(model);
  imported.push({ id, sheet: model });
  featureSheets.push({ id, sheet: model, worksheet, part, xml: sheet });
  }
  const nativeResources = importNativeFeatures(parts, featureSheets, theme);
  const conditionalResource = importConditionalFormatting(parts, featureSheets, theme);
  if (conditionalResource) nativeResources.push(conditionalResource);
  const resources = readCommunityExtension(parts, featureSheets) ?? nativeResources;
  const model = composeDocument(imported, infos[0]!.name, resources);
  // All unsupported features and bounds across every sheet are checked before asset side effects.
  try { validateDocument(model); } catch (error) { if (error instanceof XlsxConversionError) throw error; invalid('The XLSX document exceeds the supported data model.'); }
  for (const [index, { picture, image }] of staged.entries()) {
    const saved = await options.writeAsset(picture.image.bytes, { mimeType: picture.image.mimeType, filename: `import-image-${index + 1}.${picture.image.extension}` });
    image.assetId = saved.assetId; image.url = saved.url;
  }
  validateDocument(model);
  return model;
}

function validateMerges(model: NormalizedSheet): void {
  const occupied = new Set<string>();
  for (const merge of model.merges) {
    const r1 = model.rows.indexOf(merge.startRowId), r2 = model.rows.indexOf(merge.endRowId), c1 = model.columns.indexOf(merge.startColId), c2 = model.columns.indexOf(merge.endColId);
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      const key = cellKey(model.rows[r]!, model.columns[c]!);
      if (occupied.has(key)) unsupported('Overlapping merged cells are not supported.');
      occupied.add(key);
      const cell = model.cells[key];
      if ((r !== r1 || c !== c1) && cell && (cell.f || cell.imageId || cell.v != null && cell.v !== '')) unsupported('Merged ranges with values or pictures outside the top-left cell are not supported.');
    }
  }
}

export async function exportXlsx(model: NormalizedDoc, options: ExportOptions): Promise<Uint8Array> {
  try { validateDocument(model); } catch { throw new XlsxConversionError('INVALID_DOCUMENT', 'The document cannot be exported because its data is invalid.'); }
  const sheets = listSheets(model);
  const names = new Set<string>();
  for (const { sheet } of sheets) {
    if (!sheet.name || sheet.name.length > 31 || /[\\/*?:\[\]]/.test(sheet.name) || sheet.name.startsWith("'") || sheet.name.endsWith("'") || names.has(sheet.name.toLowerCase())) unsupported('Excel worksheet names must be unique, contain 1–31 characters and cannot contain \\ / * ? : [ ] or boundary apostrophes.');
    names.add(sheet.name.toLowerCase());
    validateMerges(sheet);
  }
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Open-source Office prototype'; workbook.calcProperties.fullCalcOnLoad = true;
  const cellPictureSheets: CellPictureOutput[] = [];
  const floatingSheets: { part: string; pictures: FloatingPicture[]; grid: Grid; drawingIndex: number }[] = [];
  const featureSheets: FeatureSheet[] = [];
  for (const [index, { sheet }] of sheets.entries()) {
  const worksheet = workbook.addWorksheet(sheet.name, { state: sheet.hidden === 2 ? 'veryHidden' : sheet.hidden === 1 ? 'hidden' : 'visible' });
  const grid: Grid = { rowHeights: sheet.rows.map(id => sheet.rowHeights[id] ?? 28), columnWidths: sheet.columns.map(id => sheet.columnWidths[id] ?? 100) };
  grid.rowHeights.forEach((height, r) => { const row = worksheet.getRow(r + 1); row.height = height * 72 / 96; row.hidden = sheet.rowHidden?.[sheet.rows[r]!] === true; });
  grid.columnWidths.forEach((width, c) => { const col = worksheet.getColumn(c + 1); col.width = pixelsToColumnWidth(width); col.hidden = sheet.columnHidden?.[sheet.columns[c]!] === true; });
  if (sheet.freeze && (sheet.freeze.xSplit || sheet.freeze.ySplit)) worksheet.views = [{ state: 'frozen', xSplit: sheet.freeze.xSplit, ySplit: sheet.freeze.ySplit, topLeftCell: address(sheet.freeze.startRow, sheet.freeze.startColumn) }];
  for (const [key, data] of Object.entries(sheet.cells)) {
    const [rowId, colId] = splitCellKey(key), r = sheet.rows.indexOf(rowId), c = sheet.columns.indexOf(colId);
    if (r < 0 || c < 0) continue; // Inactive stable IDs remain in the CRDT for concurrent-delete resolution.
    const cell = worksheet.getCell(r + 1, c + 1);
    cell.style = toExcelStyle(data.s);
    if ('si' in data && data.si != null && !data.f) unsupported('A shared formula must be expanded before exporting.');
    if (data.imageId) cell.value = { error: ExcelJS.ErrorValue.Value };
    else if (data.f) {
      const formula = data.f.startsWith('=') ? data.f.slice(1) : data.f;
      // Formula results are computed by each editor; CRDT values may still contain
      // an older imported cache after a dependency changes. Let Excel recalculate.
      cell.value = { formula };
    } else if (data.t === 4) cell.value = { error: String(data.v) as ExcelJS.ErrorValue };
    else if (data.v != null) cell.value = data.v;
    if (data.p && !data.f && !data.imageId) writeRichCell(data, cell);
  }
  for (const merge of sheet.merges) worksheet.mergeCells(sheet.rows.indexOf(merge.startRowId) + 1, sheet.columns.indexOf(merge.startColId) + 1, sheet.rows.indexOf(merge.endRowId) + 1, sheet.columns.indexOf(merge.endColId) + 1);
  const cellPictures: CellPicture[] = [], floating: FloatingPicture[] = [];
  for (const image of visibleImages(sheet)) {
    let bytes: Uint8Array;
    try { bytes = await options.readAsset(image.assetId); } catch { throw new XlsxConversionError('ASSET_UNAVAILABLE', 'A document picture is unavailable.'); }
    const decoded: ImageBytes = inspectImage(bytes);
    const r = sheet.rows.indexOf(image.rowId), c = sheet.columns.indexOf(image.colId);
    if (image.kind === 'cell') cellPictures.push({ address: address(r, c), image: decoded, ...(image.altText !== undefined ? { altText: image.altText } : {}) });
    else floating.push({ row: r, col: c, offsetX: image.offsetX, offsetY: image.offsetY, width: image.width, height: image.height, anchorMode: image.anchorMode ?? 'oneCell', image: decoded, ...(image.altText !== undefined ? { altText: image.altText } : {}) });
  }
  const part = `xl/worksheets/sheet${index + 1}.xml`;
  cellPictureSheets.push({ part, pictures: cellPictures });
  floatingSheets.push({ part, pictures: floating, grid, drawingIndex: index + 1 });
  featureSheets.push({ id: sheets[index]!.id, sheet, worksheet, part });
  }
  exportNativeFeatures(model, featureSheets);
  seedConditionalFormatting(model.resources ?? [], featureSheets);
  const parts = openPackage(new Uint8Array(await workbook.xlsx.writeBuffer()));
  patchNativeFeatures(parts, model, featureSheets);
  patchConditionalFormatting(parts, model.resources ?? [], featureSheets);
  writeWorkbookCellPictures(parts, cellPictureSheets);
  for (const sheet of floatingSheets) writeFloatingPictures(parts, sheet.part, sheet.pictures, sheet.grid, sheet.drawingIndex);
  writeCommunityExtension(parts, model, featureSheets);
  return savePackage(parts);
}
