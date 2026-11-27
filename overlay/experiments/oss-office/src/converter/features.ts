import { createHash, randomUUID } from 'node:crypto';
import type ExcelJS from 'exceljs';
import { CustomRangeType, type ICellData, type IRange } from '@univerjs/core';
import { cellKey, type NormalizedDoc, type NormalizedSheet } from '../shared/model.js';
import { decodeResourceEntries, RESOURCE_NAMES, type JsonObject, type JsonValue, type PluginResource } from '../shared/plugin-resources.js';
import { invalid, unsupported, XlsxConversionError } from './errors.js';
import { attribute, escapeXml, integer, nodes, NS, object, parseXml, relationships, textValue, xmlBytes, xmlText, type XmlNode, type XlsxParts } from './package.js';
import { fromExcelStyle, toExcelStyle } from './styles.js';

export interface FeatureSheet { id: string; part: string; sheet: NormalizedSheet; worksheet: ExcelJS.Worksheet; xml?: XmlNode }
const EXTENSION_PART = 'customXml/office-community.xml';
const EXTENSION_NS = 'urn:office-lab:community:xlsx:1';
const jsonObject = (value: unknown): JsonObject => {
  if (!value || typeof value !== 'object' || Array.isArray(value)) unsupported('An XLSX plugin object is malformed.');
  return value as JsonObject;
};
const number = (value: unknown, label: string): number => {
  if (!Number.isFinite(value)) unsupported(`The workbook has an invalid ${label}.`);
  return value as number;
};
export function cellAddress(row: number, col: number): string {
  let result = '';
  for (let c = col + 1; c > 0; c = Math.floor((c - 1) / 26)) result = String.fromCharCode(65 + (c - 1) % 26) + result;
  return result + (row + 1);
}
export function rangeAddress(range: IRange): string { return `${cellAddress(range.startRow, range.startColumn)}:${cellAddress(range.endRow, range.endColumn)}`; }
export function parseAddress(value: string): { row: number; col: number } {
  const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)$/iu.exec(value);
  if (!match) invalid('An XLSX feature has an invalid cell address.');
  return { row: Number(match[2]) - 1, col: [...match[1]!.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1 };
}
export function parseRange(value: string, sheet: NormalizedSheet): IRange {
  const parts = value.split(':');
  if (!parts.length || parts.length > 2) invalid('An XLSX feature has an invalid cell range.');
  const start = parseAddress(parts[0]!), end = parseAddress(parts[1] ?? parts[0]!);
  if (start.row > end.row || start.col > end.col || end.row >= sheet.rows.length || end.col >= sheet.columns.length) unsupported('An XLSX feature range exceeds its worksheet grid.');
  return { startRow: start.row, endRow: end.row, startColumn: start.col, endColumn: end.col };
}
function ranges(value: unknown, sheet: NormalizedSheet): IRange[] {
  if (!Array.isArray(value) || !value.length) unsupported('A plugin rule has no supported ranges.');
  return value.map(item => {
    const range = jsonObject(item);
    return parseRange(rangeAddress({ startRow: number(range.startRow, 'range'), endRow: number(range.endRow, 'range'), startColumn: number(range.startColumn, 'range'), endColumn: number(range.endColumn, 'range') }), sheet);
  });
}
function checkedUrl(value: string): string {
  if (/[\\\u0000-\u001f\u007f]/u.test(value)) unsupported('A hyperlink contains unsupported characters.');
  if (value.startsWith('#')) return value;
  try { const url = new URL(value); if (!['https:', 'http:', 'mailto:'].includes(url.protocol) || url.username || url.password) throw new Error(); }
  catch { unsupported('Only HTTP, HTTPS, mailto and workbook-local hyperlinks are supported.'); }
  return value;
}
function checkStructuredUrls(value: unknown, depth = 0): void {
  if (depth > 40) unsupported('The workbook plugin data is nested too deeply.');
  if (Array.isArray(value)) { value.forEach(item => checkStructuredUrls(item, depth + 1)); return; }
  if (!value || typeof value !== 'object') return;
  for (const [key, item] of Object.entries(value)) {
    if (/^(?:url|href|src|source)$/iu.test(key) && typeof item === 'string') checkedUrl(item);
    else checkStructuredUrls(item, depth + 1);
  }
}
function validateResources(resources: readonly PluginResource[]): void {
  try {
    const known = new Set<string>(Object.values(RESOURCE_NAMES));
    for (const resource of resources) {
      if (!known.has(resource.name)) unsupported('This workbook plugin resource has no supported XLSX adapter.');
      checkStructuredUrls(JSON.parse(resource.data));
    }
    decodeResourceEntries(resources);
  } catch (error) { if (error instanceof XlsxConversionError) throw error; invalid('The workbook plugin resource is malformed.'); }
}
export function richCell(text: string, url?: string, tooltip?: string): ICellData['p'] {
  return { id: randomUUID(), documentStyle: {}, body: { dataStream: text + '\r\n', paragraphs: [{ startIndex: text.length, paragraphId: randomUUID() }],
    ...(url ? { customRanges: [{ rangeId: randomUUID(), startIndex: 0, endIndex: Math.max(0, text.length - 1), rangeType: CustomRangeType.HYPERLINK,
      properties: { url: checkedUrl(url), ...(tooltip ? { tooltip } : {}) } }] } : {}) } };
}
function bodyText(value: unknown): string {
  const body = jsonObject(value);
  return String(body.dataStream ?? '').replace(/\r?\n$/u, '').replace(/\r$/u, '');
}
export function writeRichCell(data: ICellData, cell: ExcelJS.Cell): void {
  if (!data.p?.body) return;
  checkStructuredUrls(data.p);
  const body = data.p.body;
  const text = String(body.dataStream ?? '').replace(/\r\n$/u, '');
  const links = (body.customRanges ?? []).filter(range => typeof range.properties?.url === 'string');
  if (links.length > 1) unsupported('Excel supports one native hyperlink per cell; multiple in-cell links cannot be exported as a single hyperlink.');
  if (links[0]) cell.value = { text, hyperlink: checkedUrl(String(links[0].properties!.url)), ...(typeof links[0].properties?.tooltip === 'string' ? { tooltip: links[0].properties.tooltip } : {}) };
  else if (body.textRuns?.length) {
    const runs: ExcelJS.RichText[] = []; let cursor = 0;
    for (const run of [...body.textRuns].sort((a, b) => a.st - b.st)) {
      if (run.st > cursor) runs.push({ text: text.slice(cursor, run.st) });
      const end = Math.min(text.length, run.ed);
      if (end > run.st) runs.push({ text: text.slice(run.st, end), font: toExcelStyle(run.ts).font });
      cursor = Math.max(cursor, end);
    }
    if (cursor < text.length) runs.push({ text: text.slice(cursor) });
    cell.value = { richText: runs };
  } else cell.value = text;
}

export function readRichCell(value: ExcelJS.CellValue, theme: string[]): ICellData['p'] | undefined {
  if (!value || typeof value !== 'object' || !('richText' in value)) return;
  const text = value.richText.map(run => run.text).join('');
  const p = richCell(text)!; let cursor = 0;
  p.body!.textRuns = value.richText.flatMap(run => {
    const start = cursor; cursor += run.text.length;
    const style = run.font ? fromExcelStyle({ font: run.font }, theme) : undefined;
    return style ? [{ st: start, ed: cursor, ts: style }] : [];
  });
  return p;
}

function add(root: Map<string, JsonObject>, name: string, sheetId: string, value: JsonValue): void {
  const data = root.get(name) ?? {};
  data[sheetId] = value; root.set(name, data);
}
function listResource(resources: readonly PluginResource[], name: string, sheetId: string): JsonValue[] {
  const resource = resources.find(item => item.name === name);
  if (!resource) return [];
  const value = jsonObject(JSON.parse(resource.data))[sheetId];
  if (value === undefined) return [];
  if (!Array.isArray(value)) unsupported('A plugin resource has an invalid rule list.');
  return value;
}
function singleResource(resources: readonly PluginResource[], name: string, sheetId: string): JsonObject | undefined {
  const resource = resources.find(item => item.name === name);
  if (!resource) return;
  const value = jsonObject(JSON.parse(resource.data))[sheetId];
  return value === undefined ? undefined : jsonObject(value);
}

export function importNativeFeatures(parts: XlsxParts, sheets: FeatureSheet[], theme: string[]): PluginResource[] {
  const root = new Map<string, JsonObject>();
  for (const entry of sheets) {
    const { id, sheet, worksheet } = entry;
    const xml = entry.xml!;
    const validationRules = nodes(object(xml.dataValidations).dataValidation).map(node => {
      const type = attribute(node, 'type') || 'none';
      if (!['none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'].includes(type)) unsupported('This XLSX validation type is not supported.');
      const rule: JsonObject = { uid: randomUUID(), type, ranges: attribute(node, 'sqref').trim().split(/\s+/u).map(ref => parseRange(ref, sheet)) as unknown as JsonValue };
      for (const key of ['operator', 'error', 'errorTitle', 'errorStyle', 'prompt', 'promptTitle']) if (attribute(node, key)) rule[key] = attribute(node, key);
      for (const key of ['allowBlank', 'showErrorMessage', 'showInputMessage']) if (attribute(node, key)) rule[key] = ['1', 'true'].includes(attribute(node, key));
      if (attribute(node, 'showDropDown')) rule.showDropDown = !['1', 'true'].includes(attribute(node, 'showDropDown'));
      if (node.formula1 !== undefined) rule.formula1 = textValue(node.formula1);
      if (node.formula2 !== undefined) rule.formula2 = textValue(node.formula2);
      return rule;
    });
    if (validationRules.length) add(root, RESOURCE_NAMES.validation, id, validationRules);
    if (xml.autoFilter) {
      const filter = object(xml.autoFilter), ref = parseRange(attribute(filter, 'ref'), sheet);
      const columns = nodes(filter.filterColumn).map(column => {
        const result: JsonObject = { colId: integer(attribute(column, 'colId'), 'filter column') + ref.startColumn };
        if (column.filters) { const filters = object(column.filters); result.filters = { filters: nodes(filters.filter).map(value => attribute(value, 'val')), ...(['1', 'true'].includes(attribute(filters, 'blank')) ? { blank: true } : {}) }; }
        else if (column.customFilters) { const custom = object(column.customFilters); result.customFilters = { ...(['1', 'true'].includes(attribute(custom, 'and')) ? { and: 1 } : {}), customFilters: nodes(custom.customFilter).map(value => ({ val: attribute(value, 'val'), ...(attribute(value, 'operator') ? { operator: attribute(value, 'operator') } : {}) })) }; }
        else unsupported('Color, date-group and dynamic filter criteria need a dedicated Excel mapping.');
        return result;
      });
      add(root, RESOURCE_NAMES.filter, id, { ref: ref as unknown as JsonValue, ...(columns.length ? { filterColumns: columns } : {}) });
    }
    const notes: JsonObject = {};
    for (const rel of relationships(parts, entry.part).values()) if (rel.type === `${NS.documentRels}/comments`) {
      if (rel.external || !parts[rel.target]) invalid('A cell note relationship is missing.');
      const comments = parseXml(parts[rel.target]!, 'comments', NS.sheet);
      for (const comment of nodes(object(comments.commentList).comment)) {
        const { startRow: row, startColumn: col } = parseRange(attribute(comment, 'ref'), sheet);
        const text = object(comment.text);
        const note = text.r ? nodes(text.r).map(run => textValue(run.t)).join('') : textValue(text.t);
        const cols = (notes[String(row)] ?? {}) as JsonObject;
        cols[String(col)] = { id: randomUUID(), row, col, note, width: 160, height: 100, show: false };
        notes[String(row)] = cols;
      }
    }
    if (Object.keys(notes).length) add(root, RESOURCE_NAMES.note, id, notes);
    const tables: JsonObject[] = [];
    for (const reference of nodes(object(xml.tableParts).tablePart)) {
      const rel = relationships(parts, entry.part).get(attribute(reference, 'id'));
      if (!rel || rel.external || rel.type !== `${NS.documentRels}/table` || !parts[rel.target]) invalid('A table relationship is missing.');
      const table = parseXml(parts[rel.target]!, 'table', NS.sheet);
      const range = parseRange(attribute(table, 'ref'), sheet);
      const columns = nodes(object(table.tableColumns).tableColumn).map(column => ({ id: randomUUID(), displayName: attribute(column, 'name'), dataType: 'none', formula: textValue(column.calculatedColumnFormula), meta: {}, style: {}, ...(attribute(column, 'totalsRowLabel') ? { totalsRowLabel: attribute(column, 'totalsRowLabel') } : {}), ...(attribute(column, 'totalsRowFunction') ? { totalsRowFunction: attribute(column, 'totalsRowFunction') } : {}), ...(column.totalsRowFormula ? { totalsRowFormula: textValue(column.totalsRowFormula) } : {}) }));
      const style = object(table.tableStyleInfo);
      tables.push({ id: randomUUID(), name: attribute(table, 'displayName') || attribute(table, 'name'), range: range as unknown as JsonValue,
        options: { showHeader: attribute(table, 'headerRowCount') !== '0', hasTotalRow: attribute(table, 'totalsRowCount') === '1', showAutoFilter: Boolean(table.autoFilter), ...(attribute(style, 'name') ? { tableStyleId: attribute(style, 'name') } : {}) }, filters: {}, columns, meta: {} });
    }
    if (tables.length) add(root, RESOURCE_NAMES.table, id, { tables, tableFilteredOutRows: [] });
    // Hyperlink relationships are values only, never fetched by the converter.
    for (const link of nodes(object(xml.hyperlinks).hyperlink)) {
      const range = parseRange(attribute(link, 'ref'), sheet);
      const relId = attribute(link, 'id');
      const rel = relId ? relationships(parts, entry.part).get(relId) : undefined;
      const url = attribute(link, 'location') ? '#' + attribute(link, 'location') : rel?.target;
      if (!url || rel && rel.type !== `${NS.documentRels}/hyperlink`) invalid('A worksheet hyperlink relationship is invalid.');
      checkedUrl(url);
      for (let row = range.startRow; row <= range.endRow; row++) for (let col = range.startColumn; col <= range.endColumn; col++) {
        const key = cellKey(sheet.rows[row]!, sheet.columns[col]!);
        const value = sheet.cells[key] ?? { v: attribute(link, 'display') || url, t: 1 };
        value.p = richCell(String(value.v ?? attribute(link, 'display') ?? url), url, attribute(link, 'tooltip') || undefined);
        sheet.cells[key] = value;
      }
    }
    void worksheet; void theme;
  }
  return [...root].map(([name, value]) => ({ name, data: JSON.stringify(value) }));
}

export function exportNativeFeatures(model: NormalizedDoc, sheets: FeatureSheet[]): void {
  const resources = model.resources ?? [];
  validateResources(resources);
  for (const { id, sheet, worksheet } of sheets) {
    const notes = singleResource(resources, RESOURCE_NAMES.note, id);
    if (notes) for (const cols of Object.values(notes)) for (const raw of Object.values(jsonObject(cols))) {
      const note = jsonObject(raw); const row = number(note.row, 'note row'), col = number(note.col, 'note column');
      parseRange(cellAddress(row, col), sheet);
      worksheet.getCell(row + 1, col + 1).note = String(note.note ?? '');
    }
    for (const raw of listResource(resources, RESOURCE_NAMES.threadComment, id)) {
      const comment = jsonObject(raw);
      const range = parseRange(String(comment.ref ?? ''), sheet);
      const lines: string[] = [];
      const append = (value: JsonObject) => {
        lines.push(`${String(value.authorName ?? value.personId ?? 'Comment')}: ${bodyText(value.text)}`);
        if (Array.isArray(value.children)) value.children.forEach(child => append(jsonObject(child)));
      };
      append(comment);
      const cell = worksheet.getCell(range.startRow + 1, range.startColumn + 1);
      const existing = typeof cell.note === 'string' ? cell.note : '';
      cell.note = [existing, '[Community discussion — legacy Excel note]', ...lines].filter(Boolean).join('\n');
    }
    const tableData = singleResource(resources, RESOURCE_NAMES.table, id);
    if (tableData?.tables) for (const raw of tableData.tables as JsonValue[]) {
      const table = jsonObject(raw), range = ranges([table.range], sheet)[0]!, options = jsonObject(table.options ?? {});
      const columns = (table.columns as JsonValue[]).map(rawColumn => {
        const column = jsonObject(rawColumn);
        return { name: String(column.displayName), filterButton: column.showFilterButton !== false, ...(column.totalsRowLabel ? { totalsRowLabel: String(column.totalsRowLabel) } : {}), ...(column.totalsRowFunction ? { totalsRowFunction: String(column.totalsRowFunction) as ExcelJS.TableColumnProperties['totalsRowFunction'] } : {}) };
      });
      const startRow = range.startRow + (options.showHeader === false ? 0 : 1), lastRow = range.endRow - (options.hasTotalRow === true ? 1 : 0);
      const values: ExcelJS.CellValue[][] = [];
      for (let row = startRow; row <= lastRow; row++) values.push(Array.from({ length: range.endColumn - range.startColumn + 1 }, (_, index) => worksheet.getCell(row + 1, range.startColumn + index + 1).value));
      const style = typeof options.tableStyleId === 'string' && /^TableStyle(?:Light|Medium|Dark)\d+$/u.test(options.tableStyleId) ? options.tableStyleId as ExcelJS.TableStyleProperties['theme'] : 'TableStyleMedium2';
      worksheet.addTable({ name: String(table.name), ref: cellAddress(range.startRow, range.startColumn), headerRow: options.showHeader !== false, totalsRow: options.hasTotalRow === true, columns, rows: values, style: { theme: style } });
    }
  }
}

function insertWorksheetXml(xml: string, tag: string, element: string): string {
  const order = ['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'];
  const later = order.slice(order.indexOf(tag) + 1);
  const match = later.length ? new RegExp(`<(?:${later.join('|')})(?:\\s|>)`, 'u').exec(xml) : null;
  return match ? xml.slice(0, match.index) + element + xml.slice(match.index) : xml.replace('</worksheet>', element + '</worksheet>');
}
export function patchNativeFeatures(parts: XlsxParts, model: NormalizedDoc, sheets: FeatureSheet[]): void {
  const resources = model.resources ?? [];
  for (const { id, part, sheet } of sheets) {
    let xml = xmlText(parts[part]!);
    const validation = listResource(resources, RESOURCE_NAMES.validation, id).map(raw => {
      const rule = jsonObject(raw), type = String(rule.type);
      if (['none', 'any'].includes(type)) return '';
      const nativeType = ['listMultiple', 'checkbox'].includes(type) ? 'list' : type;
      if (!['whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'].includes(nativeType)) unsupported('This validation cannot be represented in Excel.');
      const refs = ranges(rule.ranges, sheet).map(rangeAddress).join(' ');
      let attrs = `type="${nativeType}" sqref="${refs}"`;
      for (const key of ['operator', 'error', 'errorTitle', 'errorStyle', 'prompt', 'promptTitle']) if (typeof rule[key] === 'string') attrs += ` ${key}="${escapeXml(String(rule[key]))}"`;
      for (const key of ['allowBlank', 'showErrorMessage', 'showInputMessage']) if (typeof rule[key] === 'boolean') attrs += ` ${key}="${rule[key] ? 1 : 0}"`;
      if (typeof rule.showDropDown === 'boolean') attrs += ` showDropDown="${rule.showDropDown ? 0 : 1}"`;
      const first = type === 'checkbox' ? '"TRUE,FALSE"' : rule.formula1;
      return `<dataValidation ${attrs}>${first !== undefined ? `<formula1>${escapeXml(String(first))}</formula1>` : ''}${rule.formula2 !== undefined ? `<formula2>${escapeXml(String(rule.formula2))}</formula2>` : ''}</dataValidation>`;
    }).filter(Boolean);
    if (validation.length) xml = insertWorksheetXml(xml, 'dataValidations', `<dataValidations count="${validation.length}">${validation.join('')}</dataValidations>`);
    const filter = singleResource(resources, RESOURCE_NAMES.filter, id);
    if (filter) {
      const ref = ranges([filter.ref], sheet)[0]!;
      const columns = Array.isArray(filter.filterColumns) ? filter.filterColumns.map(raw => {
        const column = jsonObject(raw); const colId = number(column.colId, 'filter column') - ref.startColumn;
        if (!Number.isInteger(colId) || colId < 0 || colId > ref.endColumn - ref.startColumn) unsupported('A filter column is outside its range.');
        let body = '';
        if (column.filters) { const criteria = jsonObject(column.filters); body = `<filters${criteria.blank === true ? ' blank="1"' : ''}>${(Array.isArray(criteria.filters) ? criteria.filters : []).map(value => `<filter val="${escapeXml(String(value))}"/>`).join('')}</filters>`; }
        else if (column.customFilters) { const criteria = jsonObject(column.customFilters); body = `<customFilters${criteria.and ? ' and="1"' : ''}>${(criteria.customFilters as JsonValue[]).map(rawRule => { const rule = jsonObject(rawRule); return `<customFilter val="${escapeXml(String(rule.val))}"${rule.operator ? ` operator="${escapeXml(String(rule.operator))}"` : ''}/>`; }).join('')}</customFilters>`; }
        else unsupported('This filter criterion has no native Excel mapping.');
        return `<filterColumn colId="${colId}">${body}</filterColumn>`;
      }).join('') : '';
      xml = insertWorksheetXml(xml, 'autoFilter', `<autoFilter ref="${rangeAddress(ref)}">${columns}</autoFilter>`);
    }
    parts[part] = xmlBytes(xml);
  }
}

function featureFingerprint(parts: XlsxParts): string {
  const hash = createHash('sha256');
  for (const name of Object.keys(parts).filter(name => name.startsWith('xl/')).sort()) {
    hash.update(name); hash.update(parts[name]!);
  }
  return hash.digest('hex');
}
/** The extension preserves public plugin state; Excel displays discussion threads as legacy notes. */
export function writeCommunityExtension(parts: XlsxParts, model: NormalizedDoc, sheets: FeatureSheet[]): void {
  const richCells: Record<string, Record<string, ICellData['p']>> = {};
  for (const { id, sheet } of sheets) {
    const cells: Record<string, ICellData['p']> = {};
    for (const [key, cell] of Object.entries(sheet.cells)) if (cell.p) {
      const split = key.indexOf(':'); const row = sheet.rows.indexOf(key.slice(0, split)), col = sheet.columns.indexOf(key.slice(split + 1));
      if (row >= 0 && col >= 0) cells[cellAddress(row, col)] = cell.p;
    }
    richCells[id] = cells;
  }
  if (sheets.length === 1 && !(model.resources?.length) && !Object.values(richCells).some(value => Object.keys(value).length)) return;
  const payload = Buffer.from(JSON.stringify({ version: 1, sheetIds: sheets.map(sheet => sheet.id), resources: model.resources ?? [], richCells, nativeFingerprint: featureFingerprint(parts) })).toString('base64');
  parts[EXTENSION_PART] = xmlBytes(`<officeCommunity xmlns="${EXTENSION_NS}" version="1"><data>${payload}</data></officeCommunity>`);
  const path = '_rels/.rels';
  const relationship = `<Relationship Id="officeCommunity" Type="${NS.documentRels}/customXml" Target="${EXTENSION_PART}"/>`;
  parts[path] = xmlBytes(parts[path] ? xmlText(parts[path]!).replace('</Relationships>', relationship + '</Relationships>') : `<Relationships xmlns="${NS.rels}">${relationship}</Relationships>`);
  parts['[Content_Types].xml'] = xmlBytes(xmlText(parts['[Content_Types].xml']!).replace('</Types>', `<Override PartName="/${EXTENSION_PART}" ContentType="application/xml"/></Types>`));
}
function extensionPayload(parts: XlsxParts): JsonObject | undefined {
  if (!parts[EXTENSION_PART]) return;
  const root = parseXml(parts[EXTENSION_PART]!, 'officeCommunity', EXTENSION_NS);
  const encoded = textValue(root.data);
  if (encoded.length > 12 * 1024 * 1024 || !/^[A-Za-z0-9+/]*={0,2}$/u.test(encoded)) invalid('The community workbook extension is invalid.');
  let payload: JsonObject;
  try { payload = jsonObject(JSON.parse(Buffer.from(encoded, 'base64').toString('utf8'))); } catch { invalid('The community workbook extension is invalid.'); }
  if (payload.version !== 1 || !Array.isArray(payload.sheetIds) || !Array.isArray(payload.resources)) invalid('The community workbook extension has an incompatible format.');
  if (payload.nativeFingerprint !== featureFingerprint(parts)) unsupported('Native workbook data changed outside the application while community plugin metadata was present. Re-import a copy with the custom community metadata removed to use its native Excel contents.');
  return payload;
}
export function readCommunitySheetIds(parts: XlsxParts, count: number): string[] | undefined {
  const payload = extensionPayload(parts); if (!payload) return;
  const ids = payload.sheetIds as JsonValue[];
  if (ids.length !== count || new Set(ids).size !== count || !ids.includes('sheet-1') || ids.some(id => typeof id !== 'string' || !/^[\w-]{1,100}$/u.test(id))) invalid('The community workbook extension has invalid worksheet identities.');
  return ids as string[];
}
export function readCommunityExtension(parts: XlsxParts, sheets: FeatureSheet[]): PluginResource[] | undefined {
  const payload = extensionPayload(parts); if (!payload) return;
  const ids = readCommunitySheetIds(parts, sheets.length)!;
  const mapping = new Map(ids.map((id, index) => [id, sheets[index]!.id]));
  const storedResources = payload.resources;
  if (!Array.isArray(storedResources)) invalid('The community workbook extension contains invalid resources.');
  const resources = storedResources.map(raw => {
    const resource = jsonObject(raw);
    if (typeof resource.name !== 'string' || typeof resource.data !== 'string') invalid('The community workbook extension contains invalid resources.');
    let value: JsonObject;
    try { value = jsonObject(JSON.parse(resource.data)); } catch { invalid('The community workbook extension contains malformed plugin data.'); }
    const mapped: JsonObject = {};
    for (const [id, data] of Object.entries(value)) { const next = mapping.get(id); if (!next) invalid('A workbook plugin references a missing worksheet.'); mapped[next] = data; }
    return { name: resource.name, data: JSON.stringify(mapped) };
  });
  validateResources(resources);
  const richCells = jsonObject(payload.richCells ?? {});
  for (const [id, raw] of Object.entries(richCells)) {
    const target = sheets.find(sheet => sheet.id === mapping.get(id));
    if (!target) invalid('Rich cell data references a missing worksheet.');
    for (const [ref, p] of Object.entries(jsonObject(raw))) {
      checkStructuredUrls(p);
      const range = parseRange(ref, target.sheet), key = cellKey(target.sheet.rows[range.startRow]!, target.sheet.columns[range.startColumn]!);
      target.sheet.cells[key] = { ...target.sheet.cells[key], p: p as unknown as ICellData['p'] };
    }
  }
  return resources;
}
