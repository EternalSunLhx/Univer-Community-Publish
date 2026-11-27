import { composeStyles, LocaleType, type ICellData, type IStyleData, type IWorkbookData } from '@univerjs/core';
import { cellImageId, cellKey, composeDocument, getSheet, LIMITS, listSheets, PRIMARY_SHEET_ID, splitCellKey, visibleImages,
  type CellData, type NormalizedDoc, type NormalizedSheet } from '../shared/model.js';
import { normalizeNativeCell } from './native-cell.js';
import { RESOURCE_NAMES, joinPluginResources, splitPluginResources } from '../shared/plugin-resources.js';
import { SDK_VERSION } from '../shared/sdk-version.js';

export interface SheetIdentities { rows: string[]; columns: string[] }
export type WorkbookIdentities = Record<string, SheetIdentities>;
export const equalSnapshot = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);
export function nativeCell(cell: CellData): ICellData {
  const { imageId: _imageId, ...raw } = structuredClone(cell);
  return { ...raw, v: cell.imageId ? null : cell.v ?? null, f: cell.f ?? null,
    p: cell.imageId ? null : cell.p ? structuredClone(cell.p) : null, s: cell.s ? structuredClone(cell.s) : null };
}

export function workbookSnapshot(model: NormalizedDoc, id: string): IWorkbookData {
  const sheets: IWorkbookData['sheets'] = {};
  for (const { id: sheetId, sheet } of listSheets(model)) {
    const rowIndex = new Map(sheet.rows.map((key, index) => [key, index]));
    const colIndex = new Map(sheet.columns.map((key, index) => [key, index]));
    const cellData: Record<number, Record<number, ICellData>> = {};
    for (const [key, cell] of Object.entries(sheet.cells)) {
      const [rowId, colId] = splitCellKey(key); const row = rowIndex.get(rowId); const col = colIndex.get(colId);
      if (row !== undefined && col !== undefined) (cellData[row] ??= {})[col] = nativeCell(cell);
    }
    sheets[sheetId] = {
      id: sheetId, name: sheet.name, rowCount: sheet.rows.length, columnCount: sheet.columns.length,
      cellData, defaultRowHeight: 28, defaultColumnWidth: 100, hidden: sheet.hidden ?? 0,
      ...(sheet.freeze ? { freeze: structuredClone(sheet.freeze) } : {}),
      rowData: Object.fromEntries(sheet.rows.flatMap((rowId, index) => sheet.rowHeights[rowId] || sheet.rowHidden?.[rowId]
        ? [[index, { ...(sheet.rowHeights[rowId] ? { h: sheet.rowHeights[rowId], ia: 0 } : {}), ...(sheet.rowHidden?.[rowId] ? { hd: 1 } : {}) }]] : [])),
      columnData: Object.fromEntries(sheet.columns.flatMap((colId, index) => sheet.columnWidths[colId] || sheet.columnHidden?.[colId]
        ? [[index, { ...(sheet.columnWidths[colId] ? { w: sheet.columnWidths[colId] } : {}), ...(sheet.columnHidden?.[colId] ? { hd: 1 } : {}) }]] : [])),
      mergeData: sheet.merges.map(merge => ({ startRow: rowIndex.get(merge.startRowId)!, endRow: rowIndex.get(merge.endRowId)!,
        startColumn: colIndex.get(merge.startColId)!, endColumn: colIndex.get(merge.endColId)! })),
    };
  }
  return { id, name: model.name, appVersion: SDK_VERSION, locale: LocaleType.ZH_CN, sheetOrder: listSheets(model).map(item => item.id),
    sheets, styles: {}, resources: structuredClone(model.resources ?? []) };
}

/** Keep row/column identities separate from native coordinates until the CAS commit is acknowledged. */
export function identitiesFromModel(model: NormalizedDoc): WorkbookIdentities {
  return Object.fromEntries(listSheets(model).map(({ id, sheet }) => [id, { rows: [...sheet.rows], columns: [...sheet.columns] }]));
}

export function normalizeWorkbookSnapshot(snapshot: IWorkbookData, base: NormalizedDoc, identities: WorkbookIdentities,
  createId: () => string, copySources: Record<string, string> = {}): NormalizedDoc {
  const result: { id: string; sheet: NormalizedSheet }[] = [];
  const path = (url: string) => { try { return new URL(url, 'https://office.invalid').pathname; } catch { return ''; } };
  const assets = new Map(listSheets(base).flatMap(({ sheet }) => visibleImages(sheet).map(image => [path(image.url), image] as const)));
  for (const id of snapshot.sheetOrder) {
    const native = snapshot.sheets[id]; if (!native) throw new Error('工作表数据缺失。');
    const prior = id === PRIMARY_SHEET_ID || base.extraSheets?.[id] ? getSheet(base, id) : undefined;
    const rowCount = native.rowCount ?? prior?.rows.length ?? 100; const columnCount = native.columnCount ?? prior?.columns.length ?? 26;
    if (rowCount < 1 || rowCount > LIMITS.rows || columnCount < 1 || columnCount > LIMITS.columns) throw new Error('工作表行列数量超出当前上限。');
    const coordinates = identities[id] ?? { rows: Array.from({ length: rowCount }, createId), columns: Array.from({ length: columnCount }, createId) };
    if (coordinates.rows.length !== rowCount || coordinates.columns.length !== columnCount) throw new Error('未能确定行列位置，操作未保存，请重试。');
    const { rows, columns } = coordinates;
    const cells: Record<string, CellData> = {};
    const images = structuredClone(prior?.images ?? {});
    const source = copySources[id] ? getSheet(base, copySources[id]) : undefined;
    if (source) for (const image of visibleImages(source).filter(image => image.kind === 'floating')) {
      const row = source.rows.indexOf(image.rowId); const col = source.columns.indexOf(image.colId);
      if (rows[row] && columns[col]) { const imageId = createId(); images[imageId] = { ...structuredClone(image), id: imageId, rowId: rows[row]!, colId: columns[col]! }; }
    }
    const points = new Set<string>();
    for (const [row, values] of Object.entries(native.cellData ?? {})) for (const col of Object.keys(values ?? {})) points.add(`${row}:${col}`);
    for (const [row, data] of Object.entries(native.rowData ?? {})) if (data?.s) columns.forEach((_, col) => points.add(`${row}:${col}`));
    for (const [col, data] of Object.entries(native.columnData ?? {})) if (data?.s) rows.forEach((_, row) => points.add(`${row}:${col}`));
    if (native.defaultStyle) rows.forEach((_, row) => columns.forEach((_, col) => points.add(`${row}:${col}`)));
    const resolveStyle = (reference: IStyleData | string | null | undefined | void) =>
      (typeof reference === 'string' ? snapshot.styles[reference] : reference) ?? null;
    for (const point of points) {
      const [row, col] = point.split(':').map(Number) as [number, number];
      if (!rows[row] || !columns[col]) continue;
      const raw = native.cellData?.[row]?.[col] ?? null;
      const key = cellKey(rows[row]!, columns[col]!); const previous = prior?.cells[key];
      const style = composeStyles(resolveStyle(native.defaultStyle), resolveStyle(native.columnData?.[col]?.s),
        resolveStyle(native.rowData?.[row]?.s), resolveStyle(raw?.s));
      if (style?.tb === 2) throw new Error('暂不支持截断文字，请选择换行或溢出。');
      if (raw?.p?.drawings && Object.keys(raw.p.drawings).length) {
        const drawings = Object.values(raw.p.drawings);
        if (drawings.length !== 1) throw new Error('每个单元格暂时只支持一张图片。');
        const drawing = drawings[0];
        const asset = drawing && 'source' in drawing && typeof drawing.source === 'string' ? assets.get(path(drawing.source)) : undefined;
        if (!asset) throw new Error('此图片未关联当前文件的资产，请使用图片上传或粘贴入口。');
        const imageId = cellImageId(rows[row]!, columns[col]!);
        images[imageId] = { ...structuredClone(asset), id: imageId, kind: 'cell', rowId: rows[row]!, colId: columns[col]! };
        cells[key] = { imageId, ...(Object.keys(style).length ? { s: style } : {}) }; continue;
      }
      const value = normalizeNativeCell(raw, previous, style ?? null);
      if (Object.keys(value).length) cells[key] = value;
    }
    const rowHeights: Record<string, number> = {}; const columnWidths: Record<string, number> = {};
    const rowHidden: Record<string, boolean> = {}; const columnHidden: Record<string, boolean> = {};
    rows.forEach((key, index) => { const row = native.rowData?.[index]; const h = row?.ia && row.ah ? row.ah : row?.h ?? native.defaultRowHeight;
      if (h && h !== 28) rowHeights[key] = h; if (row?.hd) rowHidden[key] = true; });
    columns.forEach((key, index) => { const col = native.columnData?.[index]; const w = col?.w ?? native.defaultColumnWidth;
      if (w && w !== 100) columnWidths[key] = w; if (col?.hd) columnHidden[key] = true; });
    const cellImages = new Set(Object.values(cells).flatMap(cell => cell.imageId ? [cell.imageId] : []));
    for (const [imageId, image] of Object.entries(images)) if (image.kind === 'cell' && !cellImages.has(imageId)) delete images[imageId];
    result.push({ id, sheet: { name: native.name ?? prior?.name ?? '工作表', rows: [...rows], columns: [...columns], cells,
      images, rowHeights, columnWidths,
      ...(Object.keys(rowHidden).length ? { rowHidden } : {}), ...(Object.keys(columnHidden).length ? { columnHidden } : {}),
      protectedRowId: prior && rows.includes(prior.protectedRowId) ? prior.protectedRowId : rows[0]!,
      protectedColId: prior && columns.includes(prior.protectedColId) ? prior.protectedColId : columns[0]!,
      ...(native.hidden ? { hidden: native.hidden } : {}),
      ...(native.freeze && (native.freeze.xSplit > 0 || native.freeze.ySplit > 0) ? { freeze: structuredClone(native.freeze) } : {}),
      merges: (native.mergeData ?? []).map(range => ({ startRowId: rows[range.startRow]!, endRowId: rows[range.endRow]!,
        startColId: columns[range.startColumn]!, endColId: columns[range.endColumn]! })),
    } });
  }
  const allowed = new Set<string>(Object.values(RESOURCE_NAMES));
  const populated = (snapshot.resources ?? []).filter(resource => {
    if (!allowed.has(resource.name)) return false;
    return Object.values(splitPluginResources([resource])).some(entry => {
      if (['conditionalFormatting', 'validation', 'note', 'table', 'threadComment'].includes(entry.kind)) return true;
      return entry.kind === 'filterRange' && entry.value && typeof entry.value === 'object' && !Array.isArray(entry.value) && Boolean(entry.value.ref);
    });
  });
  const resources = joinPluginResources(splitPluginResources(populated));
  return composeDocument(result, base.name, structuredClone(resources));
}
