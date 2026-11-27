/** Public IWorkbookData.resources wire shape. This module has no editor/runtime dependency. */
export interface PluginResource { name: string; data: string }
export type JsonValue = null | string | number | boolean | JsonValue[] | JsonObject;
export interface JsonObject { [key: string]: JsonValue }
export type ResourceKind = 'resource' | 'conditionalFormatting' | 'validation' | 'filterRange' | 'filterColumn'
  | 'note' | 'table' | 'tableState' | 'threadComment' | 'opaque';
export interface ResourceEntry {
  resourceName: string;
  sheetId: string;
  kind: ResourceKind;
  id: string;
  value: JsonValue;
  order?: number;
  rootId?: string;
  parentId?: string;
}

export const RESOURCE_NAMES = {
  conditionalFormatting: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN', filter: 'SHEET_FILTER_PLUGIN',
  validation: 'SHEET_DATA_VALIDATION_PLUGIN', note: 'SHEET_NOTE_PLUGIN', table: 'SHEET_TABLE_PLUGIN',
  threadComment: 'SHEET_UNIVER_THREAD_COMMENT_PLUGIN',
} as const;
const known = new Set<string>(Object.values(RESOURCE_NAMES));
const record = (value: unknown): value is JsonObject => Boolean(value) && typeof value === 'object' && !Array.isArray(value);
const object = (value: JsonValue): JsonObject => { if (!record(value)) throw new Error('Invalid plugin resource object'); return value; };
const identifier = (value: JsonValue | undefined): string => { if (typeof value !== 'string' || !value) throw new Error('Invalid plugin entity identifier'); return value; };
const order = (a: ResourceEntry, b: ResourceEntry) => (a.order ?? 0) - (b.order ?? 0) || a.id.localeCompare(b.id);
export const resourceEntryKey = (entry: Pick<ResourceEntry, 'resourceName' | 'sheetId' | 'kind' | 'id'>): string =>
  JSON.stringify([entry.resourceName, entry.sheetId, entry.kind, entry.id]);

/** Split official snapshots by rule/comment/table identity, never one workbook-wide LWW value. */
export function decodeResourceEntries(resources: readonly PluginResource[] = []): Record<string, ResourceEntry> {
  const entries: Record<string, ResourceEntry> = Object.create(null) as Record<string, ResourceEntry>;
  const add = (entry: ResourceEntry) => {
    const key = resourceEntryKey(entry);
    if (Object.hasOwn(entries, key)) throw new Error(`Duplicate plugin entity: ${entry.resourceName}`);
    entries[key] = entry;
  };
  for (const resource of resources) {
    const name = resource.name;
    if (!known.has(name)) { add({ resourceName: name, sheetId: '', kind: 'opaque', id: 'resource', value: resource.data }); continue; }
    const parsed: unknown = resource.data.trim() ? JSON.parse(resource.data) : {};
    if (!record(parsed)) throw new Error(`Invalid plugin resource: ${name}`);
    add({ resourceName: name, sheetId: '', kind: 'resource', id: 'resource', value: null });
    for (const [sheetId, value] of Object.entries(parsed)) {
      const base = { resourceName: name, sheetId };
      if (name === RESOURCE_NAMES.conditionalFormatting || name === RESOURCE_NAMES.validation) {
        if (!Array.isArray(value)) throw new Error(`Invalid rule list: ${name}`);
        value.forEach((rule, index) => { const item = object(rule);
          add({ ...base, kind: name === RESOURCE_NAMES.validation ? 'validation' : 'conditionalFormatting',
            id: identifier(item[name === RESOURCE_NAMES.validation ? 'uid' : 'cfId']), order: index, value: item }); });
      } else if (name === RESOURCE_NAMES.filter) {
        const filter = object(value); const { filterColumns, ...range } = filter;
        add({ ...base, kind: 'filterRange', id: 'range', value: range });
        if (filterColumns !== undefined && !Array.isArray(filterColumns)) throw new Error('Invalid filter columns');
        (filterColumns ?? []).forEach((column, index) => { const item = object(column);
          if (!Number.isSafeInteger(item.colId) || Number(item.colId) < 0) throw new Error('Invalid filter column');
          add({ ...base, kind: 'filterColumn', id: String(item.colId), order: index, value: item }); });
      } else if (name === RESOURCE_NAMES.note) {
        for (const columns of Object.values(object(value))) for (const note of Object.values(object(columns))) {
          const item = object(note); add({ ...base, kind: 'note', id: identifier(item.id), value: item });
        }
      } else if (name === RESOURCE_NAMES.table) {
        const tableData = Array.isArray(value) ? { tables: value } : object(value);
        const { tables, ...state } = tableData;
        if (!Array.isArray(tables)) throw new Error('Invalid table list');
        add({ ...base, kind: 'tableState', id: 'state', value: state });
        tables.forEach((table, index) => { const item = object(table);
          add({ ...base, kind: 'table', id: identifier(item.id), order: index, value: item }); });
      } else if (name === RESOURCE_NAMES.threadComment) {
        if (!Array.isArray(value)) throw new Error('Invalid comment list');
        const comment = (value: JsonValue, index: number, rootId?: string, parentId?: string) => {
          const item = object(value); const id = identifier(item.id); const { children, ...body } = item;
          add({ ...base, kind: 'threadComment', id, rootId: rootId ?? id, ...(parentId ? { parentId } : {}), order: index, value: body });
          if (children !== undefined && !Array.isArray(children)) throw new Error('Invalid comment replies');
          (children ?? []).forEach((child, childIndex) => comment(child, childIndex, rootId ?? id, id));
        };
        value.forEach((item, index) => comment(item, index));
      }
    }
  }
  return entries;
}

/** Reassemble only public resource JSON; caches and unknown resources are preserved. */
export function encodeResourceEntries(entries: Readonly<Record<string, ResourceEntry>>): PluginResource[] {
  const grouped = new Map<string, ResourceEntry[]>();
  for (const entry of Object.values(entries)) grouped.set(entry.resourceName, [...grouped.get(entry.resourceName) ?? [], entry]);
  const result: PluginResource[] = [];
  for (const [name, items] of [...grouped].sort(([a], [b]) => a.localeCompare(b))) {
    const opaque = items.find(item => item.kind === 'opaque');
    if (opaque) { if (items.length !== 1 || typeof opaque.value !== 'string') throw new Error('Invalid opaque resource');
      result.push({ name, data: opaque.value }); continue; }
    const root: JsonObject = Object.create(null) as JsonObject;
    const sheets = new Set(items.filter(item => item.kind !== 'resource').map(item => item.sheetId));
    for (const sheetId of sheets) {
      const records = items.filter(item => item.sheetId === sheetId).sort(order);
      if (name === RESOURCE_NAMES.conditionalFormatting || name === RESOURCE_NAMES.validation) {
        root[sheetId] = records.map(item => item.value);
      } else if (name === RESOURCE_NAMES.filter) {
        const range = records.find(item => item.kind === 'filterRange');
        if (range) { const columns = records.filter(item => item.kind === 'filterColumn').map(item => item.value);
          root[sheetId] = { ...object(range.value), ...(columns.length ? { filterColumns: columns } : {}) }; }
      } else if (name === RESOURCE_NAMES.note) {
        const notes: JsonObject = Object.create(null) as JsonObject;
        for (const record of records) {
          const note = object(record.value); const row = String(note.row); const col = String(note.col);
          const columns = notes[row] === undefined ? {} : object(notes[row]!); columns[col] = note; notes[row] = columns;
        }
        root[sheetId] = notes;
      } else if (name === RESOURCE_NAMES.table) {
        const state = records.find(item => item.kind === 'tableState');
        root[sheetId] = { ...(state ? object(state.value) : {}), tables: records.filter(item => item.kind === 'table').map(item => item.value) };
      } else if (name === RESOURCE_NAMES.threadComment) {
        const build = (entry: ResourceEntry): JsonObject => {
          const children = records.filter(child => child.parentId === entry.id).sort(order).map(build);
          return { ...object(entry.value), ...(children.length ? { children } : {}) };
        };
        root[sheetId] = records.filter(item => !item.parentId).sort(order).map(build);
      } else throw new Error(`Unknown normalized resource: ${name}`);
    }
    result.push({ name, data: JSON.stringify(root) });
  }
  return result;
}

export const splitPluginResources = decodeResourceEntries;
export const joinPluginResources = encodeResourceEntries;
