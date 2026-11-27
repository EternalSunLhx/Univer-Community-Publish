import { getSheet, listSheets, visibleImages, type NormalizedDoc } from '../shared/model.js';
import { splitPluginResources } from '../shared/plugin-resources.js';
import { HttpError } from './errors.js';

function canonical(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonical);
  if (value && typeof value === 'object') return Object.fromEntries(Object.entries(value).sort(([a], [b]) => a.localeCompare(b)).map(([key, item]) => [key, canonical(item)]));
  return value;
}
function same(left: unknown, right: unknown): boolean { return JSON.stringify(canonical(left)) === JSON.stringify(canonical(right)); }

/** Range-addressed operations use a checked revision; ordinary cell edits retain CRDT merging. */
export function requiresAtomicCommit(current: NormalizedDoc, candidate: NormalizedDoc): boolean {
  const before = listSheets(current), after = listSheets(candidate);
  if (!same(before.map(item => item.id), after.map(item => item.id)) || !same(current.resources ?? [], candidate.resources ?? [])) return true;
  for (const { id, sheet } of before) {
    const next = getSheet(candidate, id);
    for (const key of ['name', 'rows', 'columns', 'merges', 'freeze', 'hidden', 'rowHidden', 'columnHidden', 'protectedRowId', 'protectedColId'] as const) {
      if (!same(sheet[key] ?? null, next[key] ?? null)) return true;
    }
    for (const key of new Set([...Object.keys(sheet.cells), ...Object.keys(next.cells)])) {
      if ((['f', 'si', 'ft', 'fd', 'ref', 'xf'] as const).some(field => !same(sheet.cells[key]?.[field] ?? null, next.cells[key]?.[field] ?? null))) return true;
    }
  }
  return false;
}

export function assertClientChange(current: NormalizedDoc, candidate: NormalizedDoc,
  options: { atomic?: boolean; actorId?: string } = {}): void {
  if (current.name !== candidate.name) throw new HttpError(422, 'CATALOG_RENAME_REQUIRED', 'Rename the file through the workspace catalog.');
  if ((current.structureEpoch ?? 0) !== (candidate.structureEpoch ?? 0)) throw new HttpError(422, 'SERVER_EPOCH_REQUIRED', 'The server owns the worksheet revision.');
  if (!options.atomic && requiresAtomicCommit(current, candidate)) {
    throw new HttpError(409, 'ATOMIC_COMMIT_REQUIRED', '该操作需要新版编辑器确认保存。请保留草稿并刷新页面。');
  }
  const after = new Map(listSheets(candidate).map(item => [item.id, item.sheet]));
  for (const { id, sheet } of listSheets(current)) {
    const next = after.get(id);
    if (!next) continue;
    const advanced = visibleImages(sheet).filter(image => image.kind === 'floating' && image.anchorMode && image.anchorMode !== 'oneCell');
    if (advanced.length && (!same(sheet.rows, next.rows) || !same(sheet.columns, next.columns)
      || !same(sheet.rowHeights, next.rowHeights) || !same(sheet.columnWidths, next.columnWidths))) {
      throw new HttpError(422, 'ADVANCED_IMAGE_LAYOUT_LOCKED', 'Convert the imported advanced picture anchors before changing this worksheet geometry.');
    }
    for (const image of advanced) if (next.images[image.id] && next.images[image.id]!.anchorMode !== image.anchorMode) {
      throw new HttpError(422, 'ANCHOR_MODE_LOCKED', 'Imported image anchor modes cannot be changed by a client update.');
    }
  }
  if (options.actorId) {
    const old = splitPluginResources(current.resources ?? []);
    for (const [key, entry] of Object.entries(splitPluginResources(candidate.resources ?? []))) {
      if (entry.kind !== 'threadComment' || same(entry, old[key])) continue;
      const author = entry.value && typeof entry.value === 'object' && !Array.isArray(entry.value) ? entry.value.personId : undefined;
      const prior = old[key]?.value;
      const priorAuthor = prior && typeof prior === 'object' && !Array.isArray(prior) ? prior.personId : undefined;
      if ((!old[key] || priorAuthor !== author) && author !== options.actorId) {
        throw new HttpError(403, 'COMMENT_AUTHOR_REJECTED', 'A new comment must use the signed-in user as its author.');
      }
    }
  }
}
