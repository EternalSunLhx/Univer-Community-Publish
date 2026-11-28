export type OfficeKind = 'sheet' | 'doc' | 'slide';
export type NativeOfficeKind = Exclude<OfficeKind, 'sheet'>;
export type JsonValue = null | boolean | number | string | JsonValue[] | { [key: string]: JsonValue };
export interface NativeOfficeModel { schemaVersion: 1; kind: NativeOfficeKind; snapshot: Record<string, JsonValue> }
export interface NativeSnapshotReply { kind: NativeOfficeKind; model: NativeOfficeModel; version: string; revision: number }
export const MAX_NATIVE_DOCUMENT_BYTES = 32 * 1024 * 1024;
export const MAX_NATIVE_IMAGE_BYTES = 10 * 1024 * 1024;

export function officeKind(value: unknown = 'sheet'): OfficeKind {
  if (value === 'sheet' || value === 'doc' || value === 'slide') return value;
  throw new Error('Unsupported Office document kind.');
}

function record(value: unknown): value is Record<string, JsonValue> {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

/** Native snapshots remain separate from the spreadsheet schema and its Yjs roots. */
export function assertNativeOfficeModel(value: unknown): asserts value is NativeOfficeModel {
  if (!record(value) || value.schemaVersion !== 1 || !['doc', 'slide'].includes(String(value.kind))
    || !record(value.snapshot) || Object.keys(value).some(key => !['schemaVersion', 'kind', 'snapshot'].includes(key))) {
    throw new Error('A versioned document or presentation snapshot is required.');
  }
  const pending: { value: unknown; depth: number }[] = [{ value, depth: 0 }];
  let count = 0;
  while (pending.length) {
    const item = pending.pop()!;
    if (++count > 400_000 || item.depth > 64) throw new Error('The Office snapshot is too complex.');
    const child = item.value;
    if (child === null || typeof child === 'boolean') continue;
    if (typeof child === 'string') { if (child.length > 16 * 1024 * 1024) throw new Error('Office text is too long.'); continue; }
    if (typeof child === 'number') { if (!Number.isFinite(child) || Math.abs(child) > 1e12) throw new Error('Invalid Office numeric value.'); continue; }
    if (typeof child !== 'object') throw new Error('Office snapshots contain JSON values only.');
    if (Array.isArray(child)) {
      if (child.length > 100_000) throw new Error('An Office list is too large.');
      for (const entry of child) pending.push({ value: entry, depth: item.depth + 1 });
    } else {
      const prototype = Object.getPrototypeOf(child);
      if (prototype !== Object.prototype && prototype !== null) throw new Error('Invalid Office object prototype.');
      const entries = Object.entries(child);
      if (entries.length > 20_000) throw new Error('An Office object is too large.');
      for (const [key, entry] of entries) {
        if (['__proto__', 'prototype', 'constructor'].includes(key) || key.length > 1000) throw new Error('Unsafe Office object key.');
        pending.push({ value: entry, depth: item.depth + 1 });
      }
    }
  }
  const snapshot = value.snapshot;
  if (value.kind === 'doc') {
    const body = snapshot.body;
    if (!record(body) || typeof body.dataStream !== 'string' || !body.dataStream.endsWith('\r\n')) throw new Error('The document body must end with its native paragraph terminator.');
    const dataStream = body.dataStream;
    for (const field of ['paragraphs', 'sectionBreaks']) {
      const entries = body[field];
      if (entries !== undefined && (!Array.isArray(entries) || entries.some(entry => !record(entry)
        || !Number.isSafeInteger(entry.startIndex) || Number(entry.startIndex) < 0 || Number(entry.startIndex) >= dataStream.length))) {
        throw new Error('Document paragraph or section coordinates are invalid.');
      }
    }
  } else {
    if (!Array.isArray(snapshot.slides) || snapshot.slides.length < 1 || snapshot.slides.length > 200) throw new Error('A presentation needs between 1 and 200 slides.');
    const ids = new Set<string>();
    for (const slide of snapshot.slides) {
      if (!record(slide) || typeof slide.id !== 'string' || !slide.id || slide.id.length > 200 || ids.has(slide.id)
        || !Array.isArray(slide.elements) || slide.elements.length > 2000) throw new Error('A presentation slide is invalid.');
      ids.add(slide.id);
      const elementIds = new Set<string>();
      for (const element of slide.elements) {
        if (!record(element) || typeof element.id !== 'string' || !element.id || element.id.length > 200 || elementIds.has(element.id)
          || typeof element.type !== 'string' || ['audio', 'video'].includes(element.type)) throw new Error('Presentation element identities or media types are unsupported.');
        elementIds.add(element.id);
        for (const key of ['left', 'top', 'width', 'height', 'rotate']) if (element[key] !== undefined
          && (typeof element[key] !== 'number' || Math.abs(Number(element[key])) > 100_000
            || (['width', 'height'].includes(key) && Number(element[key]) < 0))) throw new Error('Presentation element bounds are invalid.');
      }
    }
    if (typeof snapshot.viewportSize !== 'number' || snapshot.viewportSize < 100 || snapshot.viewportSize > 10000
      || typeof snapshot.viewportRatio !== 'number' || snapshot.viewportRatio < 0.1 || snapshot.viewportRatio > 4) throw new Error('Presentation viewport bounds are invalid.');
  }
  if (new TextEncoder().encode(JSON.stringify(value)).length > MAX_NATIVE_DOCUMENT_BYTES) throw new Error('The Office snapshot exceeds 32 MiB.');
}

export function createNativeOfficeModel(kind: NativeOfficeKind, documentId: string, title: string): NativeOfficeModel {
  if (kind === 'doc') return { schemaVersion: 1, kind, snapshot: {
    id: documentId, title, body: { dataStream: '\r\n', paragraphs: [{ startIndex: 0 }], sectionBreaks: [{ startIndex: 1 }] },
    // Univer document geometry uses 96-DPI layout pixels, including margins.
    documentStyle: { pageSize: { width: 210 * 96 / 25.4, height: 297 * 96 / 25.4 },
      marginTop: 96, marginBottom: 96, marginLeft: 96, marginRight: 96 },
  } };
  return { schemaVersion: 1, kind, snapshot: {
    title, slides: [{ id: `${documentId}-slide-1`, elements: [] }], viewportSize: 1000, viewportRatio: 0.5625,
    theme: { themeColors: ['#5b9bd5', '#ed7d31', '#a5a5a5', '#ffc000', '#4472c4', '#70ad47'],
      fontColor: '#333', fontName: '', backgroundColor: '#fff',
      shadow: { h: 3, v: 3, blur: 2, color: '#808080' }, outline: { color: '#525252', width: 2, style: 'solid' } },
  } };
}

/** Values are validated by the server against this document's asset namespace. */
export function nativeImageSources(model: NativeOfficeModel): string[] {
  const sources = new Set<string>();
  const pending: JsonValue[] = [model.snapshot];
  while (pending.length) {
    const value = pending.pop();
    if (Array.isArray(value)) { for (const child of value) pending.push(child); continue; }
    if (!record(value)) continue;
    for (const [key, child] of Object.entries(value)) {
      if (typeof child === 'string' && ['src', 'source', 'poster'].includes(key)) sources.add(child);
      else if (child && typeof child === 'object') pending.push(child);
    }
  }
  return [...sources];
}
