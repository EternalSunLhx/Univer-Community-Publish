import { CellValueType, type ICellData, type IStyleData, type IDocumentData } from '@univerjs/core';
import type { CellData } from '../shared/model.js';

function richCellDocument(raw: IDocumentData): IDocumentData {
  // The cell editor adds a full document shell (including infinite page size,
  // empty headers and drawing registries). Persist its text content, not that
  // transient layout. Cell geometry and alignment belong to the worksheet.
  for (const collection of [raw.drawings, raw.tableSource, raw.headers, raw.footers, raw.notes]) {
    if (collection && Object.keys(collection).length) throw new Error('单元格中的嵌入对象暂不支持，请使用图片插入功能。');
  }
  return { id: raw.id, documentStyle: {}, body: structuredClone(raw.body),
    ...(raw.locale ? { locale: raw.locale } : {}) };
}

/** Display documents can contain formatted currency/date text. The typed value is authoritative. */
export function normalizeNativeCell(raw: ICellData | null, prior: CellData | undefined,
  style: IStyleData | null | undefined, styleOnly = false): CellData {
  if (styleOnly) {
    const result = { ...prior };
    if (style && Object.keys(style).length) result.s = structuredClone(style); else delete result.s;
    return result;
  }
  const value: CellData = {};
  if (raw?.ft != null) value.ft = raw.ft;
  if (raw?.fd != null) value.fd = raw.fd;
  if (raw?.ref != null) value.ref = raw.ref;
  if (raw?.xf != null) value.xf = raw.xf;
  if (style && Object.keys(style).length) value.s = structuredClone(style);
  if (prior?.imageId && raw?.p?.drawings && Object.keys(raw.p.drawings).length) {
    value.imageId = prior.imageId; return value;
  }
  if (raw?.f) {
    value.f = raw.f;
    if (prior?.f === raw.f) {
      if (prior.v !== undefined) value.v = prior.v;
      if (prior.t !== undefined) value.t = prior.t;
    } else {
      if (raw.v !== undefined && raw.v !== null) value.v = raw.v;
      if (raw.t !== undefined) value.t = raw.t;
    }
    if (raw.si) value.si = raw.si;
  } else if (raw?.si) {
    value.si = raw.si;
    if (raw.v !== undefined && raw.v !== null) value.v = raw.v;
    if (raw.t !== undefined) value.t = raw.t;
  } else if (typeof raw?.v === 'number' || typeof raw?.v === 'boolean') {
    if (typeof raw.v === 'number' && !Number.isFinite(raw.v)) throw new Error('此内容不是有效数值，编辑未提交。');
    value.v = raw.v;
    value.t = raw.t ?? (typeof raw.v === 'number' ? CellValueType.NUMBER : CellValueType.BOOLEAN);
  } else if (raw?.p?.body?.dataStream) {
    const rich = Boolean(raw.p.body.customRanges?.length || raw.p.body.textRuns?.some(run => run.ts && Object.keys(run.ts).length));
    if (rich) { value.p = richCellDocument(raw.p); if (raw.v !== undefined && raw.v !== null) value.v = raw.v; }
    else value.v = raw.p.body.dataStream.replace(/\r\n$/u, '');
    value.t = CellValueType.STRING;
  } else if (raw?.v !== undefined && raw.v !== null) {
    value.v = raw.v;
    if (raw.t !== undefined) value.t = raw.t;
  }
  return value;
}
