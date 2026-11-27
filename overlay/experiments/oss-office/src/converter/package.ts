import { unzipSync, zipSync } from 'fflate';
import { XMLParser, XMLValidator } from 'fast-xml-parser';
import { invalid, limit, unsupported } from './errors.js';

export type XmlNode = Record<string, unknown>;
export type XlsxParts = Record<string, Uint8Array>;
export const NS = {
  sheet: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  rels: 'http://schemas.openxmlformats.org/package/2006/relationships',
  documentRels: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  drawing: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
  rich: 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata',
  rich2: 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2',
  richRel: 'http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel',
  types: 'http://schemas.openxmlformats.org/package/2006/content-types',
} as const;

const MAX_ZIP_BYTES = 25 * 1024 * 1024;
const MAX_ENTRY_BYTES = 32 * 1024 * 1024;
const MAX_EXPANDED_BYTES = 128 * 1024 * 1024;
const MAX_ENTRIES = 4000;

/** Check the central directory before asking a decompressor to allocate buffers. */
export function openPackage(bytes: Uint8Array): XlsxParts {
  if (bytes.length > MAX_ZIP_BYTES) limit('XLSX files are limited to 25 MiB in this prototype.');
  if (bytes.length < 22) invalid('The file is not an XLSX ZIP package.');
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50 && i + 22 + view.getUint16(i + 20, true) === bytes.length) { end = i; break; }
  }
  if (end < 0) invalid('The XLSX ZIP directory is missing.');
  if (view.getUint16(end + 4, true) || view.getUint16(end + 6, true)) unsupported('Split ZIP packages are not supported.');
  const entries = view.getUint16(end + 10, true);
  const directorySize = view.getUint32(end + 12, true);
  const directoryOffset = view.getUint32(end + 16, true);
  if (entries === 65535 || directorySize === 0xffffffff || directoryOffset === 0xffffffff) unsupported('ZIP64 XLSX packages are not supported in this prototype.');
  if (entries > MAX_ENTRIES) limit('The XLSX package contains too many parts.');
  if (directoryOffset + directorySize > end) invalid('The XLSX ZIP directory is outside the package.');
  if (view.getUint16(end + 8, true) !== entries) unsupported('Split ZIP packages are not supported.');
  const expected = new Map<string, { size: number; compressed: number; compression: number; crc: number }>();
  const localRanges: [number, number][] = [];
  let offset = directoryOffset;
  let expanded = 0;
  for (let i = 0; i < entries; i++) {
    if (offset + 46 > bytes.length || view.getUint32(offset, true) !== 0x02014b50) invalid('The XLSX ZIP directory is malformed.');
    const flags = view.getUint16(offset + 8, true);
    const compression = view.getUint16(offset + 10, true);
    const compressed = view.getUint32(offset + 20, true);
    const size = view.getUint32(offset + 24, true);
    const nameLength = view.getUint16(offset + 28, true);
    const extraLength = view.getUint16(offset + 30, true);
    const commentLength = view.getUint16(offset + 32, true);
    const next = offset + 46 + nameLength + extraLength + commentLength;
    if (next > directoryOffset + directorySize) invalid('The XLSX ZIP directory entry is truncated.');
    if (flags & 1) unsupported('Encrypted XLSX packages are not supported.');
    if (![0, 8].includes(compression)) unsupported('The XLSX package uses an unsupported compression method.');
    let name: string;
    try { name = new TextDecoder('utf-8', { fatal: true }).decode(bytes.subarray(offset + 46, offset + 46 + nameLength)); }
    catch { invalid('The XLSX ZIP part name is not valid UTF-8.'); }
    if (!name || name.includes('\\') || name.startsWith('/') || name.includes(':') || name.split('/').some(p => p === '..' || p === '.') || name.includes('\0')) invalid('The XLSX package contains an unsafe part path.');
    if (expected.has(name)) invalid('The XLSX package contains duplicate part paths.');
    const local = view.getUint32(offset + 42, true);
    if (size === 0xffffffff || compressed === 0xffffffff || local === 0xffffffff) unsupported('ZIP64 parts are not supported.');
    if (local + 30 > directoryOffset || view.getUint32(local, true) !== 0x04034b50
      || view.getUint16(local + 6, true) !== flags || view.getUint16(local + 8, true) !== compression) invalid('An XLSX local ZIP header disagrees with its directory.');
    const localNameLength = view.getUint16(local + 26, true), localExtraLength = view.getUint16(local + 28, true);
    const dataStart = local + 30 + localNameLength + localExtraLength;
    if (dataStart + compressed > directoryOffset || localNameLength !== nameLength
      || bytes.subarray(local + 30, local + 30 + localNameLength).some((byte, index) => byte !== bytes[offset + 46 + index])) invalid('An XLSX local ZIP part is truncated or has a different name.');
    if (!(flags & 8) && (view.getUint32(local + 18, true) !== compressed || view.getUint32(local + 22, true) !== size)) invalid('The XLSX ZIP part sizes disagree.');
    localRanges.push([local, dataStart + compressed]);
    if (size > MAX_ENTRY_BYTES || expanded + size > MAX_EXPANDED_BYTES) limit('The expanded XLSX package exceeds the size limit.');
    expanded += size;
    expected.set(name, { size, compressed, compression, crc: view.getUint32(offset + 16, true) });
    offset = next;
  }
  if (offset !== directoryOffset + directorySize) invalid('The XLSX ZIP directory has an invalid size.');
  localRanges.sort((a, b) => a[0] - b[0]);
  if (localRanges.some((range, index) => index > 0 && localRanges[index - 1]![1] > range[0])) invalid('The XLSX ZIP parts overlap.');
  let parts: XlsxParts;
  try { parts = unzipSync(bytes, { filter: entry => {
    const metadata = expected.get(entry.name);
    if (!metadata || metadata.size !== entry.originalSize || metadata.compressed !== entry.size || metadata.compression !== entry.compression) invalid('ZIP decompressor metadata differs from the checked directory.');
    return true;
  } }); } catch { invalid('The XLSX package cannot be decompressed.'); }
  for (const [name, metadata] of expected) {
    const part = parts[name];
    if (!part || part.length !== metadata.size || crc32(part) !== metadata.crc) invalid('The XLSX package contains a damaged part.');
  }
  if (!parts['[Content_Types].xml'] || !parts['xl/workbook.xml']) invalid('The package is not a supported XLSX workbook.');
  return parts;
}

export function savePackage(parts: XlsxParts): Uint8Array {
  return zipSync(parts, { level: 6, mtime: new Date('2000-01-01T00:00:00Z') });
}

export function xmlBytes(text: string): Uint8Array { return new TextEncoder().encode(text); }
export function xmlText(bytes: Uint8Array): string {
  try {
    if (bytes[0] === 255 && bytes[1] === 254) return new TextDecoder('utf-16le', { fatal: true }).decode(bytes);
    if (bytes[0] === 254 && bytes[1] === 255) return new TextDecoder('utf-16be', { fatal: true }).decode(bytes);
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch { invalid('An XLSX XML part has an unsupported text encoding.'); }
}

const parser = new XMLParser({ ignoreAttributes: false, parseTagValue: false, parseAttributeValue: false, trimValues: false, processEntities: true });

export function parseXml(bytes: Uint8Array, rootName: string, namespace?: string): XmlNode {
  const text = xmlText(bytes);
  if (/<!\s*(?:DOCTYPE|ENTITY)\b/i.test(text)) invalid('DTD and entity declarations are not allowed in XLSX parts.');
  if (XMLValidator.validate(text) !== true) invalid('An XLSX XML part is malformed.');
  const raw = parser.parse(text) as XmlNode;
  const keys = Object.keys(raw).filter(key => !key.startsWith('?') && key !== '#text');
  if (keys.length !== 1 || localName(keys[0]!) !== rootName) invalid(`Expected an XLSX ${rootName} part.`);
  const root = object(raw[keys[0]!]);
  const prefix = keys[0]!.includes(':') ? keys[0]!.split(':')[0] : '';
  if (namespace && root[prefix ? `@_xmlns:${prefix}` : '@_xmlns'] !== namespace) unsupported(`The ${rootName} namespace is not supported.`);
  return stripNamespaces(root);
}

function stripNamespaces(node: XmlNode): XmlNode {
  const result: XmlNode = Object.create(null) as XmlNode;
  for (const [key, value] of Object.entries(node)) {
    if (key === '@_xmlns' || key.startsWith('@_xmlns:')) continue;
    const normalized = key.startsWith('@_') ? '@_' + localName(key.slice(2)) : localName(key);
    if (Object.hasOwn(result, normalized)) invalid('An XLSX XML part contains ambiguous namespace aliases.');
    result[normalized] = Array.isArray(value) ? value.map(v => typeof v === 'object' && v !== null ? stripNamespaces(v as XmlNode) : v)
      : typeof value === 'object' && value !== null ? stripNamespaces(value as XmlNode) : value;
  }
  return result;
}

function localName(name: string): string { return name.includes(':') ? name.slice(name.indexOf(':') + 1) : name; }
export function object(value: unknown): XmlNode { return value !== null && typeof value === 'object' && !Array.isArray(value) ? value as XmlNode : {}; }
export function nodes(value: unknown): XmlNode[] { return (value === undefined ? [] : Array.isArray(value) ? value : [value]).map(object); }
export function textValue(value: unknown): string { return typeof value === 'string' ? value : typeof value === 'number' ? String(value) : String(object(value)['#text'] ?? ''); }
export function attribute(node: XmlNode, name: string): string { const value = node['@_' + name]; return typeof value === 'string' || typeof value === 'number' ? String(value) : ''; }
export function integer(value: unknown, label: string, max = 1_048_576): number {
  const text = String(value ?? '');
  if (!/^(?:0|[1-9]\d*)$/.test(text) || Number(text) > max) invalid(`Invalid ${label} in XLSX metadata.`);
  return Number(text);
}
export function escapeXml(value: string): string { return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;'); }

export interface Relationship { id: string; type: string; target: string; external: boolean }
export function relationships(parts: XlsxParts, source: string): Map<string, Relationship> {
  const slash = source.lastIndexOf('/');
  const name = `${source.slice(0, slash + 1)}_rels/${source.slice(slash + 1)}.rels`;
  const result = new Map<string, Relationship>();
  if (!parts[name]) return result;
  const root = parseXml(parts[name]!, 'Relationships', NS.rels);
  for (const node of nodes(root.Relationship)) {
    const id = attribute(node, 'Id');
    if (!id || result.has(id)) invalid('Duplicate or missing XLSX relationship ID.');
    const external = attribute(node, 'TargetMode') === 'External';
    result.set(id, { id, type: attribute(node, 'Type'), target: external ? attribute(node, 'Target') : resolvePart(source, attribute(node, 'Target')), external });
  }
  return result;
}

export function resolvePart(source: string, target: string): string {
  let decoded: string;
  try { decoded = decodeURIComponent(target); } catch { invalid('An XLSX relationship has an invalid target.'); }
  if (!decoded || /[\\:\u0000-\u001f?#]/.test(decoded) || decoded.startsWith('//')) invalid('An XLSX relationship has an unsafe target.');
  const base = decoded.startsWith('/') ? [] : source.split('/').slice(0, -1);
  for (const part of decoded.replace(/^\//, '').split('/')) {
    if (part === '..') { if (!base.length) invalid('An XLSX relationship leaves the package.'); base.pop(); }
    else if (part && part !== '.') base.push(part);
  }
  return base.join('/');
}

function crc32(bytes: Uint8Array): number {
  let value = 0xffffffff;
  for (const byte of bytes) {
    value ^= byte;
    for (let bit = 0; bit < 8; bit++) value = (value >>> 1) ^ ((value & 1) ? 0xedb88320 : 0);
  }
  return (value ^ 0xffffffff) >>> 0;
}
