import { unzipSync, zipSync } from 'fflate';
import { XMLParser, XMLValidator } from 'fast-xml-parser';

export class OfficeConversionError extends Error {
  constructor(readonly status: number, readonly code: string, message: string) {
    super(message); this.name = 'OfficeConversionError';
  }
}
export const OFFICE_LIMITS = { archiveBytes: 25 * 1024 * 1024, entryBytes: 16 * 1024 * 1024,
  expandedBytes: 64 * 1024 * 1024, parts: 2000, xmlBytes: 8 * 1024 * 1024,
  text: 500_000, paragraphs: 10_000, tables: 100, tableCells: 10_000, images: 100 } as const;
export const OFFICE_NS = { word: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  rels: 'http://schemas.openxmlformats.org/package/2006/relationships',
  documentRels: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  types: 'http://schemas.openxmlformats.org/package/2006/content-types',
  drawing: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  wordDrawing: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  picture: 'http://schemas.openxmlformats.org/drawingml/2006/picture' } as const;
export const OFFICE_XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
export type OfficeParts = Record<string, Uint8Array>;
export interface OfficeXmlNode { name: string; namespace: string; attributes: Record<string, string>;
  attributeNamespaces: Record<string, string>; children: (OfficeXmlNode | string)[] }
export interface OfficeRelationship { id: string; type: string; target: string; external: boolean }
export function invalidOffice(message: string): never { throw new OfficeConversionError(400, 'INVALID_OFFICE', message); }
export function unsupportedOffice(message: string): never { throw new OfficeConversionError(422, 'UNSUPPORTED_OFFICE', message); }
export function officeLimit(message: string): never { throw new OfficeConversionError(413, 'OFFICE_LIMIT', message); }
export function officeXmlBytes(text: string): Uint8Array { return new TextEncoder().encode(text); }
export function escapeOfficeXml(value: string): string {
  if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(value)) unsupportedOffice('A text value contains unsupported XML control characters.');
  return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;').replaceAll("'", '&apos;');
}

const crcTable = Uint32Array.from({ length: 256 }, (_, index) => {
  let value = index; for (let bit = 0; bit < 8; bit++) value = value >>> 1 ^ (value & 1 ? 0xedb88320 : 0); return value >>> 0;
});
function crc32(bytes: Uint8Array): number {
  let value = 0xffffffff; for (const byte of bytes) value = value >>> 8 ^ crcTable[(value ^ byte) & 255]!;
  return (value ^ 0xffffffff) >>> 0;
}

/** Inspect allocation sizes, paths, duplicate entries and local headers before inflating. */
export function openOfficePackage(bytes: Uint8Array, kind: 'docx' | 'pptx'): OfficeParts {
  if (bytes.length > OFFICE_LIMITS.archiveBytes) officeLimit('Office uploads are limited to 25 MiB.');
  if (bytes.length < 22) invalidOffice('The file is not an OOXML ZIP package.');
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50 && i + 22 + view.getUint16(i + 20, true) === bytes.length) { end = i; break; }
  }
  if (end < 0) invalidOffice('The OOXML ZIP directory is missing.');
  const entries = view.getUint16(end + 10, true), directorySize = view.getUint32(end + 12, true), directory = view.getUint32(end + 16, true);
  if (view.getUint16(end + 4, true) || view.getUint16(end + 6, true) || view.getUint16(end + 8, true) !== entries) unsupportedOffice('Split ZIP packages are unsupported.');
  if (entries === 65535 || directorySize === 0xffffffff || directory === 0xffffffff) unsupportedOffice('ZIP64 Office packages are unsupported.');
  if (entries > OFFICE_LIMITS.parts) officeLimit('The Office package contains too many parts.');
  if (directory + directorySize > end) invalidOffice('The Office ZIP directory is outside the package.');
  const expected = new Map<string, { size: number; compressed: number; compression: number; crc: number }>();
  const ranges: [number, number][] = []; let offset = directory, expanded = 0;
  for (let i = 0; i < entries; i++) {
    if (offset + 46 > directory + directorySize || view.getUint32(offset, true) !== 0x02014b50) invalidOffice('The Office ZIP directory is malformed.');
    const flags = view.getUint16(offset + 8, true), compression = view.getUint16(offset + 10, true), compressed = view.getUint32(offset + 20, true), size = view.getUint32(offset + 24, true);
    const nameLength = view.getUint16(offset + 28, true), extraLength = view.getUint16(offset + 30, true), commentLength = view.getUint16(offset + 32, true);
    const next = offset + 46 + nameLength + extraLength + commentLength;
    if (next > directory + directorySize) invalidOffice('An Office ZIP directory entry is truncated.');
    if (flags & 1) unsupportedOffice('Encrypted Office packages are unsupported.');
    if (![0, 8].includes(compression)) unsupportedOffice('Unsupported Office ZIP compression method.');
    let name: string;
    try { name = new TextDecoder('utf-8', { fatal: true }).decode(bytes.subarray(offset + 46, offset + 46 + nameLength)); }
    catch { invalidOffice('An Office part name is not UTF-8.'); }
    if (!name || /[\\:\u0000-\u001f]/u.test(name) || name.startsWith('/') || name.split('/').some(part => part === '.' || part === '..')) invalidOffice('An Office part path is unsafe.');
    if (expected.has(name)) invalidOffice('The Office package has duplicate part paths.');
    const local = view.getUint32(offset + 42, true);
    if ([size, compressed, local].includes(0xffffffff)) unsupportedOffice('ZIP64 Office parts are unsupported.');
    if (local + 30 > directory || view.getUint32(local, true) !== 0x04034b50 || view.getUint16(local + 6, true) !== flags || view.getUint16(local + 8, true) !== compression) invalidOffice('A ZIP local header disagrees with its directory.');
    const localNameLength = view.getUint16(local + 26, true), dataStart = local + 30 + localNameLength + view.getUint16(local + 28, true);
    if (localNameLength !== nameLength || dataStart + compressed > directory
      || bytes.subarray(local + 30, local + 30 + localNameLength).some((byte, index) => byte !== bytes[offset + 46 + index])) invalidOffice('A ZIP local part has an invalid path or size.');
    if (!(flags & 8) && (view.getUint32(local + 18, true) !== compressed || view.getUint32(local + 22, true) !== size)) invalidOffice('ZIP part sizes disagree.');
    if (size > OFFICE_LIMITS.entryBytes || expanded + size > OFFICE_LIMITS.expandedBytes) officeLimit('The expanded Office package exceeds its size limit.');
    expanded += size; ranges.push([local, dataStart + compressed]);
    expected.set(name, { size, compressed, compression, crc: view.getUint32(offset + 16, true) }); offset = next;
  }
  if (offset !== directory + directorySize) invalidOffice('The Office ZIP directory has an invalid size.');
  ranges.sort((a, b) => a[0] - b[0]);
  if (ranges.some((range, index) => index > 0 && ranges[index - 1]![1] > range[0])) invalidOffice('Office ZIP parts overlap.');
  let parts: OfficeParts;
  try { parts = unzipSync(bytes, { filter: entry => {
    const metadata = expected.get(entry.name);
    if (!metadata || metadata.size !== entry.originalSize || metadata.compressed !== entry.size || metadata.compression !== entry.compression) invalidOffice('Office decompressor metadata differs from the checked directory.');
    return true;
  } }); } catch (error) { if (error instanceof OfficeConversionError) throw error; invalidOffice('The Office package cannot be decompressed.'); }
  for (const [name, metadata] of expected) if (!parts[name] || parts[name]!.length !== metadata.size || crc32(parts[name]!) !== metadata.crc) invalidOffice('The Office package contains a damaged part.');
  if (!parts['[Content_Types].xml'] || !parts[kind === 'docx' ? 'word/document.xml' : 'ppt/presentation.xml']) invalidOffice(`The package is not a supported ${kind.toUpperCase()} document.`);
  return parts;
}

export function saveOfficePackage(parts: OfficeParts): Uint8Array {
  if (Object.keys(parts).length > OFFICE_LIMITS.parts || Object.values(parts).reduce((sum, part) => sum + part.length, 0) > OFFICE_LIMITS.expandedBytes) officeLimit('The exported Office package exceeds its size limit.');
  const result = zipSync(parts, { level: 6, mtime: new Date('2000-01-01T00:00:00Z') });
  if (result.length > OFFICE_LIMITS.archiveBytes) officeLimit('The exported Office archive exceeds 25 MiB.');
  return result;
}

const orderedParser = new XMLParser({ preserveOrder: true, ignoreAttributes: false, parseTagValue: false,
  parseAttributeValue: false, trimValues: false, processEntities: true });

/** Keep element/text order: Word permits mixed text, tabs, breaks and drawings in one run. */
export function parseOfficeXml(bytes: Uint8Array, rootName?: string, namespace?: string): OfficeXmlNode {
  if (bytes.length > OFFICE_LIMITS.xmlBytes) officeLimit('An Office XML part exceeds 8 MiB.');
  let text: string;
  try { text = new TextDecoder(bytes[0] === 255 && bytes[1] === 254 ? 'utf-16le' : bytes[0] === 254 && bytes[1] === 255 ? 'utf-16be' : 'utf-8', { fatal: true }).decode(bytes); }
  catch { invalidOffice('An Office XML part has invalid text encoding.'); }
  if (/<!\s*(?:DOCTYPE|ENTITY)\b/iu.test(text)) invalidOffice('DTD and entity declarations are not allowed in Office XML.');
  try { if (XMLValidator.validate(text) !== true) invalidOffice('An Office XML part is malformed.'); }
  catch (error) { if (error instanceof OfficeConversionError) throw error; invalidOffice('An Office XML part is malformed.'); }
  type Raw = Record<string, unknown>;
  let count = 0;
  function normalize(raw: Raw, inherited: Record<string, string>, depth = 0): OfficeXmlNode | string | null {
    if (++count > 100000 || depth > 128) officeLimit('The Office XML tree is too complex.');
    if (Object.hasOwn(raw, '#text')) return String(raw['#text']);
    const keys = Object.keys(raw).filter(key => key !== ':@' && !key.startsWith('?'));
    if (!keys.length) return null;
    if (keys.length !== 1) invalidOffice('An Office XML node is ambiguous.');
    const tag = keys[0]!, attributes = raw[':@'] as Record<string, unknown> | undefined;
    const namespaces = { ...inherited };
    for (const [name, value] of Object.entries(attributes ?? {})) {
      if (name === '@_xmlns') namespaces[''] = String(value);
      else if (name.startsWith('@_xmlns:')) namespaces[name.slice(8)] = String(value);
    }
    const prefix = tag.includes(':') ? tag.split(':')[0]! : '';
    if (prefix && !namespaces[prefix]) invalidOffice('An Office XML namespace prefix is undeclared.');
    const node: OfficeXmlNode = { name: tag.split(':').at(-1)!, namespace: namespaces[prefix] ?? '',
      attributes: Object.create(null), attributeNamespaces: Object.create(null), children: [] };
    const expandedAttributes = new Set<string>();
    for (const [key, value] of Object.entries(attributes ?? {})) {
      if (key === '@_xmlns' || key.startsWith('@_xmlns:')) continue;
      const qualified = key.slice(2), name = qualified.split(':').at(-1)!, attributePrefix = qualified.includes(':') ? qualified.split(':')[0]! : '';
      if (attributePrefix && !namespaces[attributePrefix]) invalidOffice('An Office XML attribute namespace is undeclared.');
      const uri = attributePrefix ? namespaces[attributePrefix]! : '', expanded = `${uri}\u0000${name}`;
      if (expandedAttributes.has(expanded)) invalidOffice('An Office XML node has duplicate expanded attributes.');
      expandedAttributes.add(expanded);
      // id and r:id are distinct legal attributes, common on PPTX slide IDs.
      node.attributes[qualified] = String(value); node.attributeNamespaces[qualified] = uri;
    }
    if (!Array.isArray(raw[tag])) invalidOffice('An Office XML element is malformed.');
    for (const child of raw[tag] as Raw[]) { const normalized = normalize(child, namespaces, depth + 1); if (normalized !== null) node.children.push(normalized); }
    return node;
  }
  let parsed: Raw[];
  try { parsed = orderedParser.parse(text) as Raw[]; }
  catch (error) {
    if (error instanceof Error && /nest|depth|limit/iu.test(error.message)) officeLimit('The Office XML tree is too complex.');
    invalidOffice('An Office XML part cannot be parsed.');
  }
  const roots = parsed.map(raw => normalize(raw, { xml: 'http://www.w3.org/XML/1998/namespace' }))
    .filter((value): value is OfficeXmlNode => value !== null && typeof value !== 'string');
  if (roots.length !== 1 || rootName !== undefined && roots[0]!.name !== rootName) invalidOffice(`Expected a single Office ${rootName ?? 'root'} XML part.`);
  const root = roots[0]!;
  if (namespace && root.namespace !== namespace) unsupportedOffice(`The ${rootName} namespace is unsupported.`);
  return root;
}
export function officeChildren(node: OfficeXmlNode, name?: string, namespace?: string): OfficeXmlNode[] {
  return node.children.filter((child): child is OfficeXmlNode => typeof child !== 'string'
    && (name === undefined || child.name === name) && (namespace === undefined || child.namespace === namespace));
}
export function officeChild(node: OfficeXmlNode, name: string, namespace?: string): OfficeXmlNode | undefined { return officeChildren(node, name, namespace)[0]; }
export function officeAttribute(node: OfficeXmlNode | undefined, name: string, namespace?: string): string {
  if (!node) return '';
  if (namespace === undefined) return node.attributeNamespaces[name] === '' ? node.attributes[name] ?? '' : '';
  const qualified = Object.keys(node.attributes).find(key => key.split(':').at(-1) === name && node.attributeNamespaces[key] === namespace);
  return qualified === undefined ? '' : node.attributes[qualified] ?? '';
}
export function officeText(node: OfficeXmlNode): string { return node.children.map(child => typeof child === 'string' ? child : officeText(child)).join(''); }

export function resolveOfficePart(source: string, target: string): string {
  let decoded: string; try { decoded = decodeURIComponent(target); } catch { invalidOffice('An Office relationship has an invalid target.'); }
  if (!decoded || /[\\:\u0000-\u001f?#]/u.test(decoded) || decoded.startsWith('//')) invalidOffice('An Office relationship target is unsafe.');
  const base = decoded.startsWith('/') ? [] : source.split('/').slice(0, -1);
  for (const segment of decoded.replace(/^\//u, '').split('/')) {
    if (segment === '..') { if (!base.length) invalidOffice('An Office relationship leaves the package.'); base.pop(); }
    else if (segment && segment !== '.') base.push(segment);
  }
  return base.join('/');
}
export function officeRelationships(parts: OfficeParts, source: string): Map<string, OfficeRelationship> {
  const slash = source.lastIndexOf('/'), path = `${source.slice(0, slash + 1)}_rels/${source.slice(slash + 1)}.rels`;
  const result = new Map<string, OfficeRelationship>(); if (!parts[path]) return result;
  const root = parseOfficeXml(parts[path]!, 'Relationships', OFFICE_NS.rels);
  for (const relation of officeChildren(root)) {
    if (relation.name !== 'Relationship' || relation.namespace !== OFFICE_NS.rels) invalidOffice('An Office relationship element is invalid.');
    const id = officeAttribute(relation, 'Id'), type = officeAttribute(relation, 'Type'), mode = officeAttribute(relation, 'TargetMode');
    if (!id || result.has(id) || !type || mode && mode !== 'External') invalidOffice('An Office relationship identity/mode is invalid.');
    const external = mode === 'External', target = officeAttribute(relation, 'Target');
    result.set(id, { id, type, target: external ? target : resolveOfficePart(source, target), external });
  }
  return result;
}

export function safeOfficeHyperlink(value: string): string {
  try {
    const url = new URL(value);
    if (!['http:', 'https:', 'mailto:'].includes(url.protocol) || url.username || url.password
      || /[\\\u0000-\u001f\u007f]/u.test(value)) throw new Error();
    return value;
  } catch { unsupportedOffice('An Office hyperlink uses an unsafe or unsupported URL.'); }
}

/** Browser PPTX parsers still require a server-side package/relationship gate. */
export function validatePptx(bytes: Uint8Array): void {
  const parts = openOfficePackage(bytes, 'pptx');
  const types = parseOfficeXml(parts['[Content_Types].xml']!, 'Types', OFFICE_NS.types);
  const main = officeChildren(types, 'Override', OFFICE_NS.types).find(node => officeAttribute(node, 'PartName') === '/ppt/presentation.xml');
  if (!main || officeAttribute(main, 'ContentType') !== 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml') unsupportedOffice('Only a normal PPTX presentation is supported.');
  const rootRelation = [...officeRelationships(parts, '').values()].find(relation => relation.type === `${OFFICE_NS.documentRels}/officeDocument`);
  if (!rootRelation || rootRelation.external || rootRelation.target !== 'ppt/presentation.xml') invalidOffice('The PPTX office-document relationship is missing or invalid.');
  parseOfficeXml(parts['ppt/presentation.xml']!, 'presentation', 'http://schemas.openxmlformats.org/presentationml/2006/main');
  for (const node of officeChildren(types)) {
    if (/macroEnabled|vbaProject|oleObject|activeX|video\/|audio\//iu.test(officeAttribute(node, 'ContentType'))) unsupportedOffice('Macros, OLE, ActiveX, video and audio are not supported in this PPTX editor.');
  }
  for (const [path, value] of Object.entries(parts)) {
    // printerSettings/*.bin is ordinary non-rendered PowerPoint metadata.
    if (/(?:^|\/)(?:embeddings|activeX|ctrlProps)\/|vbaProject|\.(?:mp[34]|m4[av]|wav|ogg|webm|avi|mov|wmv|wma)$|(?:^|\/)media\/.*\.bin$/iu.test(path)) unsupportedOffice('Embedded objects, macros, video and audio are not supported in PPTX.');
    if (path.endsWith('.xml') || path.endsWith('.rels')) {
      const root = parseOfficeXml(value);
      const visit = (node: OfficeXmlNode): void => {
        if (['oleObj', 'control', 'audio', 'video', 'audioFile', 'videoFile', 'wavAudioFile'].includes(node.name)) unsupportedOffice('This PPTX contains an unsupported embedded/media object.');
        for (const child of officeChildren(node)) visit(child);
      };
      visit(root);
    }
    if (path.endsWith('.rels')) {
      const source = path === '_rels/.rels' ? '' : path.replace(/(^|\/)_rels\//u, '$1').slice(0, -5);
      for (const relation of officeRelationships(parts, source).values()) {
        if (relation.external) {
          if (relation.type !== `${OFFICE_NS.documentRels}/hyperlink`) unsupportedOffice('PPTX resources must be embedded; linked resources are unsupported.');
          safeOfficeHyperlink(relation.target);
        } else if (!parts[relation.target]) invalidOffice('A PPTX relationship refers to a missing package part.');
        if (/\/(?:oleObject|control|vbaProject|video|audio|media)$/iu.test(relation.type)) unsupportedOffice('This PPTX contains unsupported embedded/media relationships.');
      }
    }
  }
}
