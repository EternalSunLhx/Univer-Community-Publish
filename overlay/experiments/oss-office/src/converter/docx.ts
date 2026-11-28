import type { NativeOfficeModel } from '../shared/office-model.js';
import { inspectImage } from './images.js';
import { OFFICE_LIMITS, OFFICE_NS as NS, OFFICE_XML_HEADER as HEADER, OfficeConversionError,
  escapeOfficeXml as escape, invalidOffice, officeAttribute as attr, officeChild as child,
  officeChildren as children, officeLimit, officeRelationships, officeText, officeXmlBytes as xml,
  openOfficePackage, parseOfficeXml, safeOfficeHyperlink, saveOfficePackage, unsupportedOffice,
  type OfficeParts, type OfficeRelationship, type OfficeXmlNode as Node } from './office-package.js';

// These plain JSON structures use the public Univer 1.6 document data model. The
// server does not import the browser SDK (or an exchange/commercial package).
type Obj = Record<string, any>;
const W = NS.word, R = NS.documentRels;
const T = { paragraph: '\r', section: '\n', table: '\x1a', row: '\x1b', cell: '\x1c',
  cellEnd: '\x1d', rowEnd: '\x0e', tableEnd: '\x0f', image: '\b' } as const;
const word = (node: Node | undefined, name: string): Node | undefined => node && child(node, name, W);
const words = (node: Node, name?: string): Node[] => children(node, name, W);
const value = (node: Node | undefined, fallback = ''): string => attr(node, 'val', W) || fallback;
const bool = (node: Node): number => ['0', 'false', 'off'].includes(value(node)) ? 0 : 1;
const unit = (v: number): Obj => ({ v });
const clean = (o: Obj): Obj => Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined));
function number(input: string, fallback: number, min = -100000, max = 100000): number {
  if (!input) return fallback;
  const result = Number(input); if (!Number.isFinite(result) || result < min || result > max) invalidOffice('An Office size or coordinate is invalid.');
  return result;
}
function integer(input: string, fallback: number, min = 0, max = 10000): number {
  const result = number(input, fallback, min, max); if (!Number.isInteger(result)) invalidOffice('An Office integer is invalid.'); return result;
}
function all(node: Node): Node[] { return [node, ...children(node).flatMap(all)]; }
function checkedImage(bytes: Uint8Array): ReturnType<typeof inspectImage> {
  try { return inspectImage(bytes); } catch (error) {
    if (error instanceof Error) unsupportedOffice(`Unsupported document image: ${error.message}`);
    invalidOffice('The document image is invalid.');
  }
}
function relationship(rels: Map<string, OfficeRelationship>, id: string, type: string): OfficeRelationship {
  const relation = rels.get(id);
  if (!relation || relation.type !== `${R}/${type}`) invalidOffice(`A document ${type} relationship is missing or invalid.`);
  return relation;
}
function only(node: Node | undefined, allowed: string[], label: string): void {
  if (!node) return;
  for (const entry of children(node)) if (entry.namespace !== W || !allowed.includes(entry.name)) unsupportedOffice(`${label} property ${entry.name} is not supported yet.`);
}

export interface DocxImportOptions {
  documentId: string; title: string;
  writeAsset: (bytes: Uint8Array, info: { mimeType: string }) => Promise<{ assetId: string; url: string }>;
}
export interface DocxExportOptions { readAsset: (assetId: string) => Promise<Uint8Array> }

interface Theme { colors: Record<string, string>; major: string; minor: string; majorEast: string; minorEast: string }
function readTheme(parts: OfficeParts, rels: Map<string, OfficeRelationship>): Theme {
  const theme: Theme = { colors: {}, major: 'Cambria', minor: 'Calibri', majorEast: '', minorEast: '' };
  const target = [...rels.values()].find(r => r.type === `${R}/theme`);
  if (!target || target.external) return theme;
  const root = parseOfficeXml(parts[target.target]!, 'theme', NS.drawing);
  const scheme = all(root).find(n => n.name === 'clrScheme' && n.namespace === NS.drawing);
  for (const entry of scheme ? children(scheme) : []) {
    const color = children(entry)[0]; const raw = color && (attr(color, 'val') || attr(color, 'lastClr'));
    if (raw && /^[0-9a-f]{6}$/iu.test(raw)) theme.colors[entry.name] = `#${raw.toUpperCase()}`;
  }
  for (const side of ['major', 'minor'] as const) {
    const font = all(root).find(n => n.name === `${side}Font` && n.namespace === NS.drawing);
    if (font) {
      theme[side] = attr(child(font, 'latin', NS.drawing), 'typeface') || theme[side];
      theme[`${side}East`] = attr(child(font, 'ea', NS.drawing), 'typeface');
    }
  }
  return theme;
}
const colorAliases: Record<string, string> = { text1: 'dk1', text2: 'dk2', background1: 'lt1', background2: 'lt2' };
function color(node: Node | undefined, theme: Theme, key = 'val'): Obj | undefined {
  if (!node) return undefined;
  const raw = attr(node, key, W), name = attr(node, 'themeColor', W);
  let result = /^[0-9a-f]{6}$/iu.test(raw) ? `#${raw.toUpperCase()}` : name ? theme.colors[colorAliases[name] ?? name] : undefined;
  if (!result && raw && raw !== 'auto' && raw !== 'none') unsupportedOffice('An unsupported Word color was found.');
  if (result && (attr(node, 'themeTint', W) || attr(node, 'themeShade', W))) {
    const tint = attr(node, 'themeTint', W), shade = attr(node, 'themeShade', W);
    if (tint && !/^[0-9a-f]{2}$/iu.test(tint) || shade && !/^[0-9a-f]{2}$/iu.test(shade)) invalidOffice('A theme color transform is invalid.');
    const channels = result.slice(1).match(/../gu)!.map(channel => parseInt(channel, 16));
    result = '#' + channels.map(c => Math.round(tint ? c + (255 - c) * parseInt(tint, 16) / 255 : c * parseInt(shade, 16) / 255).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  return result ? { rgb: result } : undefined;
}
const highlights: Record<string, string> = { yellow: '#FFFF00', green: '#00FF00', cyan: '#00FFFF', magenta: '#FF00FF', blue: '#0000FF', red: '#FF0000', darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080', lightGray: '#C0C0C0', black: '#000000', white: '#FFFFFF' };
function runStyle(node: Node | undefined, theme: Theme): Obj {
  if (!node) return {};
  only(node, ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'u', 'strike', 'color', 'highlight', 'shd', 'sz', 'szCs', 'vertAlign', 'lang', 'kern', 'spacing', 'position', 'caps', 'smallCaps', 'vanish', 'noProof', 'snapToGrid'], 'Run');
  const result: Obj = {};
  const fonts = word(node, 'rFonts');
  if (fonts) {
    const latin = attr(fonts, 'ascii', W) || attr(fonts, 'hAnsi', W), east = attr(fonts, 'eastAsia', W);
    const latinTheme = attr(fonts, 'asciiTheme', W) || attr(fonts, 'hAnsiTheme', W), eastTheme = attr(fonts, 'eastAsiaTheme', W);
    result.ff = latin || (latinTheme.startsWith('major') ? theme.major : latinTheme ? theme.minor : undefined);
    result.eastAsiaFontFamily = east || (eastTheme.startsWith('major') ? theme.majorEast : eastTheme ? theme.minorEast : undefined) || undefined;
    const cs = attr(fonts, 'cs', W); if (cs && cs !== latin && cs !== east) unsupportedOffice('A separate complex-script font is not supported yet.');
  }
  for (const [source, dest] of [['b', 'bl'], ['i', 'it']] as const) { const n = word(node, source); if (n) result[dest] = bool(n); }
  for (const [source, dest] of [['caps', 'caps'], ['smallCaps', 'smallCaps'], ['vanish', 'hidden']] as const) { const n = word(node, source); if (n) result[dest] = Boolean(bool(n)); }
  const size = word(node, 'sz'); if (size) result.fs = number(value(size), 22, 2, 800) / 2;
  const under = word(node, 'u'); if (under) {
    const style = value(under, 'single'); if (!['single', 'none', 'double'].includes(style)) unsupportedOffice('This underline style is unsupported.');
    result.ul = { s: style === 'none' ? 0 : 1, t: style === 'double' ? 1 : 0, ...color(under, theme, 'color') && { cl: color(under, theme, 'color') } };
  }
  const strike = word(node, 'strike'); if (strike) result.st = { s: bool(strike) };
  const colorNode = word(node, 'color'), cl = color(colorNode, theme); if (cl) result.cl = cl; else if (value(colorNode) === 'auto') result.cl = { rgb: '#000000' };
  const shading = word(node, 'shd'); if (shading) {
    if (!['', 'clear', 'nil'].includes(value(shading))) unsupportedOffice('Patterned text shading is unsupported.');
    const fill = color(shading, theme, 'fill'); if (fill) result.bg = fill;
  }
  const highlight = word(node, 'highlight'); if (highlight && value(highlight) !== 'none') {
    const raw = highlights[value(highlight)]; if (!raw) unsupportedOffice('A highlight color is unsupported.'); result.bg = { rgb: raw };
  } else if (highlight) result.bg = null;
  const vert = word(node, 'vertAlign'); if (vert) {
    const val = value(vert); if (!['baseline', 'superscript', 'subscript'].includes(val)) unsupportedOffice('A text baseline is unsupported.');
    result.va = val === 'superscript' ? 3 : val === 'subscript' ? 2 : 1;
  }
  const lang = word(node, 'lang'); if (lang) { result.lang = value(lang) || undefined; result.altLang = attr(lang, 'eastAsia', W) || undefined; result.bidiLang = attr(lang, 'bidi', W) || undefined; }
  for (const [source, dest, divisor] of [['kern', 'kerning', 2], ['spacing', 'sc', 20], ['position', 'pos', 2]] as const) {
    const n = word(node, source); if (n) result[dest] = number(value(n), 0) / divisor;
  }
  return clean(result);
}
function paragraphStyle(node: Node | undefined, theme: Theme): Obj {
  if (!node) return {};
  only(node, ['pStyle', 'rPr', 'numPr', 'jc', 'spacing', 'ind', 'keepNext', 'keepLines', 'pageBreakBefore', 'widowControl', 'contextualSpacing', 'outlineLvl', 'snapToGrid', 'suppressAutoHyphens', 'tabs'], 'Paragraph');
  const result: Obj = {};
  const jc = value(word(node, 'jc'));
  if (jc) {
    const align: Record<string, number> = { left: 1, start: 1, center: 2, right: 3, end: 3, both: 4, distribute: 6 };
    if (!align[jc]) unsupportedOffice('This paragraph alignment is unsupported.'); result.horizontalAlign = align[jc];
  }
  const spacing = word(node, 'spacing'); if (spacing) {
    for (const [source, dest] of [['before', 'spaceAbove'], ['after', 'spaceBelow']] as const) if (attr(spacing, source, W)) result[dest] = unit(number(attr(spacing, source, W), 0) / 15);
    const line = attr(spacing, 'line', W), rule = attr(spacing, 'lineRule', W) || 'auto';
    if (line) { result.lineSpacing = number(line, 240, 1) / (rule === 'auto' ? 240 : 15); result.spacingRule = rule === 'auto' ? 0 : rule === 'atLeast' ? 1 : rule === 'exact' ? 2 : unsupportedOffice('Unsupported line spacing rule.'); }
  }
  const indent = word(node, 'ind'); if (indent) for (const [source, dest] of [['left', 'indentStart'], ['start', 'indentStart'], ['right', 'indentEnd'], ['end', 'indentEnd'], ['firstLine', 'indentFirstLine'], ['hanging', 'hanging']] as const) {
    if (attr(indent, source, W)) result[dest] = unit(number(attr(indent, source, W), 0) / 15);
  }
  if (indent && Object.keys(indent.attributes).some(name => name.endsWith('Chars'))) unsupportedOffice('Character-based paragraph indentation is unsupported.');
  for (const [source, dest] of [['keepNext', 'keepNext'], ['keepLines', 'keepLines'], ['pageBreakBefore', 'pageBreakBefore'], ['widowControl', 'widowControl'], ['contextualSpacing', 'contextualSpacing'], ['snapToGrid', 'snapToGrid']] as const) {
    const n = word(node, source); if (n) result[dest] = bool(n);
  }
  const outline = word(node, 'outlineLvl'); if (outline) result.outlineLevel = integer(value(outline), 9, 0, 9);
  const tabs = word(node, 'tabs'); if (tabs && words(tabs, 'tab').length) result.tabStops = words(tabs, 'tab').map(tab => {
    const align = value(tab, 'left'), leader = attr(tab, 'leader', W) || 'none';
    const alignment: Record<string, number> = { left: 1, start: 1, num: 1, center: 2, right: 3, end: 3, clear: 1 };
    const leaders = ['none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'];
    if (!alignment[align] || !leaders.includes(leader)) unsupportedOffice('This paragraph tab alignment/leader is unsupported.');
    return { offset: number(attr(tab, 'pos', W), 0) / 15, alignment: alignment[align], leader: leaders.indexOf(leader) + 1, ...(align === 'clear' ? { clear: true } : {}) };
  });
  const rPr = word(node, 'rPr'); if (rPr) result.paragraphMarkTextStyle = runStyle(rPr, theme);
  return result;
}
interface StyleData { run: Obj; paragraph: Obj; number?: Node }
function readStyles(parts: OfficeParts, theme: Theme, rels: Map<string, OfficeRelationship>): { base: StyleData; resolve: (id: string) => StyleData } {
  const target = [...rels.values()].find(r => r.type === `${R}/styles`), definitions = new Map<string, Node>(), cache = new Map<string, StyleData>();
  let base: StyleData = { run: { ff: theme.minor, fs: 11 }, paragraph: {} }, defaultStyle = '';
  if (target) {
    const root = parseOfficeXml(parts[target.target]!, 'styles', W), defaults = word(root, 'docDefaults');
    base = { run: { ...base.run, ...runStyle(word(word(defaults, 'rPrDefault'), 'rPr'), theme) }, paragraph: paragraphStyle(word(word(defaults, 'pPrDefault'), 'pPr'), theme) };
    for (const definition of words(root, 'style')) {
      const id = attr(definition, 'styleId', W); if (!id || definitions.has(id)) invalidOffice('A Word style identity is invalid.'); definitions.set(id, definition);
      if (attr(definition, 'type', W) === 'paragraph' && attr(definition, 'default', W) === '1') defaultStyle = id;
    }
  }
  function resolve(id: string, seen = new Set<string>()): StyleData {
    if (!id) return base;
    if (cache.has(id)) return cache.get(id)!;
    if (seen.has(id) || seen.size > 20) invalidOffice('Word styles contain a cycle or are too deep.');
    const definition = definitions.get(id); if (!definition) invalidOffice('A referenced Word style is missing.');
    seen.add(id); const parentId = value(word(definition, 'basedOn')),
      inherited = parentId ? resolve(parentId, seen) : attr(definition, 'type', W) === 'character' ? { run: {}, paragraph: {} } as StyleData : base,
      pPr = word(definition, 'pPr');
    const result = { run: { ...inherited.run, ...runStyle(word(definition, 'rPr'), theme) },
      paragraph: { ...inherited.paragraph, ...paragraphStyle(pPr, theme) }, number: word(pPr, 'numPr') ?? inherited.number };
    cache.set(id, result); return result;
  }
  if (defaultStyle) base = resolve(defaultStyle);
  return { base, resolve: id => resolve(id) };
}
const formats: Record<string, number> = { bullet: 0, none: 1, decimal: 2, decimalZero: 3, upperLetter: 4, lowerLetter: 5, upperRoman: 6, lowerRoman: 7 };
function readLists(parts: OfficeParts, rels: Map<string, OfficeRelationship>, theme: Theme): { lists: Obj; nums: Map<string, string> } {
  const target = [...rels.values()].find(r => r.type === `${R}/numbering`), lists: Obj = {}, nums = new Map<string, string>();
  if (!target) return { lists, nums };
  const root = parseOfficeXml(parts[target.target]!, 'numbering', W), abstracts = new Map<string, Node>();
  for (const abstract of words(root, 'abstractNum')) abstracts.set(attr(abstract, 'abstractNumId', W), abstract);
  for (const num of words(root, 'num')) {
    const id = attr(num, 'numId', W), abstract = abstracts.get(value(word(num, 'abstractNumId')));
    if (!id || nums.has(id) || !abstract) invalidOffice('Word numbering identity is invalid.');
    const listType = `docx-list-${id}`, levels: Obj[] = [];
    for (const level of words(abstract, 'lvl')) {
      const index = integer(attr(level, 'ilvl', W), 0, 0, 8), format = value(word(level, 'numFmt'), 'decimal');
      if (!Object.hasOwn(formats, format)) unsupportedOffice(`Number format ${format} is unsupported.`);
      const glyph = value(word(level, 'lvlText'), format === 'bullet' ? '•' : `%${index + 1}.`), jc = value(word(level, 'lvlJc'), 'left');
      levels[index] = { bulletAlignment: jc === 'center' ? 2 : jc === 'right' ? 3 : 1,
        glyphFormat: glyph, glyphType: formats[format], ...(format === 'bullet' ? { glyphSymbol: glyph } : {}),
        // The native renderer increments its counter before drawing the first
        // marker; its public preset lists start at zero, unlike OOXML w:start.
        startNumber: integer(value(word(level, 'start')), 1, 0, 1000000) - 1,
        followNumberWith: value(word(level, 'suff'), 'tab') === 'space' ? 1 : value(word(level, 'suff')) === 'nothing' ? 2 : 0,
        paragraphProperties: paragraphStyle(word(level, 'pPr'), theme), textStyle: runStyle(word(level, 'rPr'), theme) };
    }
    if (!levels.length || levels.some(level => !level)) unsupportedOffice('Sparse numbering levels are unsupported.');
    for (const override of words(num, 'lvlOverride')) {
      const index = integer(attr(override, 'ilvl', W), 0, 0, 8), start = word(override, 'startOverride');
      if (word(override, 'lvl')) unsupportedOffice('Custom per-instance list levels are unsupported.');
      if (!levels[index]) invalidOffice('A list override references a missing level.');
      if (start) levels[index]!.startNumber = integer(value(start), 1, 0, 1000000) - 1;
    }
    lists[listType] = { listType, nestingLevel: levels }; nums.set(id, listType);
  }
  return { lists, nums };
}

function preflightDocx(parts: OfficeParts): Map<string, OfficeRelationship> {
  const types = parseOfficeXml(parts['[Content_Types].xml']!, 'Types', NS.types), main = children(types, 'Override', NS.types).find(n => attr(n, 'PartName') === '/word/document.xml');
  if (!main || attr(main, 'ContentType') !== 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml') unsupportedOffice('Only an ordinary DOCX document is supported.');
  if (children(types).some(n => /macroEnabled|vbaProject|oleObject|activeX/iu.test(attr(n, 'ContentType')))) unsupportedOffice('Macros, OLE and ActiveX are unsupported in Word.');
  const office = [...officeRelationships(parts, '').values()].find(r => r.type === `${R}/officeDocument`);
  if (!office || office.external || office.target !== 'word/document.xml') invalidOffice('The DOCX main-document relationship is missing or invalid.');
  for (const [path, bytes] of Object.entries(parts)) {
    if (/(?:^|\/)(?:embeddings|activeX|ctrlProps)\/|vbaProject/iu.test(path)) unsupportedOffice('Embedded objects, macros and ActiveX are unsupported.');
    if (path.endsWith('.xml') || path.endsWith('.rels')) parseOfficeXml(bytes);
    if (path.endsWith('.rels')) {
      const source = path === '_rels/.rels' ? '' : path.replace(/(^|\/)_rels\//u, '$1').slice(0, -5);
      for (const r of officeRelationships(parts, source).values()) {
        if (r.external) { if (r.type !== `${R}/hyperlink`) unsupportedOffice('Linked document resources are unsupported.'); safeOfficeHyperlink(r.target); }
        else if (!parts[r.target]) invalidOffice('A document relationship references a missing part.');
      }
    }
  }
  const rels = officeRelationships(parts, 'word/document.xml');
  // These parts are non-rendered metadata. Content controls using custom XML
  // and effect-bearing runs still fail when encountered in the document body.
  for (const r of rels.values()) if (r.type !== 'http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects'
    && !['styles', 'numbering', 'theme', 'fontTable', 'settings', 'webSettings', 'customXml', 'image', 'hyperlink'].some(name => r.type === `${R}/${name}`)) unsupportedOffice(`Document relationship ${r.type.split('/').at(-1)} is not supported yet.`);
  return rels;
}

/** A bounded, editable subset of DOCX; unsupported visible content fails explicitly. */
export async function importDocx(bytes: Uint8Array, options: DocxImportOptions): Promise<NativeOfficeModel> {
  const parts = openOfficePackage(bytes, 'docx'), rels = preflightDocx(parts), root = parseOfficeXml(parts['word/document.xml']!, 'document', W);
  const body = word(root, 'body'); if (!body) invalidOffice('The Word document body is missing.');
  const theme = readTheme(parts, rels), styles = readStyles(parts, theme, rels), numbering = readLists(parts, rels, theme);
  const snapshot: Obj = { id: options.documentId, title: options.title, locale: 'zhCN',
    documentStyle: { documentFlavor: 1, pageSize: { width: 816, height: 1056 }, marginTop: 96, marginBottom: 96, marginLeft: 96, marginRight: 96, textStyle: styles.base.run },
    body: { dataStream: '', textRuns: [], paragraphs: [], sectionBreaks: [], customBlocks: [], tables: [] },
    lists: numbering.lists, tableSource: {}, drawings: {}, drawingsOrder: [] };
  const doc: Obj = snapshot.body; let tableCells = 0, imageCount = 0, nextId = 0;
  const id = (prefix: string): string => `${prefix}-${++nextId}`;
  function append(text: string, style?: Obj): void {
    if (/[\u0000\u0001-\u0008\u000e-\u001f]/u.test(text)) invalidOffice('Word text contains a reserved document control character.');
    const start = doc.dataStream.length; doc.dataStream += text;
    if (doc.dataStream.length > OFFICE_LIMITS.text) officeLimit('The document exceeds 500,000 text characters.');
    if (text && style && Object.keys(style).length) doc.textRuns.push({ st: start, ed: doc.dataStream.length, ts: style });
  }
  async function drawing(node: Node): Promise<void> {
    const inline = child(node, 'inline', NS.wordDrawing);
    if (!inline || children(node).length !== 1) unsupportedOffice('Only inline Word pictures are supported; floating drawings are unsupported.');
    const pic = all(inline).find(n => n.name === 'pic' && n.namespace === NS.picture), blip = all(inline).find(n => n.name === 'blip' && n.namespace === NS.drawing);
    if (!pic || !blip || all(inline).some(n => ['chart', 'sp', 'grpSp', 'srcRect', 'duotone', 'alphaModFix'].includes(n.name))) unsupportedOffice('Only unmodified bitmap pictures are supported in Word.');
    const r = relationship(rels, attr(blip, 'embed', R), 'image'); if (r.external) unsupportedOffice('Linked images are unsupported.');
    const image = checkedImage(parts[r.target]!); if (++imageCount > OFFICE_LIMITS.images) officeLimit('A document supports at most 100 images.');
    const extent = child(inline, 'extent', NS.wordDrawing), width = number(attr(extent, 'cx'), image.width * 9525, 1, 100000000) / 9525,
      height = number(attr(extent, 'cy'), image.height * 9525, 1, 100000000) / 9525;
    const xfrm = all(pic).find(n => n.name === 'xfrm' && n.namespace === NS.drawing);
    if (xfrm && (attr(xfrm, 'rot') && Number(attr(xfrm, 'rot')) !== 0 || attr(xfrm, 'flipH') === '1' || attr(xfrm, 'flipV') === '1')) unsupportedOffice('Rotated or flipped inline images are unsupported yet.');
    const saved = await options.writeAsset(image.bytes, { mimeType: image.mimeType }), drawingId = id('image'), props = child(inline, 'docPr', NS.wordDrawing);
    const docTransform = { size: { width, height }, positionH: { relativeFrom: 2, posOffset: 0 }, positionV: { relativeFrom: 2, posOffset: 0 }, angle: 0 };
    snapshot.drawings[drawingId] = { unitId: options.documentId, subUnitId: options.documentId, drawingId, assetId: saved.assetId,
      drawingType: 0, imageSourceType: 'URL', source: saved.url, layoutType: 0, behindDoc: 0,
      title: attr(props, 'name'), description: attr(props, 'descr'), transform: { left: 0, top: 0, width, height, angle: 0 }, docTransform };
    snapshot.drawingsOrder.push(drawingId); doc.customBlocks.push({ blockId: drawingId, blockType: 0, startIndex: doc.dataStream.length }); doc.dataStream += T.image;
  }
  async function run(node: Node, inherited: Obj): Promise<void> {
    const props = word(node, 'rPr'), styleId = value(word(props, 'rStyle')),
      style = { ...inherited, ...(styleId ? styles.resolve(styleId).run : {}), ...runStyle(props, theme) };
    for (const item of children(node)) {
      if (item.namespace !== W) unsupportedOffice(`Word run element ${item.name} is unsupported.`);
      if (item.name === 'rPr' || item.name === 'lastRenderedPageBreak') continue;
      if (item.name === 't') append(officeText(item), style);
      else if (item.name === 'tab') append('\t', style);
      else if (item.name === 'br' || item.name === 'cr') {
        const kind = attr(item, 'type', W) || 'textWrapping'; if (!['textWrapping', 'page'].includes(kind)) unsupportedOffice('Column breaks are unsupported.'); append(kind === 'page' ? '\f' : '\v', style);
      } else if (item.name === 'noBreakHyphen') append('\u2011', style);
      else if (item.name === 'softHyphen') append('\u00ad', style);
      else if (item.name === 'drawing') await drawing(item);
      else unsupportedOffice(`Word run content ${item.name} is unsupported; it was not discarded.`);
    }
  }
  async function paragraph(node: Node): Promise<void> {
    const pPr = word(node, 'pPr'), styleId = value(word(pPr, 'pStyle')), inherited = styleId ? styles.resolve(styleId) : styles.base;
    const pStyle = { ...inherited.paragraph, ...paragraphStyle(pPr, theme) }, para: Obj = { paragraphId: id('paragraph'), paragraphStyle: pStyle };
    const num = word(pPr, 'numPr') ?? inherited.number;
    if (num && value(word(num, 'numId')) !== '0') {
      const numId = value(word(num, 'numId')), listType = numbering.nums.get(numId), level = integer(value(word(num, 'ilvl')), 0, 0, 8);
      if (!listType || !numbering.lists[listType].nestingLevel[level]) invalidOffice('A paragraph references missing numbering.');
      para.bullet = { listId: `docx-num-${numId}`, listType, nestingLevel: level };
    }
    for (const item of children(node)) {
      if (item.namespace !== W) unsupportedOffice(`Word paragraph element ${item.name} is unsupported.`);
      if (['pPr', 'bookmarkStart', 'bookmarkEnd', 'proofErr', 'permStart', 'permEnd'].includes(item.name)) continue;
      if (item.name === 'r') await run(item, inherited.run);
      else if (item.name === 'hyperlink') unsupportedOffice('Word hyperlinks are not supported by this converter yet.');
      else unsupportedOffice(`Word paragraph content ${item.name} is unsupported; it was not discarded.`);
    }
    para.startIndex = doc.dataStream.length; doc.paragraphs.push(para); doc.dataStream += T.paragraph;
    if (doc.paragraphs.length > OFFICE_LIMITS.paragraphs) officeLimit('The document contains too many paragraphs.');
  }
  function inputBorder(node: Node): Obj {
    const style = value(node, 'single'), dash: Record<string, number> = { single: 1, dotted: 2, dashed: 3, nil: 1, none: 1 };
    if (!dash[style]) unsupportedOffice('This table border style is unsupported.');
    return { color: color(node, theme, 'color') ?? { rgb: '#000000' }, width: unit(['nil', 'none'].includes(style) ? 0 : number(attr(node, 'sz', W), 4, 0, 768) / 6), dashStyle: dash[style] };
  }
  function cellStyle(tcPr: Node | undefined): Obj {
    only(tcPr, ['tcW', 'gridSpan', 'shd', 'vAlign', 'tcMar', 'tcBorders'], 'Table cell');
    const result: Obj = {}, size = word(tcPr, 'tcW'), background = color(word(tcPr, 'shd'), theme, 'fill');
    if (size && attr(size, 'type', W) === 'dxa') result.size = { type: 1, width: unit(number(attr(size, 'w', W), 0, 0) / 15) };
    if (background) result.backgroundColor = background;
    const align = value(word(tcPr, 'vAlign')); if (align) result.vAlign = align === 'center' ? 3 : align === 'bottom' ? 4 : align === 'top' ? 2 : unsupportedOffice('Unsupported table vertical alignment.');
    const borders = word(tcPr, 'tcBorders'); if (borders) for (const border of words(borders)) {
      const side = border.name === 'start' ? 'Left' : border.name === 'end' ? 'Right' : border.name[0]!.toUpperCase() + border.name.slice(1);
      if (!['Left', 'Right', 'Top', 'Bottom'].includes(side)) unsupportedOffice('Diagonal or internal cell borders are unsupported.'); result[`border${side}`] = inputBorder(border);
    }
    const margins = word(tcPr, 'tcMar'); if (margins) {
      result.margin = { start: unit(7.2), end: unit(7.2), top: unit(0), bottom: unit(0) };
      for (const margin of words(margins)) {
        const side = margin.name === 'left' ? 'start' : margin.name === 'right' ? 'end' : margin.name;
        if (!['start', 'end', 'top', 'bottom'].includes(side) || !['', 'dxa'].includes(attr(margin, 'type', W))) unsupportedOffice('This cell margin is unsupported.');
        result.margin[side] = unit(number(attr(margin, 'w', W), 0, 0) / 15);
      }
    }
    return result;
  }
  async function table(node: Node): Promise<void> {
    if (doc.tables.length >= OFFICE_LIMITS.tables) officeLimit('The document contains too many tables.');
    const tableId = id('table'), startIndex = doc.dataStream.length, tblPr = word(node, 'tblPr'), grid = word(node, 'tblGrid');
    only(node, ['tblPr', 'tblGrid', 'tr'], 'Table');
    only(tblPr, ['tblStyle', 'tblW', 'jc', 'tblInd', 'tblBorders', 'tblLayout', 'tblCellMar', 'tblLook'], 'Table');
    // Conditional named table styles have no public native equivalent yet.
    if (word(tblPr, 'tblStyle')) unsupportedOffice('Named/conditional table styles are unsupported yet.');
    const borderDefaults: Obj = {}, border = word(tblPr, 'tblBorders'); if (border) for (const n of words(border)) {
      const side = n.name === 'insideH' ? 'insideHorizontal' : n.name === 'insideV' ? 'insideVertical' : n.name;
      if (!['left', 'right', 'top', 'bottom', 'insideHorizontal', 'insideVertical'].includes(side)) unsupportedOffice('This table border edge is unsupported.'); borderDefaults[side] = inputBorder(n);
    }
    const columns = grid ? words(grid, 'gridCol').map(n => ({ size: { type: 1, width: unit(number(attr(n, 'w', W), 1440, 1) / 15) } })) : [];
    if (!columns.length || columns.length > 100) unsupportedOffice('A table requires a bounded explicit column grid.');
    const rows: Obj[] = []; doc.dataStream += T.table;
    for (const row of words(node, 'tr')) {
      only(row, ['trPr', 'tc'], 'Table row'); const rowProperties = word(row, 'trPr');
      only(rowProperties, ['trHeight', 'cantSplit', 'tblHeader'], 'Table row');
      const height = word(rowProperties, 'trHeight'), cells: Obj[] = []; let column = 0; doc.dataStream += T.row;
      for (const cell of words(row, 'tc')) {
        if (++tableCells > OFFICE_LIMITS.tableCells) officeLimit('The document contains too many table cells.');
        const tcPr = word(cell, 'tcPr'), span = integer(value(word(tcPr, 'gridSpan')), 1, 1, columns.length);
        if (column + span > columns.length) invalidOffice('A table row exceeds its grid.');
        cells.push({ ...cellStyle(tcPr), columnSpan: span, rowSpan: 1 }); column += span; doc.dataStream += T.cell;
        let paragraphs = 0;
        for (const item of children(cell)) {
          if (item.namespace === W && item.name === 'tcPr') continue;
          if (item.namespace !== W || item.name !== 'p') unsupportedOffice('Nested tables and complex table-cell content are unsupported.');
          await paragraph(item); paragraphs++;
        }
        if (!paragraphs) await paragraph({ name: 'p', namespace: W, attributes: {}, attributeNamespaces: {}, children: [] });
        doc.sectionBreaks.push({ startIndex: doc.dataStream.length, sectionId: id('cell-section') }); doc.dataStream += T.section + T.cellEnd;
      }
      if (column !== columns.length) invalidOffice('A table row does not match its column grid.');
      rows.push({ tableCells: cells, trHeight: { val: unit(height ? number(attr(height, 'val', W), 0, 0) / 15 : 0), hRule: attr(height, 'hRule', W) === 'exact' ? 2 : attr(height, 'hRule', W) === 'atLeast' ? 1 : 0 },
        ...(word(rowProperties, 'cantSplit') ? { cantSplit: bool(word(rowProperties, 'cantSplit')!) } : {}),
        ...(word(rowProperties, 'tblHeader') ? { repeatHeaderRow: bool(word(rowProperties, 'tblHeader')!) } : {}) }); doc.dataStream += T.rowEnd;
    }
    if (!rows.length) invalidOffice('A table has no rows.');
    doc.dataStream += T.tableEnd; doc.tables.push({ tableId, startIndex, endIndex: doc.dataStream.length });
    const align = value(word(tblPr, 'jc')), width = word(tblPr, 'tblW'), margin: Obj = { start: unit(7.2), end: unit(7.2), top: unit(0), bottom: unit(0) };
    const cellMargins = word(tblPr, 'tblCellMar'); if (cellMargins) for (const n of words(cellMargins)) {
      if (attr(n, 'type', W) && attr(n, 'type', W) !== 'dxa') unsupportedOffice('Non-absolute table margins are unsupported.');
      margin[n.name === 'left' ? 'start' : n.name === 'right' ? 'end' : n.name] = unit(number(attr(n, 'w', W), 0) / 15);
    }
    snapshot.tableSource[tableId] = { tableId, tableColumns: columns, tableRows: rows, align: align === 'center' ? 1 : align === 'right' ? 2 : 0,
      indent: unit(number(attr(word(tblPr, 'tblInd'), 'w', W), 0) / 15), textWrap: 0,
      position: { positionH: { relativeFrom: 0, posOffset: 0 }, positionV: { relativeFrom: 0, posOffset: 0 } },
      dist: { distB: 0, distL: 0, distR: 0, distT: 0 }, cellMargin: margin, ...(Object.keys(borderDefaults).length ? { borderDefaults } : {}),
      size: { type: width && attr(width, 'type', W) === 'dxa' ? 1 : 0, width: unit(width && attr(width, 'type', W) === 'dxa' ? number(attr(width, 'w', W), 0, 0) / 15 : columns.reduce((n, c) => n + c.size.width.v, 0)) } };
  }
  let sect: Node | undefined;
  for (const item of children(body)) {
    if (item.namespace !== W) unsupportedOffice(`Document body element ${item.name} is unsupported.`);
    if (item.name === 'p') await paragraph(item);
    else if (item.name === 'tbl') await table(item);
    else if (item.name === 'sectPr' && !sect) sect = item;
    else unsupportedOffice(`Document body content ${item.name} is unsupported; it was not discarded.`);
  }
  if (!doc.dataStream.endsWith(T.paragraph)) await paragraph({ name: 'p', namespace: W, attributes: {}, attributeNamespaces: {}, children: [] });
  if (sect) {
    only(sect, ['pgSz', 'pgMar', 'cols', 'docGrid', 'type'], 'Section');
    const columns = word(sect, 'cols'); if (columns && (integer(attr(columns, 'num', W), 1, 1, 100) > 1 || words(columns, 'col').length)) unsupportedOffice('Multi-column documents are unsupported yet.');
    const size = word(sect, 'pgSz'), margin = word(sect, 'pgMar');
    if (size) { snapshot.documentStyle.pageSize = { width: number(attr(size, 'w', W), 12240, 100) / 15, height: number(attr(size, 'h', W), 15840, 100) / 15 }; snapshot.documentStyle.pageOrient = attr(size, 'orient', W) === 'landscape' ? 1 : 0; }
    if (margin) for (const side of ['Top', 'Bottom', 'Left', 'Right']) snapshot.documentStyle[`margin${side}`] = number(attr(margin, side.toLowerCase(), W), 1440, 0) / 15;
    if (margin && Number(attr(margin, 'gutter', W))) unsupportedOffice('Gutter page margins are unsupported yet.');
  }
  doc.sectionBreaks.push({ startIndex: doc.dataStream.length, sectionId: id('section') }); doc.dataStream += T.section;
  snapshot.resources = [{ name: 'DOC_DRAWING_PLUGIN', data: JSON.stringify({ data: snapshot.drawings, order: snapshot.drawingsOrder }) }];
  return { schemaVersion: 1, kind: 'doc', snapshot } as NativeOfficeModel;
}

function on(name: string, val: unknown): string { return val === undefined ? '' : `<w:${name} w:val="${val ? '1' : '0'}"/>`; }
function rgb(color: unknown): string | undefined {
  const text = typeof color === 'string' ? color : color && typeof color === 'object' ? (color as Obj).rgb : undefined;
  if (text === undefined || text === null) return undefined;
  if (typeof text !== 'string' || !/^#[0-9a-f]{6}$/iu.test(text)) unsupportedOffice('A native document color is unsupported.');
  return text.slice(1).toUpperCase();
}
function outputRunStyle(style: Obj): string {
  let result = '';
  if (style.ff || style.eastAsiaFontFamily) result += `<w:rFonts${style.ff ? ` w:ascii="${escape(style.ff)}" w:hAnsi="${escape(style.ff)}"` : ''}${style.eastAsiaFontFamily ? ` w:eastAsia="${escape(style.eastAsiaFontFamily)}"` : ''}/>`;
  result += on('b', style.bl === undefined ? undefined : Boolean(style.bl)) + on('i', style.it === undefined ? undefined : Boolean(style.it));
  result += on('caps', style.caps) + on('smallCaps', style.smallCaps) + on('vanish', style.hidden);
  if (style.fs !== undefined) result += `<w:sz w:val="${Math.round(number(String(style.fs), 11, 1, 400) * 2)}"/>`;
  if (style.ul) result += `<w:u w:val="${style.ul.s === 0 ? 'none' : style.ul.t === 1 ? 'double' : 'single'}"/>`;
  if (style.st) result += on('strike', style.st.s !== 0);
  const foreground = rgb(style.cl), background = rgb(style.bg);
  if (foreground) result += `<w:color w:val="${foreground}"/>`;
  if (background) result += `<w:shd w:val="clear" w:fill="${background}"/>`;
  if (style.va) result += `<w:vertAlign w:val="${style.va === 3 ? 'superscript' : style.va === 2 ? 'subscript' : 'baseline'}"/>`;
  if (style.lang || style.altLang || style.bidiLang) result += `<w:lang${style.lang ? ` w:val="${escape(style.lang)}"` : ''}${style.altLang ? ` w:eastAsia="${escape(style.altLang)}"` : ''}${style.bidiLang ? ` w:bidi="${escape(style.bidiLang)}"` : ''}/>`;
  for (const [source, dest, factor] of [['kerning', 'kern', 2], ['sc', 'spacing', 20], ['pos', 'position', 2]] as const) if (style[source] !== undefined) result += `<w:${dest} w:val="${Math.round(number(String(style[source]), 0) * factor)}"/>`;
  if (style.textFill || style.textOutline || style.glow || style.shadow || style.ol?.s || style.bbl?.s) unsupportedOffice('This native text effect cannot be exported to DOCX yet.');
  return result ? `<w:rPr>${result}</w:rPr>` : '';
}
function outputParagraphStyle(style: Obj, numberId?: number, level?: number): string {
  let result = '';
  const align = ({ 1: 'left', 2: 'center', 3: 'right', 4: 'both', 5: 'both', 6: 'distribute' } as Record<number, string>)[style.horizontalAlign];
  if (align) result += `<w:jc w:val="${align}"/>`;
  const spacing: string[] = [];
  if (style.spaceAbove) spacing.push(`w:before="${Math.round(number(String(style.spaceAbove.v), 0) * 15)}"`);
  if (style.spaceBelow) spacing.push(`w:after="${Math.round(number(String(style.spaceBelow.v), 0) * 15)}"`);
  if (style.lineSpacing !== undefined) {
    const rule = style.spacingRule ?? 0; if (![0, 1, 2].includes(rule)) unsupportedOffice('Unsupported native line spacing.');
    spacing.push(`w:line="${Math.round(number(String(style.lineSpacing), 1, 0.1) * (rule === 0 ? 240 : 15))}" w:lineRule="${rule === 0 ? 'auto' : rule === 1 ? 'atLeast' : 'exact'}"`);
  }
  if (spacing.length) result += `<w:spacing ${spacing.join(' ')}/>`;
  const ind: string[] = [];
  for (const [source, dest] of [['indentStart', 'left'], ['indentEnd', 'right'], ['indentFirstLine', 'firstLine'], ['hanging', 'hanging']] as const) if (style[source]) ind.push(`w:${dest}="${Math.round(number(String(style[source].v), 0) * 15)}"`);
  if (ind.length) result += `<w:ind ${ind.join(' ')}/>`;
  for (const name of ['keepNext', 'keepLines', 'pageBreakBefore', 'widowControl', 'contextualSpacing', 'snapToGrid']) result += on(name, style[name]);
  if (style.outlineLevel !== undefined) result += `<w:outlineLvl w:val="${integer(String(style.outlineLevel), 9, 0, 9)}"/>`;
  if (style.tabStops?.length) result += '<w:tabs>' + style.tabStops.map((tab: Obj) => {
    const align = tab.clear ? 'clear' : tab.alignment === 2 ? 'center' : tab.alignment === 3 ? 'right' : 'left';
    const leader = ['none', 'none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'][tab.leader ?? 1];
    if (!leader) unsupportedOffice('This native tab leader is unsupported.');
    return `<w:tab w:val="${align}" w:pos="${Math.round(number(String(tab.offset), 0) * 15)}" w:leader="${leader}"/>`;
  }).join('') + '</w:tabs>';
  if (style.direction) unsupportedOffice('This text direction cannot be exported yet.');
  if (numberId !== undefined) result += `<w:numPr><w:ilvl w:val="${level ?? 0}"/><w:numId w:val="${numberId}"/></w:numPr>`;
  if (style.paragraphMarkTextStyle) result += outputRunStyle(style.paragraphMarkTextStyle);
  return result ? `<w:pPr>${result}</w:pPr>` : '';
}
function numericUnit(value: Obj | undefined, fallback = 0): number { return value ? number(String(value.v), fallback) : fallback; }

/** Export the current edited native model, rather than an opaque original DOCX. */
export async function exportDocx(model: NativeOfficeModel, options: DocxExportOptions): Promise<Uint8Array> {
  if (model.kind !== 'doc') invalidOffice('DOCX export requires a document model.');
  const snapshot = model.snapshot as Obj, body = snapshot.body as Obj, stream = body?.dataStream;
  if (typeof stream !== 'string' || !stream.endsWith('\r\n')) invalidOffice('The native document stream is invalid.');
  if (stream.length > OFFICE_LIMITS.text) officeLimit('The document is too large for DOCX export.');
  if (snapshot.headers && Object.keys(snapshot.headers).length || snapshot.footers && Object.keys(snapshot.footers).length || snapshot.footnotes && Object.keys(snapshot.footnotes).length || snapshot.endnotes && Object.keys(snapshot.endnotes).length
    || body.customRanges?.length || body.customDecorations?.length || body.docxRawBlocks?.length || body.docxRawCustomBlocks?.length || body.blockRanges?.length || body.columnGroups?.length) unsupportedOffice('This document contains unsupported headers, notes, links, decorations or complex content.');
  const parts: OfficeParts = {}, relations: string[] = [], mediaTypes = new Map<string, string>(), paragraphs = new Map<number, Obj>(), custom = new Map<number, Obj>(), tables = new Map<number, Obj>();
  const namedCache = new Map<string, Obj>();
  function namedStyle(id: string | undefined, seen = new Set<string>()): Obj {
    if (!id) return {};
    if (namedCache.has(id)) return namedCache.get(id)!;
    if (seen.has(id) || seen.size > 20) invalidOffice('Native named styles are cyclic or too deep.');
    const authored = snapshot.styles?.[id]; if (!authored) unsupportedOffice('A native named style definition is missing.');
    seen.add(id); const inherited = namedStyle(authored.basedOn, seen);
    const result = { ...inherited, ...authored, textStyle: { ...inherited.textStyle, ...authored.textStyle }, paragraphStyle: { ...inherited.paragraphStyle, ...authored.paragraphStyle } };
    namedCache.set(id, result); return result;
  }
  let relId = 0, imageId = 0;
  const addRel = (type: string, target: string): string => { const id = `rId${++relId}`; relations.push(`<Relationship Id="${id}" Type="${R}/${type}" Target="${escape(target)}"/>`); return id; };
  for (const p of body.paragraphs ?? []) {
    if (paragraphs.has(p.startIndex)) invalidOffice('Duplicate native paragraph metadata.');
    const named = namedStyle(p.styleId ?? snapshot.documentStyle?.defaultParagraphStyleId);
    paragraphs.set(p.startIndex, { ...p, paragraphStyle: { ...(snapshot.documentStyle?.defaultParagraphStyle ?? {}), ...(named.paragraphStyle ?? {}), ...(p.paragraphStyle ?? {}) },
      nativeNamedTextStyle: named.textStyle ?? {}, bullet: p.bullet === undefined ? named.bullet : p.bullet });
  }
  for (const c of body.customBlocks ?? []) { if (custom.has(c.startIndex)) invalidOffice('Duplicate native image metadata.'); custom.set(c.startIndex, c); }
  for (const t of body.tables ?? []) { if (tables.has(t.startIndex)) invalidOffice('Duplicate native table metadata.'); tables.set(t.startIndex, t); }
  const runs = [...(body.textRuns ?? [])].sort((a, b) => a.st - b.st);
  let lastEnd = 0;
  for (const run of runs) {
    if (!Number.isInteger(run.st) || !Number.isInteger(run.ed) || run.st < lastEnd || run.ed < run.st || run.ed > stream.length) invalidOffice('Native text run coordinates overlap or exceed the document.'); lastEnd = run.ed;
  }
  const listInstances = new Map<string, { id: number; type: string; list: Obj }>();
  for (const p of paragraphs.values()) if (p.bullet) {
    const bullet = p.bullet, type = bullet.listType, key = `${type}:${bullet.listId}`;
    const list = snapshot.lists?.[type]; if (!list?.nestingLevel?.length) unsupportedOffice('A native list definition is missing.');
    if (!listInstances.has(key)) listInstances.set(key, { id: listInstances.size + 1, type, list });
  }
  function effectiveRun(offset: number, paragraph: Obj): Obj {
    const style = { ...(snapshot.documentStyle?.textStyle ?? {}), ...(paragraph.nativeNamedTextStyle ?? {}), ...(paragraph.paragraphStyle?.textStyle ?? {}) };
    let low = 0, high = runs.length - 1, found: Obj | undefined;
    while (low <= high) { const middle = (low + high) >>> 1, run = runs[middle]!; if (offset < run.st) high = middle - 1; else if (offset >= run.ed) low = middle + 1; else { found = run; break; } }
    if (found) { const run = found;
      if (run.sId) Object.assign(style, namedStyle(run.sId).textStyle ?? {});
      Object.assign(style, run.ts ?? {});
    }
    return style;
  }
  async function outputImage(offset: number): Promise<string> {
    const block = custom.get(offset), drawing = block && snapshot.drawings?.[block.blockId];
    if (!drawing || block?.blockType !== 0 || drawing.drawingType !== 0 || drawing.layoutType !== 0) unsupportedOffice('Only inline native bitmap images can be exported.');
    if (++imageId > OFFICE_LIMITS.images) officeLimit('A document supports at most 100 images.');
    const source: string = drawing.source; let bytes: Uint8Array;
    if (typeof source !== 'string') invalidOffice('A native image source is missing.');
    if (source.startsWith('data:')) {
      const match = /^data:image\/(png|jpeg|gif);base64,([A-Za-z0-9+/]*={0,2})$/u.exec(source);
      if (!match || source.length > 14 * 1024 * 1024) unsupportedOffice('Only bounded PNG/JPEG/GIF data images can be exported.');
      bytes = new Uint8Array(Buffer.from(match[2]!, 'base64'));
    } else {
      const match = /\/assets\/([a-f0-9-]+)(?:\/content)?(?:\?.*)?$/iu.exec(source), assetId = match?.[1];
      if (!assetId || drawing.assetId && drawing.assetId !== assetId) unsupportedOffice('The document image is not a stored workspace asset.');
      bytes = await options.readAsset(assetId);
    }
    const image = checkedImage(bytes), transform = drawing.docTransform, size = transform?.size ?? drawing.transform;
    if (!size) invalidOffice('An inline image has no dimensions.');
    if (transform?.angle || transform?.flipX || transform?.flipY || drawing.transform?.angle) unsupportedOffice('Rotated or flipped images cannot be exported yet.');
    const cx = Math.round(number(String(size.width), image.width, 0.1, 10000) * 9525), cy = Math.round(number(String(size.height), image.height, 0.1, 10000) * 9525);
    const filename = `image${imageId}.${image.extension}`, id = addRel('image', `media/${filename}`); parts[`word/media/${filename}`] = image.bytes; mediaTypes.set(image.extension, image.mimeType);
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${imageId}" name="${escape(drawing.title || filename)}" descr="${escape(drawing.description || '')}"/><a:graphic><a:graphicData uri="${NS.picture}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${imageId}" name="${filename}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  }
  async function outputParagraph(start: number, end: number): Promise<string> {
    const p = paragraphs.get(end) ?? {}, pStyle = p.paragraphStyle ?? snapshot.documentStyle?.defaultParagraphStyle ?? {};
    const bullet = p.bullet, instance = bullet && listInstances.get(`${bullet.listType}:${bullet.listId}`);
    let result = outputParagraphStyle(pStyle, instance?.id, bullet?.nestingLevel), offset = start;
    while (offset < end) {
      if (stream[offset] === T.image) { result += await outputImage(offset++); continue; }
      const style = effectiveRun(offset, p), key = JSON.stringify(style); let next = offset + 1;
      while (next < end && stream[next] !== T.image && JSON.stringify(effectiveRun(next, p)) === key) next++;
      const text = stream.slice(offset, next); let content = '';
      for (const token of text.split(/([\t\v\f])/u)) {
        if (token === '\t') content += '<w:tab/>';
        else if (token === '\v') content += '<w:br/>';
        else if (token === '\f') content += '<w:br w:type="page"/>';
        else if (token) content += `<w:t xml:space="preserve">${escape(token)}</w:t>`;
      }
      result += `<w:r>${outputRunStyle(style)}${content}</w:r>`; offset = next;
    }
    return `<w:p>${result}</w:p>`;
  }
  let cursor = 0, tableCount = 0, cellCount = 0;
  function outputBorder(side: string, border: Obj): string {
    const width = numericUnit(border.width, 2 / 3), style = width === 0 ? 'nil' : border.dashStyle === 2 ? 'dotted' : border.dashStyle === 3 ? 'dashed' : 'single';
    return `<w:${side} w:val="${style}" w:sz="${Math.round(width * 6)}" w:color="${rgb(border.color) ?? '000000'}"/>`;
  }
  async function outputBlocks(stop: string, nested = false): Promise<string> {
    let result = '';
    while (cursor < stream.length && stream[cursor] !== stop) {
      if (stream[cursor] === T.table) {
        if (nested) unsupportedOffice('Nested tables cannot be exported yet.'); result += await outputTable();
      } else {
        const end = stream.indexOf(T.paragraph, cursor); if (end < cursor) invalidOffice('A native paragraph terminator is missing.');
        const segment = stream.slice(cursor, end); if (/[\n\x0e-\x1f]/u.test(segment)) unsupportedOffice('The native document contains an unsupported structural range.');
        result += await outputParagraph(cursor, end); cursor = end + 1;
      }
    }
    return result;
  }
  async function outputTable(): Promise<string> {
    if (++tableCount > OFFICE_LIMITS.tables) officeLimit('The document contains too many tables.');
    const marker = tables.get(cursor), source = marker && snapshot.tableSource?.[marker.tableId];
    if (!marker || !source?.tableColumns?.length || !source?.tableRows?.length) invalidOffice('A native table definition is missing.');
    if (source.textWrap || source.styleId) unsupportedOffice('Floating or conditionally styled tables cannot be exported yet.');
    cursor++; const grid = source.tableColumns.map((c: Obj) => `<w:gridCol w:w="${Math.round(numericUnit(c.size?.width, 96) * 15)}"/>`).join('');
    const margins = Object.entries(source.cellMargin ?? {}).map(([side, v]) => `<w:${side} w:w="${Math.round(numericUnit(v as Obj) * 15)}" w:type="dxa"/>`).join('');
    const width = source.size?.type === 1 ? `<w:tblW w:w="${Math.round(numericUnit(source.size.width) * 15)}" w:type="dxa"/>` : '<w:tblW w:w="0" w:type="auto"/>';
    const borderXml = Object.entries(source.borderDefaults ?? {}).map(([side, v]) => outputBorder(side === 'insideHorizontal' ? 'insideH' : side === 'insideVertical' ? 'insideV' : side, v as Obj)).join('');
    let result = `<w:tbl><w:tblPr>${width}<w:jc w:val="${source.align === 1 ? 'center' : source.align === 2 ? 'right' : 'left'}"/><w:tblInd w:w="${Math.round(numericUnit(source.indent) * 15)}" w:type="dxa"/><w:tblCellMar>${margins}</w:tblCellMar>${borderXml ? `<w:tblBorders>${borderXml}</w:tblBorders>` : ''}</w:tblPr><w:tblGrid>${grid}</w:tblGrid>`;
    let rowIndex = 0;
    while (stream[cursor] === T.row) {
      const row = source.tableRows[rowIndex++]; if (!row) invalidOffice('Native table row metadata is missing.'); cursor++;
      let properties = on('cantSplit', row.cantSplit) + on('tblHeader', row.repeatHeaderRow);
      if (row.trHeight?.hRule) properties += `<w:trHeight w:val="${Math.round(numericUnit(row.trHeight.val) * 15)}" w:hRule="${row.trHeight.hRule === 2 ? 'exact' : 'atLeast'}"/>`;
      result += `<w:tr>${properties ? `<w:trPr>${properties}</w:trPr>` : ''}`; let columnIndex = 0, colSpan = 0;
      while (stream[cursor] === T.cell) {
        if (++cellCount > OFFICE_LIMITS.tableCells) officeLimit('The document contains too many table cells.');
        const cell = row.tableCells?.[columnIndex++]; if (!cell) invalidOffice('Native cell metadata is missing.');
        if ((cell.rowSpan ?? 1) !== 1) unsupportedOffice('Vertically merged table cells cannot be exported yet.');
        const span = integer(String(cell.columnSpan ?? 1), 1, 1, source.tableColumns.length); colSpan += span; cursor++;
        let props = span > 1 ? `<w:gridSpan w:val="${span}"/>` : '';
        if (cell.size?.type === 1) props += `<w:tcW w:w="${Math.round(numericUnit(cell.size.width) * 15)}" w:type="dxa"/>`;
        const bg = rgb(cell.backgroundColor); if (bg) props += `<w:shd w:val="clear" w:fill="${bg}"/>`;
        if (cell.vAlign) props += `<w:vAlign w:val="${cell.vAlign === 3 ? 'center' : cell.vAlign === 4 ? 'bottom' : 'top'}"/>`;
        const borders = ['Top', 'Bottom', 'Left', 'Right'].filter(side => cell[`border${side}`]).map(side => outputBorder(side.toLowerCase(), cell[`border${side}`])).join('');
        if (borders) props += `<w:tcBorders>${borders}</w:tcBorders>`;
        if (cell.margin) props += '<w:tcMar>' + Object.entries(cell.margin).map(([side, v]) => `<w:${side} w:type="dxa" w:w="${Math.round(numericUnit(v as Obj) * 15)}"/>`).join('') + '</w:tcMar>';
        const content = await outputBlocks(T.section, true); if (stream[cursor++] !== T.section || stream[cursor++] !== T.cellEnd) invalidOffice('The native table cell terminator is invalid.');
        result += `<w:tc>${props ? `<w:tcPr>${props}</w:tcPr>` : ''}${content || '<w:p/>'}</w:tc>`;
      }
      if (colSpan !== source.tableColumns.length || columnIndex !== row.tableCells.length || stream[cursor++] !== T.rowEnd) invalidOffice('Native table cells do not match the column grid.');
      result += '</w:tr>';
    }
    if (stream[cursor++] !== T.tableEnd || rowIndex !== source.tableRows.length || marker.endIndex !== cursor) invalidOffice('Native table coordinates do not match their definition.');
    return result + '</w:tbl>';
  }
  const content = await outputBlocks(T.section); if (cursor !== stream.length - 1) unsupportedOffice('Multiple document sections cannot be exported yet.');
  const style = snapshot.documentStyle ?? {}, page = style.pageSize ?? { width: 816, height: 1056 };
  if (style.defaultHeaderId || style.defaultFooterId || style.columns?.length > 1 || style.pageBorders) unsupportedOffice('Headers, footers, columns and page borders cannot be exported yet.');
  const section = `<w:sectPr><w:pgSz w:w="${Math.round(number(String(page.width), 816, 10, 10000) * 15)}" w:h="${Math.round(number(String(page.height), 1056, 10, 10000) * 15)}"${style.pageOrient === 1 ? ' w:orient="landscape"' : ''}/><w:pgMar ${['Top', 'Bottom', 'Left', 'Right'].map(side => `w:${side.toLowerCase()}="${Math.round(number(String(style[`margin${side}`] ?? 96), 96, 0, 10000) * 15)}"`).join(' ')} w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`;
  parts['word/document.xml'] = xml(`${HEADER}<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${NS.wordDrawing}" xmlns:a="${NS.drawing}" xmlns:pic="${NS.picture}"><w:body>${content}${section}</w:body></w:document>`);
  if (listInstances.size) {
    let numbering = '';
    for (const { id, list } of listInstances.values()) {
      const levels = list.nestingLevel as Obj[];
      if (levels.length > 9) unsupportedOffice('Lists with more than nine levels are unsupported.');
      const levelXml = levels.map((level, index) => {
        const format = Object.keys(formats).find(name => formats[name] === (level.glyphType ?? 0)); if (!format) unsupportedOffice('An unsupported native list number format was found.');
        return `<w:lvl w:ilvl="${index}"><w:start w:val="${integer(String(level.startNumber ?? 0), 0, -1, 999999) + 1}"/><w:numFmt w:val="${format}"/><w:lvlText w:val="${escape(level.glyphType === 0 ? level.glyphSymbol || level.glyphFormat || '•' : level.glyphFormat || `%${index + 1}.`)}"/><w:suff w:val="${level.followNumberWith === 1 ? 'space' : level.followNumberWith === 2 ? 'nothing' : 'tab'}"/><w:lvlJc w:val="${level.bulletAlignment === 2 ? 'center' : level.bulletAlignment === 3 ? 'right' : 'left'}"/>${outputParagraphStyle(level.paragraphProperties ?? {})}${outputRunStyle(level.textStyle ?? {})}</w:lvl>`;
      }).join('');
      numbering += `<w:abstractNum w:abstractNumId="${id}">${levelXml}</w:abstractNum><w:num w:numId="${id}"><w:abstractNumId w:val="${id}"/></w:num>`;
    }
    parts['word/numbering.xml'] = xml(`${HEADER}<w:numbering xmlns:w="${W}">${numbering}</w:numbering>`); addRel('numbering', 'numbering.xml');
  }
  parts['word/_rels/document.xml.rels'] = xml(`${HEADER}<Relationships xmlns="${NS.rels}">${relations.join('')}</Relationships>`);
  parts['_rels/.rels'] = xml(`${HEADER}<Relationships xmlns="${NS.rels}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`);
  parts['[Content_Types].xml'] = xml(`${HEADER}<Types xmlns="${NS.types}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[...mediaTypes].map(([ext, mime]) => `<Default Extension="${ext}" ContentType="${mime}"/>`).join('')}<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${listInstances.size ? '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' : ''}</Types>`);
  return saveOfficePackage(parts);
}

export { OfficeConversionError };
