import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import test from 'node:test';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { XMLParser } from 'fast-xml-parser';
import { importDocx, exportDocx } from '../src/converter/docx.js';
import { OFFICE_LIMITS, OfficeConversionError, officeAttribute, officeChildren, parseOfficeXml, validatePptx } from '../src/converter/office-package.js';
import { assertNativeOfficeModel } from '../src/shared/office-model.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const TYPES = 'http://schemas.openxmlformats.org/package/2006/content-types';
const PNG = new Uint8Array(await readFile(new URL('./fixtures/red.png', import.meta.url)));
const fixture = new Uint8Array(await readFile(new URL('./fixtures/word-basic.docx', import.meta.url)));
const pptxFixture = new Uint8Array(await readFile(new URL('./fixtures/pptx-basic.pptx', import.meta.url)));
type Obj = Record<string, any>;
function packageDoc(body: string, parts: Record<string, string | Uint8Array> = {}, relationships = ''): Uint8Array {
  const source: Record<string, Uint8Array> = {
    '[Content_Types].xml': strToU8(`<Types xmlns="${TYPES}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`),
    '_rels/.rels': strToU8(`<Relationships xmlns="${RELS}"><Relationship Id="root" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`),
    'word/document.xml': strToU8(`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`),
    'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${RELS}">${relationships}</Relationships>`),
  };
  for (const [name, value] of Object.entries(parts)) source[name] = typeof value === 'string' ? strToU8(value) : value;
  return zipSync(source);
}
function harness() {
  const assets = new Map<string, Uint8Array>();
  return { assets, options: { documentId: 'fixture-document', title: '独立 Word 验证',
    writeAsset: async (bytes: Uint8Array, { mimeType }: { mimeType: string }) => {
      assert.equal(mimeType, 'image/png'); const assetId = String(assets.size + 1).padStart(32, '0'); assets.set(assetId, bytes);
      return { assetId, url: `/poc/api/documents/fixture-document/assets/${assetId}` };
    } }, exportOptions: { readAsset: async (id: string) => { assert.ok(assets.has(id)); return assets.get(id)!; } } };
}
function failure(status: number, code: string, match?: RegExp) {
  return (error: unknown) => error instanceof OfficeConversionError && error.status === status && error.code === code && (!match || match.test(error.message));
}
function replacePart(bytes: Uint8Array, path: string, transform: (value: string) => string): Uint8Array {
  const parts = unzipSync(bytes); assert.ok(parts[path]); parts[path] = strToU8(transform(strFromU8(parts[path]!))); return zipSync(parts);
}

test('independent python-docx fixture imports editable Unicode, inherited fonts, lists, table and image', async () => {
  // This fixture was authored with python-docx 1.2, not our exporter.
  const h = harness(), model = await importDocx(fixture, h.options), snapshot = model.snapshot as Obj, body = snapshot.body;
  assertNativeOfficeModel(model);
  assert.match(body.dataStream, /中文 Word 导入验证\r保留中文与 emoji 😀；粗体蓝色/);
  assert.ok(body.dataStream.endsWith('\r\n'));
  assert.equal(body.paragraphs.filter((p: Obj) => p.bullet).length, 2);
  const firstList = body.paragraphs.find((p: Obj) => p.bullet).bullet;
  assert.equal(snapshot.lists[firstList.listType].nestingLevel[0].startNumber, 0, 'Native counter starts at zero so the first displayed number is one.');
  const bold = body.textRuns.find((r: Obj) => body.dataStream.slice(r.st, r.ed) === '粗体蓝色');
  assert.equal(bold.ts.bl, 1); assert.equal(bold.ts.cl.rgb, '#2266AA'); assert.equal(bold.ts.ff, 'Arial');
  assert.equal(body.tables.length, 1); const table = snapshot.tableSource[body.tables[0].tableId];
  assert.equal(table.tableRows.length, 2); assert.equal(table.tableColumns.length, 2);
  assert.equal(body.dataStream[body.tables[0].startIndex], '\x1a');
  assert.equal(body.dataStream[body.tables[0].endIndex - 1], '\x0f');
  assert.equal(h.assets.size, 1); assert.deepEqual([...h.assets.values()][0], PNG);
  const drawing = Object.values(snapshot.drawings)[0] as Obj;
  assert.equal(drawing.layoutType, 0); assert.equal(drawing.docTransform.size.width, 48);
  assert.equal(snapshot.resources[0].name, 'DOC_DRAWING_PLUGIN');
});

test('editing the imported native model changes generated OOXML, preserving runs, real table and PNG bytes', async () => {
  const h = harness(), model = await importDocx(fixture, h.options), snapshot = model.snapshot as Obj;
  snapshot.body.dataStream = snapshot.body.dataStream.replace('本地文件', '更新文件');
  const exported = await exportDocx(model, h.exportOptions), parts = unzipSync(exported);
  const independent = new XMLParser({ ignoreAttributes: false, removeNSPrefix: true, textNodeName: 'text', parseTagValue: false });
  const document = independent.parse(strFromU8(parts['word/document.xml']!)).document;
  assert.equal(document.body.tbl.tr.length, 2); assert.equal(document.body.tbl.tr[1].tc[0].p.r.t.text, '更新文件');
  assert.ok(strFromU8(parts['word/document.xml']!).includes('2266AA'));
  assert.deepEqual(parts['word/media/image1.png'], PNG);
  assert.ok(parts['word/numbering.xml']);
  assert.match(strFromU8(parts['word/numbering.xml']!), /<w:start w:val="1"\/>/);
  const again = await importDocx(exported, harness().options);
  assert.equal((again.snapshot.body as Obj).dataStream, snapshot.body.dataStream);
  assert.equal(Object.keys(again.snapshot.drawings as Obj).length, 1);
});

test('mixed run order, whitespace, tabs, soft/page breaks and UTF-16 offsets survive round trip', async () => {
  const bytes = packageDoc('<w:p><w:r><w:t xml:space="preserve"> A😀 </w:t><w:tab/><w:t>B</w:t><w:br/><w:t>C</w:t><w:br w:type="page"/><w:t>D</w:t></w:r></w:p>');
  const h = harness(), model = await importDocx(bytes, h.options), body = model.snapshot.body as Obj;
  assert.equal(body.dataStream, ' A😀 \tB\vC\fD\r\n'); assert.equal(body.paragraphs[0].startIndex, body.dataStream.length - 2);
  const again = await importDocx(await exportDocx(model, h.exportOptions), h.options);
  assert.equal((again.snapshot.body as Obj).dataStream, body.dataStream);
});

test('public text styles include East Asian font, underline, highlight, subscript and inherited paragraph formatting', async () => {
  const styles = `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="宋体"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading"><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr></w:style></w:styles>`;
  const bytes = packageDoc('<w:p><w:pPr><w:pStyle w:val="Heading"/></w:pPr><w:r><w:rPr><w:i/><w:u w:val="single"/><w:highlight w:val="yellow"/><w:vertAlign w:val="subscript"/></w:rPr><w:t>样式</w:t></w:r></w:p>', { 'word/styles.xml': styles }, `<Relationship Id="styles" Type="${R}/styles" Target="styles.xml"/>`);
  const h = harness(), model = await importDocx(bytes, h.options), body = model.snapshot.body as Obj, style = body.textRuns[0].ts;
  assert.equal(style.ff, 'Arial'); assert.equal(style.eastAsiaFontFamily, '宋体'); assert.equal(style.fs, 12);
  assert.equal(style.bl, 1); assert.equal(style.it, 1); assert.equal(style.ul.s, 1); assert.equal(style.bg.rgb, '#FFFF00'); assert.equal(style.va, 2);
  assert.equal(body.paragraphs[0].paragraphStyle.horizontalAlign, 2);
  const again = await importDocx(await exportDocx(model, h.exportOptions), h.options), s = (again.snapshot.body as Obj).textRuns[0].ts;
  for (const key of ['ff', 'eastAsiaFontFamily', 'fs', 'bl', 'it', 'ul', 'bg', 'va']) assert.deepEqual(s[key], style[key]);
});

test('horizontal table merge, explicit cell shading and basic borders are native/editable and exported', async () => {
  const bytes = packageDoc('<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="6" w:color="2266AA"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="1440"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:shd w:fill="FFFF00"/></w:tcPr><w:p><w:r><w:t>合并</w:t></w:r></w:p></w:tc></w:tr></w:tbl>');
  const h = harness(), model = await importDocx(bytes, h.options), table = Object.values(model.snapshot.tableSource as Obj)[0] as Obj;
  assert.equal(table.tableRows[0].tableCells[0].columnSpan, 2); assert.equal(table.tableRows[0].tableCells[0].backgroundColor.rgb, '#FFFF00');
  assert.equal(table.borderDefaults.top.width.v, 1);
  const output = unzipSync(await exportDocx(model, h.exportOptions));
  assert.match(strFromU8(output['word/document.xml']!), /w:gridSpan w:val="2"/);
  const again = await importDocx(zipSync(output), h.options), t = Object.values(again.snapshot.tableSource as Obj)[0] as Obj;
  assert.equal(t.tableRows[0].tableCells[0].columnSpan, 2); assert.equal(t.borderDefaults.top.color.rgb, '#2266AA');
});

test('character styles preserve paragraph font size, and edited native named styles export their inherited formatting', async () => {
  const styles = `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Big"><w:rPr><w:sz w:val="40"/></w:rPr></w:style><w:style w:type="character" w:styleId="Italic"><w:rPr><w:i/></w:rPr></w:style></w:styles>`;
  const bytes = packageDoc('<w:p><w:pPr><w:pStyle w:val="Big"/></w:pPr><w:r><w:rPr><w:rStyle w:val="Italic"/></w:rPr><w:t>样式继承</w:t></w:r></w:p>', { 'word/styles.xml': styles }, `<Relationship Id="styles" Type="${R}/styles" Target="styles.xml"/>`);
  const h = harness(), model = await importDocx(bytes, h.options), snapshot = model.snapshot as Obj;
  assert.equal(snapshot.body.textRuns[0].ts.fs, 20); assert.equal(snapshot.body.textRuns[0].ts.it, 1);
  snapshot.styles = { parent: { name: 'Parent', type: 1, textStyle: { fs: 24, ff: 'Arial' }, paragraphStyle: { horizontalAlign: 2 } },
    child: { name: 'Child', type: 1, basedOn: 'parent', textStyle: { bl: 1 } } };
  snapshot.body.paragraphs[0].styleId = 'child'; snapshot.body.textRuns = [];
  const result = await importDocx(await exportDocx(model, h.exportOptions), h.options), body = result.snapshot.body as Obj;
  assert.equal(body.textRuns[0].ts.fs, 24); assert.equal(body.textRuns[0].ts.ff, 'Arial'); assert.equal(body.textRuns[0].ts.bl, 1);
  assert.equal(body.paragraphs[0].paragraphStyle.horizontalAlign, 2);
});

test('bounded native data-URI images export without any remote fetch or asset read', async () => {
  const h = harness(), model = await importDocx(fixture, h.options), drawing = Object.values(model.snapshot.drawings as Obj)[0] as Obj;
  drawing.source = `data:image/png;base64,${Buffer.from(PNG).toString('base64')}`; delete drawing.assetId;
  const bytes = await exportDocx(model, { readAsset: async () => { throw new Error('No asset read is expected.'); } });
  assert.deepEqual(unzipSync(bytes)['word/media/image1.png'], PNG);
  drawing.source = 'https://outside.example/image.png';
  await assert.rejects(() => exportDocx(model, h.exportOptions), failure(422, 'UNSUPPORTED_OFFICE', /stored workspace asset/));
});

test('unsupported visible Word structures fail explicitly instead of returning an empty/flattened document', async () => {
  for (const body of ['<w:p><w:ins><w:r><w:t>tracked</w:t></w:r></w:ins></w:p>', '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>', '<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt>', '<w:p><w:pPr><w:sectPr/></w:pPr></w:p>', '<w:p><w:r><w:object/></w:r></w:p>']) {
    await assert.rejects(() => importDocx(packageDoc(body), harness().options), failure(422, 'UNSUPPORTED_OFFICE'));
  }
  const vertical = packageDoc('<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>');
  await assert.rejects(() => importDocx(vertical, harness().options), failure(422, 'UNSUPPORTED_OFFICE', /vMerge/));
  const header = packageDoc('<w:p/>', { 'word/header1.xml': `<w:hdr xmlns:w="${W}"><w:p/></w:hdr>` }, `<Relationship Id="header" Type="${R}/header" Target="header1.xml"/>`);
  await assert.rejects(() => importDocx(header, harness().options), failure(422, 'UNSUPPORTED_OFFICE', /header/));
});

test('DOCX linked resources, unsafe XML and relationship traversal are rejected', async () => {
  const h = harness();
  await assert.rejects(() => importDocx(packageDoc('<w:p/>', {}, `<Relationship Id="img" Type="${R}/image" TargetMode="External" Target="https://outside.example/a.png"/>`), h.options), failure(422, 'UNSUPPORTED_OFFICE', /Linked/));
  await assert.rejects(() => importDocx(packageDoc('<w:p/>', {}, `<Relationship Id="x" Type="${R}/styles" Target="../../outside.xml"/>`), h.options), failure(400, 'INVALID_OFFICE', /leaves the package/));
  const dtd = replacePart(packageDoc('<w:p/>'), 'word/document.xml', text => `<!DOCTYPE w:document [<!ENTITY test "danger">]>${text}`);
  await assert.rejects(() => importDocx(dtd, h.options), failure(400, 'INVALID_OFFICE', /DTD/));
  assert.throws(() => parseOfficeXml(strToU8('<w:document xmlns:w="wrong"/>'), 'document', W), failure(422, 'UNSUPPORTED_OFFICE'));
  assert.throws(() => parseOfficeXml(strToU8('<a>'.repeat(200) + '</a>'.repeat(200))), failure(413, 'OFFICE_LIMIT'));
});

test('OOXML allocation limits and ZIP CRC checks run before conversion', async () => {
  await assert.rejects(() => importDocx(new Uint8Array(OFFICE_LIMITS.archiveBytes + 1), harness().options), failure(413, 'OFFICE_LIMIT'));
  const corrupt = packageDoc('<w:p/>'); const view = new DataView(corrupt.buffer, corrupt.byteOffset, corrupt.byteLength);
  for (let i = 0; i < corrupt.length - 46; i++) if (view.getUint32(i, true) === 0x02014b50) { view.setUint32(i + 16, view.getUint32(i + 16, true) ^ 1, true); break; }
  await assert.rejects(() => importDocx(corrupt, harness().options), failure(400, 'INVALID_OFFICE'));
  const unsafe = zipSync({ ...unzipSync(packageDoc('<w:p/>')), '../escape.xml': strToU8('<x/>') });
  await assert.rejects(() => importDocx(unsafe, harness().options), failure(400, 'INVALID_OFFICE'));
});

function packagePpt(relationships = '', extra: Record<string, string> = {}): Uint8Array {
  const parts: Record<string, string> = {
    '[Content_Types].xml': `<Types xmlns="${TYPES}"><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${RELS}"><Relationship Id="root" Type="${R}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`,
    'ppt/presentation.xml': '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>',
    'ppt/_rels/presentation.xml.rels': `<Relationships xmlns="${RELS}">${relationships}</Relationships>`, ...extra,
  };
  return zipSync(Object.fromEntries(Object.entries(parts).map(([path, text]) => [path, strToU8(text)])));
}
test('PPTX gate accepts a normal package and safe hyperlinks without fetching resources', () => {
  assert.doesNotThrow(() => validatePptx(packagePpt()));
  assert.doesNotThrow(() => validatePptx(packagePpt(`<Relationship Id="link" Type="${R}/hyperlink" TargetMode="External" Target="https://example.com/docs"/>`)));
  assert.throws(() => validatePptx(packagePpt(`<Relationship Id="image" Type="${R}/image" TargetMode="External" Target="https://example.com/a.png"/>`)), failure(422, 'UNSUPPORTED_OFFICE'));
  assert.throws(() => validatePptx(packagePpt(`<Relationship Id="link" Type="${R}/hyperlink" TargetMode="External" Target="javascript:alert(1)"/>`)), failure(422, 'UNSUPPORTED_OFFICE'));
});
test('independent python-pptx fixture accepts legal id and r:id attributes without conflating namespaces', () => {
  assert.doesNotThrow(() => validatePptx(pptxFixture));
  const parts = unzipSync(pptxFixture), root = parseOfficeXml(parts['ppt/presentation.xml']!);
  const slides = officeChildren(root, 'sldIdLst')[0]!, first = officeChildren(slides, 'sldId')[0]!;
  assert.equal(officeAttribute(first, 'id'), '256'); assert.equal(officeAttribute(first, 'id', R), 'rId7');
  const duplicate = strToU8(`<a xmlns:x="urn:test" xmlns:y="urn:test" x:id="1" y:id="2"/>`);
  assert.throws(() => parseOfficeXml(duplicate), failure(400, 'INVALID_OFFICE', /duplicate expanded/));
});
test('PPTX gate rejects embedded OLE, audio/video and missing resource targets', () => {
  assert.throws(() => validatePptx(packagePpt('', { 'ppt/embeddings/object.bin': 'binary' })), failure(422, 'UNSUPPORTED_OFFICE'));
  assert.throws(() => validatePptx(packagePpt('', { 'ppt/slides/slide1.xml': '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:oleObj/></p:sld>' })), failure(422, 'UNSUPPORTED_OFFICE'));
  assert.throws(() => validatePptx(packagePpt('', { 'ppt/media/video.mp4': 'video' })), failure(422, 'UNSUPPORTED_OFFICE'));
  assert.throws(() => validatePptx(packagePpt(`<Relationship Id="missing" Type="${R}/slide" Target="slides/missing.xml"/>`)), failure(400, 'INVALID_OFFICE'));
});
