// CR-012 phases 5c and 5e: SmartArt (REQ-511) and altChunks (REQ-513) in the text model, over documents built here. The suite's
// own rows for both are held in text-extraction.test.mjs, and docx4j's text goldens hold every committed document with either;
// these are the shapes neither has. Every document's reading was held to docx4j 4f78b9c15's too when it was written
// (CR-012 section 36.6), alike but for the missing chunk's `package.missing_part`, which is CR-037's.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { Inspect, PlainText, Texts, WordprocessingMLPackage, FlatOpcPartStore } from '../dist/index.mjs';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE = 'application/vnd.openxmlformats-officedocument.';
const DOCX = `${OFFICE}wordprocessingml.document.main+xml`;
const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

const p = (t) => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const chunkAt = (id) => `<w:altChunk r:id="${id}"/>`;
const chunk = (id, name, contentType, content) => ({ id, name, type: `${R}/aFChunk`, contentType, content: typeof content === 'string' ? strToU8(content) : content });

/** A .docx: the body, and the main part's other parts, each its relationship's id, its name under word/, types and bytes. */
function docx(body, parts = [], extra = '') {
  const rels = (list) => `<Relationships xmlns="${RELS}">${list.map((x) => `<Relationship Id="${x.id}" Type="${x.type}" Target="${x.target ?? x.name}"/>`).join('')}</Relationships>`;
  const files = {
    '[Content_Types].xml': strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + `<Override PartName="/word/document.xml" ContentType="${DOCX}"/>`
      + parts.map((x) => `<Override PartName="/word/${x.name}" ContentType="${x.contentType}"/>`).join('') + '</Types>'),
    '_rels/.rels': strToU8(rels([{ id: 'rId1', type: `${R}/officeDocument`, name: 'word/document.xml' }])),
    'word/_rels/document.xml.rels': strToU8(rels(parts)),
    'word/document.xml': strToU8(`<w:document ${NS} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="${A}" xmlns:dgm="${DGM}"${extra}><w:body>${body}</w:body></w:document>`),
  };
  for (const x of parts) if (x.content !== undefined) files[`word/${x.name}`] = x.content;
  return zipSync(files, { mtime: new Date(1980, 0, 1) });
}

let written = 0;
/** The package, its bytes kept under $DUMP_CHUNKS too, for docx4j to read the same file. */
async function load(bytes) {
  if (process.env.DUMP_CHUNKS) {
    mkdirSync(process.env.DUMP_CHUNKS, { recursive: true });
    writeFileSync(join(process.env.DUMP_CHUNKS, `c${String(++written).padStart(2, '0')}.docx`), bytes);
  }
  return WordprocessingMLPackage.load(bytes);
}
const read = async (bytes, options = {}) => {
  const { blocks, warnings } = await Texts.of(await load(bytes), options);
  return { blocks: blocks.map((b) => [b.address, b.text]), warnings: warnings.map((w) => [w.kind, w.address, w.partName, w.contentType].filter((x) => x !== undefined)) };
};

// ---------------------------------------------------------------- plain text

test('a plain-text chunk is a paragraph for each line, at its place, whatever its line ends and its encoding', async () => {
  const utf16 = new Uint8Array([0xff, 0xfe, ...[...'naïve\r\nline'].flatMap((c) => [c.charCodeAt(0) & 0xff, c.charCodeAt(0) >> 8])]);
  const cases = [
    [strToU8('one\r\ntwo\rthree\nfour\n'), ['one', 'two', 'three', 'four']],
    [strToU8('one\n\n\ntwo'), ['one', '', '', 'two']],
    [new Uint8Array([0xef, 0xbb, 0xbf, ...strToU8('naïve')]), ['naïve']],
    [new Uint8Array([0x6e, 0x61, 0xef, 0x76, 0x65, 0x20, 0x93, 0x71, 0x94]), ['naïve “q”']],      // windows-1252: not UTF-8
    [utf16, ['naïve', 'line']],
    [new Uint8Array(0), []],
  ];
  for (const [content, lines] of cases) {
    const got = await read(docx(p('before') + chunkAt('c1') + p('after'), [chunk('c1', 'chunk.txt', 'text/plain', content)]));
    assert.deepEqual(got.blocks, [['body/0', 'before'], ...lines.map((l, i) => [`body/1/altchunk:0/${i}`, l]), ['body/2', 'after']]);
    assert.deepEqual(got.warnings, []);
  }
});

test('a chunk no reader here takes is said once, by its part and its declared type, and gives nothing', async () => {
  const kinds = [['a.htm', 'text/html'], ['b.xhtml', 'application/xhtml+xml'], ['c.mht', 'message/rfc822'], ['d.rtf', 'application/rtf'], ['e.bin', 'application/octet-stream']];
  const got = await read(docx(kinds.map((_, i) => chunkAt(`c${i}`)).join('') + p('after'),
    kinds.map(([name, ct], i) => chunk(`c${i}`, name, ct, '<html><body><p>LOST</p></body></html>'))));
  assert.deepEqual(got.blocks, [['body/5', 'after']]);
  assert.deepEqual(got.warnings, kinds.map(([name, ct], i) => ['altchunk.not_expanded', `body/${i}`, `/word/${name}`, ct]));
  // a declared type with parameters is given without them
  const typed = await read(docx(chunkAt('c1'), [chunk('c1', 'a.htm', 'text/html; charset=utf-8', '<p>x</p>')]));
  assert.deepEqual(typed.warnings, [['altchunk.not_expanded', 'body/0', '/word/a.htm', 'text/html']]);
});

// ---------------------------------------------------------------- a package one level down

const inner = docx(p('inner one') + `<w:tbl><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>${p('cell')}</w:tc></w:tr></w:tbl>` + chunkAt('n1') + p('inner two'),
  [chunk('n1', 'nested.txt', 'text/plain', 'NESTED')]);

test('a WordprocessingML chunk is read one level down, its own chunk not, the warning naming the outer chunk\'s part', async () => {
  const expected = [['body/0', 'before'], ['body/1/altchunk:0/body/0', 'inner one'], ['body/1/altchunk:0/body/1', 'cell'], ['body/1/altchunk:0/body/3', 'inner two'], ['body/2', 'after']];
  const got = await read(docx(p('before') + chunkAt('c1') + p('after'), [chunk('c1', 'chunk.docx', DOCX, inner)]));
  assert.deepEqual(got.blocks, expected);
  assert.deepEqual(got.warnings, [['altchunk.not_expanded', 'body/1/altchunk:0/body/2', '/word/chunk.docx', 'text/plain']]);
  assert.equal(PlainText.of(await Texts.of(await WordprocessingMLPackage.load(docx(chunkAt('c1'), [chunk('c1', 'chunk.docx', DOCX, inner)])))), 'inner one\ncell\ninner two\n');
  // the same package as Flat OPC, under application/xml, as docx4j and this package write a fragment
  const flat = `<?xml version="1.0"?><pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">${Object.entries(unzipSync(docx(p('flat'))))
    .filter(([name]) => name !== '[Content_Types].xml')
    .map(([name, bytes]) => `<pkg:part pkg:name="/${name}" pkg:contentType="${name.endsWith('.rels') ? 'application/vnd.openxmlformats-package.relationships+xml' : DOCX}"><pkg:xmlData>${new TextDecoder().decode(bytes)}</pkg:xmlData></pkg:part>`).join('')}</pkg:package>`;
  assert.ok(FlatOpcPartStore);
  assert.deepEqual((await read(docx(chunkAt('c1'), [chunk('c1', 'chunk.xml', 'application/xml', flat)]))).blocks, [['body/0/altchunk:0/body/0', 'flat']]);
});

test('a chunk that isn\'t a package it can read gives nothing and is said', async () => {
  for (const [name, ct, content] of [['bad.docx', DOCX, new Uint8Array([0x50, 0x4b, 3, 4, 0, 0])], ['bad.xml', 'application/xml', '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'],
    ['other.xml', 'application/xml', '<a>LOST</a>']]) {
    const got = await read(docx(chunkAt('c1') + p('after'), [chunk('c1', name, ct, content)]));
    assert.deepEqual(got, { blocks: [['body/1', 'after']], warnings: [['altchunk.not_expanded', 'body/0', `/word/${name}`, ct]] }, name);
  }
});

test('a chunk whose main part can\'t be read contributes nothing and its part is named (REQ-512\'s rule, one level down)', async () => {
  const files = unzipSync(inner);
  files['word/document.xml'] = strToU8(`<w:document ${NS}><w:body>${p('LOST')}`);
  const got = await read(docx(p('before') + chunkAt('c1') + p('after'), [chunk('c1', 'chunk.docx', DOCX, zipSync(files))]));
  assert.deepEqual(got.blocks, [['body/0', 'before'], ['body/2', 'after']]);
  assert.deepEqual(got.warnings.map(([kind, ...rest]) => [kind, rest.includes('/word/chunk.docx')]), [['content.not_read', true]]);
});

test('altchunks: false reads none, each said; a chunk the container lacks is said too', async () => {
  const parts = [chunk('c1', 'chunk.txt', 'text/plain', 'TEXT')];
  const off = await read(docx(chunkAt('c1') + p('after'), parts), { altchunks: false });
  assert.deepEqual(off, { blocks: [['body/1', 'after']], warnings: [['altchunk.not_expanded', 'body/0', '/word/chunk.txt', 'text/plain']] });
  const missing = await read(docx(chunkAt('c1') + p('after'), [{ ...parts[0], content: undefined }]));
  assert.deepEqual(missing.blocks, [['body/1', 'after']]);
  assert.deepEqual(missing.warnings.map((w) => w[0]).sort(), ['altchunk.not_expanded', 'package.missing_part']);
  assert.deepEqual(await read(docx(chunkAt('nope') + p('after'))), { blocks: [['body/1', 'after']], warnings: [] }, 'no such relationship');
});

test('a chunk\'s notes are its own, numbered from one, and the document\'s after it from one too', async () => {
  const footnotes = (text) => ({ id: 'f1', name: 'footnotes.xml', type: `${R}/footnotes`, contentType: `${OFFICE}wordprocessingml.footnotes+xml`,
    content: strToU8(`<w:footnotes ${NS}><w:footnote w:id="1">${p(text)}</w:footnote></w:footnotes>`) });
  const reference = (t) => `<w:p><w:r><w:t>${t}</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`;
  const nested = docx(reference('in the chunk'), [footnotes('the chunk\'s note')]);
  const outer = docx(chunkAt('c1') + reference('in the document'), [chunk('c1', 'chunk.docx', DOCX, nested), footnotes('the document\'s note')]);
  assert.equal(PlainText.of(await Texts.of(await load(outer))),
    'in the chunk[1]\n[1]the chunk\'s note\nin the document[1]\n[1]the document\'s note\n');
});

test('the inspector gives a finding in a chunk its address there, and the outline leaves chunks out', async () => {
  const secret = docx(`<w:p><w:r><w:t>shown</w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:t>SECRET</w:t></w:r></w:p>`);
  const pkg = await load(docx(p('before') + chunkAt('c1'), [chunk('c1', 'chunk.docx', DOCX, secret)]));
  const { findings } = await Inspect.of(pkg);
  const hidden = findings.filter((f) => f.kind === 'text.hidden');
  assert.deepEqual(hidden.map((f) => [f.excerpt, f.address]), [['SECRET', 'body/1/altchunk:0/body/0']]);
  assert.deepEqual((await (await pkg.getBody()).outline()).paragraphs.map((x) => x.address), ['body/0']);
});

// ---------------------------------------------------------------- SmartArt

const relIds = '<w:p><w:r><w:t>anchor</w:t></w:r><w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="Diagram 1"/><a:graphic><a:graphicData uri="' + DGM
  + '"><dgm:relIds r:dm="d1" r:lo="d2" r:qs="d3" r:cs="d4"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
const point = (id, text, type = '') => `<dgm:pt modelId="${id}"${type && ` type="${type}"`}><dgm:prSet/><dgm:spPr/>${text === undefined ? ''
  : `<dgm:t><a:bodyPr/>${text.map((t) => `<a:p>${t === '' ? '' : `<a:r><a:t>${t}</a:t></a:r>`}</a:p>`).join('')}</dgm:t>`}</dgm:pt>`;
const link = (id, from, to, ord, type = '') => `<dgm:cxn modelId="${id}"${type && ` type="${type}"`} srcId="${from}" destId="${to}" srcOrd="${ord}" destOrd="0"/>`;
const diagram = (points, links) => ({ id: 'd1', name: 'diagrams/data1.xml', type: `${R}/diagramData`, contentType: `${OFFICE}drawingml.diagramData+xml`,
  content: strToU8(`<dgm:dataModel xmlns:dgm="${DGM}" xmlns:a="${A}"><dgm:ptLst>${points}</dgm:ptLst><dgm:cxnLst>${links}</dgm:cxnLst><dgm:bg/><dgm:whole/></dgm:dataModel>`) });

/** doc > (B > B1), A: stored A first, its order last; a transition, an assistant, an empty node, two paragraphs in one. */
const POINTS = point(10, undefined, 'doc') + point(1, ['A']) + point(2, ['B', 'B again']) + point(3, ['B1']) + point(4, ['TRANSITION'], 'parTrans') + point(5, ['Assistant'], 'asst') + point(6, ['', ''])
  + point(7, ['ORPHAN']);
const LINKS = link(20, 10, 1, 2) + link(21, 10, 2, 0) + link(22, 2, 3, 0) + link(23, 10, 5, 1) + link(24, 10, 6, 3) + link(25, 1, 3, 0, 'presOf');

test('SmartArt is its points\' text in the diagram\'s order, a line each, after the paragraph that holds it', async () => {
  const got = await read(docx(p('before') + relIds + p('after'), [diagram(POINTS, LINKS)]));
  assert.deepEqual(got.blocks, [['body/0', 'before'], ['body/1', 'anchor'], ...['B', 'B again', 'B1', 'Assistant', 'A'].map((t, i) => [`body/1/smartart:0/${i}`, t]), ['body/2', 'after']]);
  assert.deepEqual(got.warnings, []);
  const off = await read(docx(relIds, [diagram(POINTS, LINKS)]), { smartart: false });
  assert.deepEqual(off, { blocks: [['body/0', 'anchor']], warnings: [] });
});

test('SmartArt whose data part can\'t be read gives nothing and is said; a cycle in its links ends', async () => {
  const broken = { ...diagram('', ''), content: strToU8('<dgm:dataModel') };
  const got = await read(docx(relIds + p('after'), [broken]));
  assert.deepEqual(got.blocks, [['body/0', 'anchor'], ['body/1', 'after']]);
  assert.deepEqual(got.warnings, [['content.not_read', 'body/0', '/word/diagrams/data1.xml']]);
  const cycle = await read(docx(relIds, [diagram(point(10, undefined, 'doc') + point(1, ['A']) + point(2, ['B']), link(20, 10, 1, 0) + link(21, 1, 2, 0) + link(22, 2, 1, 0))]));
  assert.deepEqual(cycle.blocks.map(([, t]) => t), ['anchor', 'A', 'B']);
});

test('SmartArt in a chunk, a header\'s chunk, and one chunk in two places', async () => {
  const nested = docx(relIds, [diagram(POINTS, LINKS)]);
  const got = await read(docx(chunkAt('c1') + chunkAt('c1'), [chunk('c1', 'chunk.docx', DOCX, nested)]));
  assert.deepEqual(got.blocks.map(([a]) => a).filter((a) => a.endsWith('/smartart:0/0')), ['body/0/altchunk:0/body/0/smartart:0/0', 'body/1/altchunk:0/body/0/smartart:0/0']);
  const header = { id: 'h1', name: 'header1.xml', type: `${R}/header`, contentType: `${OFFICE}wordprocessingml.header+xml`, content: strToU8(`<w:hdr ${NS}>${chunkAt('c1')}${p('header')}</w:hdr>`) };
  const files = unzipSync(docx(`${p('body')}<w:sectPr><w:headerReference w:type="default" r:id="h1"/></w:sectPr>`, [header]));
  files['word/_rels/header1.xml.rels'] = strToU8(`<Relationships xmlns="${RELS}"><Relationship Id="c1" Type="${R}/aFChunk" Target="chunk.txt"/></Relationships>`);
  files['word/chunk.txt'] = strToU8('in the header');
  files['[Content_Types].xml'] = strToU8(new TextDecoder().decode(files['[Content_Types].xml']).replace('</Types>', '<Override PartName="/word/chunk.txt" ContentType="text/plain"/></Types>'));
  assert.deepEqual((await read(zipSync(files), { include: 'headers' })).blocks, [['header:h1/0/altchunk:0/0', 'in the header'], ['header:h1/1', 'header'], ['body/0', 'body']]);
});

test('a reading leaves the chunk, the diagram and the package as they were', async () => {
  const source = docx(relIds + chunkAt('c1'), [diagram(POINTS, LINKS), chunk('c1', 'chunk.docx', DOCX, inner)]);
  const pkg = await WordprocessingMLPackage.load(source);
  await Texts.of(pkg, {});
  const before = unzipSync(await (await WordprocessingMLPackage.load(source)).save()), after = unzipSync(await pkg.save());
  assert.deepEqual(Object.keys(after), Object.keys(before));
  for (const name of Object.keys(before)) assert.ok(Buffer.from(after[name]).equals(Buffer.from(before[name])), name);
});
