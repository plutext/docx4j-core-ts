// CR-012 section 27: the text model reads a control bound to custom XML as Word 365 shows it (WD REQ-509; docx4j's CR-072 and CR-106,
// and the portfolio's policy of 2026-12-30, docs/bound_controls_round_more_than_one_value.md). A control round one value's place reads
// as the value, a date in its format, a list's item by its text, a check box as its character; one round more (a row, several cells, a
// larger table, a table with something beside it, a cell holding a table, other controls) as what is stored, with
// sdt.binding_differs, and at repair: 'word' as Word's repair leaves it; a repeating section as an item for each node.
// bound-reading/ has the documents, its README.md where each came from. docx4j's BoundControlTextTest, LinkedPlaceTest and
// XPathEnhancerTest are mirrored where they read.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile, readdir } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { zipSync, strToU8 } from 'fflate';
import { WordprocessingMLPackage, Texts, PlainText, MarkdownExporter, Inspect } from '../dist/index.mjs';
import { enhanceXPath, repeatXPathBase } from '../dist/model/customxml/repeatXPath.mjs';

const dir = new URL('bound-reading/', import.meta.url);
const bytes = async (name) => new Uint8Array(await readFile(new URL(name, dir)));
const load = async (name, repair) => WordprocessingMLPackage.load(await bytes(name), repair ? { repair } : {});
const MODES = ['refuse', 'all', 'word'];
const differs = (result) => result.warnings.filter((w) => w.kind === 'sdt.binding_differs').length;
const repaired = (result) => result.metadata.get?.('repaired') ?? result.metadata.repaired;
/** What the inspector says is stored and not read (`sdt.stored_surface`). */
const stale = async (pkg) => (await Inspect.of(pkg)).findings.filter((f) => f.kind === 'sdt.stored_surface').map((f) => f.excerpt);

/** Paragraphs and rows with a slash after each, a row's cells in brackets (LinkedPlaceTest's `text`). */
function shapeOf(result) {
  let out = '';
  for (const block of result.blocks) {
    if (block.kind !== 'TABLE') out += `${block.text}/`;
    for (const row of block.rows) out += `[${row.cells.map((cell) => cell.blocks.map((b) => b.text).join('')).join(',')}]/`;
  }
  return out;
}

/** A round's word.tsv: each file, whether Word opened it silently, and its save's text. */
async function wordOf(name) {
  const [, ...lines] = (await readFile(new URL(name, dir), 'utf8')).trimEnd().split('\n');
  return lines.map((line) => { const [shape, opened, text] = line.split('\t'); return { shape, silent: opened === 'silent', text: JSON.parse(text) }; });
}

test('the documents are the ones their sources hold', async () => {
  const sums = (await readFile(new URL('SHA1SUMS', dir), 'utf8')).trim().split('\n').map((line) => line.split(/\s+\*?/));
  assert.equal(sums.length, 69);
  for (const [sum, name] of sums) assert.equal(createHash('sha1').update(await bytes(name)).digest('hex'), sum, name);
});

// ------------------------------------------------------------------ against Word 365's saves

test('each probe reads as what Word 365 showed: the text its own save of it stores', async () => {
  const stored = new URL('store-items/', import.meta.url);
  const PROBES = [
    ...['bind-typed', 'bind-props', 'bind-repeating', 'bind-repeating-ns0', 'bind-repeating-zero', 'bind-rich-explicit', 'bind-rich-flatopc', 'opendope-template']
      .map((name) => [name, new URL(`word365/${name}.docx`, dir), new URL(`word365/${name}-word365.docx`, dir)]),
    ...[['bind-plain', 'bind-plain'], ['bind-plain-no-part', 'bind-plain-no-part'], ['bind-plain-two-parts', 'bind-plain-two-parts'],
      ['typed-controls-dates', 'bind-typed-formats'], ['typed-controls-twelve', 'bind-typed-twelve']]
      .map(([probe, save]) => [save, new URL(`${probe}.docx`, stored), new URL(`${save}-word365.docx`, stored)]),
  ];
  const differ = {};
  for (const [name, probe, save] of PROBES) {
    const read = async (url, options) => (await Texts.plainText(await WordprocessingMLPackage.load(new Uint8Array(await readFile(url))), { include: ['headers', 'footers'], ...options })).split('\n');
    const ours = await read(probe);
    const word = await read(save, { bindings: 'surface' });
    assert.equal(ours.length, word.length, name);
    const lines = ours.flatMap((line, i) => (line === word[i] ? [] : [`${line.split(/[ :]/)[0]} ${line.split(': ').pop()} | ${word[i].split(': ').pop()}`]));
    if (lines.length > 0) differ[name] = lines;
  }
  // nine alike; the other four are these. A stored time is read as stored (D2), where Word showed it in the PC's zone, UTC+11, and
  // draws an empty date's prompt as five spaces; B1 was typed into during the run; and bind-repeating's empty items are a fault of
  // Word's, which rewrote their bindings with a prefix it doesn't declare
  assert.deepEqual(differ, {
    'bind-plain': ['B1 B1_XML_VALUE (end) | B1 typed something (end)'],
    'bind-repeating': ['Item RS_ITEM_A | RS_ITEM_STALE', 'Item RS_ITEM_B |      ', 'Item RS_ITEM_C |      '],
    'bind-typed-formats': ['DF2 3:05 PM (end) | 2:05 AM (end)', 'DF3 12:05 PM (end) | 11:05 PM (end)', 'DF4 15:05 (end) | 02:05 (end)', 'DF10  (end) |       (end)'],
    'bind-typed-twelve': ['TW1 1:05 AM (end) | 12:05 PM (end)', 'TW2 01:05 PM (end) | 12:05 AM (end)', 'TW5 12:05 PM 22 Oct (end) | 4:05 AM 23 Oct (end)', 'TW6 01:05 (end) | 12:05 (end)'],
  });
});

test('controls round more than one value, dates, lists and nested controls, at repair: word: the text of Word 365\'s own repair', async () => {
  // Word joined what followed to the value in three of these, and draws an empty control's prompt as five spaces: not followed
  const NOT_FOLLOWED = new Set(['w15r-cells', 'w15r-row', 'w15r-tbl', 'w15r-empty', 'w15r-empty-plc']);
  let seen = 0;
  for (const [round, fileOf] of [
    ['cr049-e/word.tsv', (s) => (s.startsWith('w15r-') && !s.includes('empty') ? `linked-place/${s}.docx` : s.startsWith('mark-') ? `../bound-cells/marks/${s}.docx` : `cr049-e/${s}.docx`)],
    ['linked-place/word-cr014-nc.tsv', (s) => `linked-place/nested-${s}.docx`],
  ]) {
    for (const word of await wordOf(round)) {
      const pkg = await load(fileOf(word.shape), 'word');
      const text = await Texts.plainText(pkg);
      seen++;
      if (NOT_FOLLOWED.has(word.shape)) assert.notEqual(text, word.text, `${word.shape} now agrees: take it out of the list`);
      else assert.equal(text, word.text, word.shape);
    }
  }
  assert.equal(seen, 43);
});

/** LinkedPlaceTest's EXPECTED: the file, what is read by default (undefined where that is the same), what Word's repair leaves. */
const EXPECTED = [
  ['tbl', '[OLD1,OLD2]/[OLD3,OLD4]', '[NEWVALUE]'],
  ['tbl-rich', '[OLD1,OLD2]/[OLD3,OLD4]', '[NEWVALUE]'],
  ['tbl-first', '[NEWVALUE,KEEP2]/[KEEP3,KEEP4]', '[NEWVALUE]'],
  ['tbl-merged', '[OLD1]/[OLD3,OLD4]', '[NEWVALUE]'],
  ['tbl-para', '[OLD1,OLD2]/[OLD3,OLD4]/OLD5', 'NEWVALUE'],
  ['para-tbl-one', 'OLD1/[OLD2]', '[NEWVALUE]'],
  ['tbl-one-para', '[OLD1]/OLD2', 'NEWVALUE'],
  ['tc-nested', '[HEADA,HEADB]/[OLD1OLD2,RIGHT]/[LASTA,LASTB]', '[HEADA,HEADB]/[NEWVALUE,RIGHT]/[LASTA,LASTB]'],
  ['w15r-row', '[HEADA,HEADB]/[OLD1,OLD2]/[LASTA,LASTB]', '[HEADA,HEADB]/[NEWVALUE]/[LASTA,LASTB]'],
  ['w15r-cells', '[HEADA,HEADB]/[OLD1,OLD2]/[LASTA,LASTB]', '[HEADA,HEADB]/[NEWVALUE]/[LASTA,LASTB]'],
  ['w15r-tbl', '[OLD1,OLD2]/[OLD3,OLD4]', '[NEWVALUE]'],
  ['w15r-block', 'INNERNEW', 'OUTERNEW'],
  ['tbl-one-old', undefined, '[NEWVALUE]'],
  ['block-one-w15', undefined, 'NEWVALUE'],
  ['tc-two-w15', undefined, '[HEADA,HEADB]/[NEWVALUE,RIGHT]/[LASTA,LASTB]'],
  ['nested-block-none', undefined, 'INNERNEW'],
  ['nested-block-text', undefined, 'INNERNEW'],
  ['nested-para-none', 'OUTPRE INNERNEW OUTPOST', 'OUTERNEW'],
  ['nested-para-text', 'OUTPRE INNERNEW OUTPOST', 'OUTERNEW'],
  ['nested-para-rich', 'OUTPRE INNERNEW OUTPOST', 'OUTERNEW'],
  ['nested-paras-none', 'INNERNEW/SECONDNEW', 'OUTERNEW'],
  ['nested-inner-unbound', 'OUTPRE INNEROLD OUTPOST', 'OUTERNEW'],
  ['nested-run-none', 'Start OUTPRE INNERNEW OUTPOST end', 'Start OUTERNEW end'],
  ['nested-run-text', 'Start OUTPRE INNERNEW OUTPOST end', 'Start OUTERNEW end'],
  ['nested-run-rich', 'Start OUTPRE INNERNEW OUTPOST end', 'Start OUTERNEW end'],
  ['nested-cell-none', '[HEADA,HEADB]/[OUTPRE INNERNEW OUTPOST,RIGHT]/[LASTA,LASTB]', '[HEADA,HEADB]/[OUTERNEW,RIGHT]/[LASTA,LASTB]'],
  ['nested-row-text', '[HEADA,HEADB]/[LAB1,INNERNEW]/[LASTA,LASTB]', '[HEADA,HEADB]/[OUTERNEW]/[LASTA,LASTB]'],
  ['nested-tbl-none', '[LAB1,INNERNEW]/[LAB2,SECONDNEW]', '[OUTERNEW]'],
  ['nested-tbl-text', '[LAB1,INNERNEW]/[LAB2,SECONDNEW]', '[OUTERNEW]'],
  ['nested-tbl-one', '[OUTPRE INNERNEW OUTPOST]', '[OUTERNEW]'],
  ['nested-same-para', undefined, 'OUTPRE INNERNEW OUTPOST'],
  ['nested-parent-para', undefined, 'OUTPRE INNERNEW OUTPOST'],
  ['nested-unbound-none-para', undefined, 'OUTPRE INNERNEW OUTPOST'],
];
/** Between a file's first and last lines, which its name and "After." are. */
function between(name, text) {
  const before = `Before ${name.replace('nested-', '').replace(/^(para-tbl-one|tbl-one-para|w15r-.*)$/, 'new-$1')}./`;
  assert.ok(text.startsWith(before) && text.endsWith('/After./'), `${name}: ${text}`);
  return text.slice(before.length, -'/After./'.length);
}

test('LinkedPlaceTest: what each shape reads as, in each repair mode; flagged, never refused, and the package not changed', async () => {
  for (const [name, stored, word] of EXPECTED) {
    for (const mode of MODES) {
      const pkg = await load(`linked-place/${name}.docx`, mode);
      const result = await Texts.of(pkg);
      assert.equal(between(name, shapeOf(result)), mode === 'word' ? word : stored ?? word, `${name}, ${mode}`);
      if (stored !== undefined) assert.ok(differs(result) >= 1, `${name}, ${mode}: the difference is said`);
      // round one control alone Word's repair leaves the text there is, and is followed all the same
      assert.equal(repaired(result), mode === 'word' && (stored !== undefined || name.startsWith('nested-block-')) ? 'word' : 'none', `${name}, ${mode}`);
      assert.equal(pkg.getMainDocumentPart().isUnmarshalled, false, `${name}: read, and nothing in the package changed`);
    }
  }
});

test('the policy\'s rule 6: the text read before the binding fills a document is the text after it, over the rounds\' files', async () => {
  const others = new URL('bound-cells/', import.meta.url);
  const files = [];
  for (const [base, sub] of [[dir, 'linked-place/'], [dir, 'cr049-e/'], [others, 'w0/'], [others, 'w2/'], [others, 'kinds/'], [others, 'marks/']]) {
    for (const f of await readdir(new URL(sub, base))) if (f.endsWith('.docx') && !f.endsWith('.word.docx')) files.push([`${sub}${f}`.replace('.docx', ''), new URL(`${sub}${f}`, base)]);
  }
  const differ = [];
  for (const [name, url] of files) {
    const pkg = await WordprocessingMLPackage.load(new Uint8Array(await readFile(url)));
    const before = await Texts.plainText(pkg);
    await pkg.customXmlParts.load();
    await pkg.customXmlParts.applyBindings();
    if (await Texts.plainText(pkg, { bindings: 'surface' }) !== before) differ.push(name);
  }
  assert.equal(files.length, 118);
  // the binding writes a prompt over an empty value (CR-002 section 63), which is no value to read
  assert.deepEqual(differ.sort(), ['cr049-e/w15r-empty', 'cr049-e/w15r-empty-plc', 'w0/tc-empty', 'w0/tc-empty-plc']);
});

// ------------------------------------------------------------------ made documents (BoundControlTextTest)

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
  + ' xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 w15"';
const ID = '{5AAF8B4F-0D3C-4E0E-9D7B-1C6A2B1E7F00}';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relationships = (...list) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;

function document(body, xml, repair) {
  const parts = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
      + '<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>',
    '_rels/.rels': relationships(['officeDocument', 'word/document.xml']),
    'word/document.xml': `<w:document ${NS}><w:body>${body}</w:body></w:document>`,
    'word/styles.xml': `<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style></w:styles>`,
    'word/_rels/document.xml.rels': relationships(['customXml', '../customXml/item1.xml'], ['styles', 'styles.xml']),
    'customXml/item1.xml': xml,
    'customXml/_rels/item1.xml.rels': relationships(['customXmlProps', 'itemProps1.xml']),
    'customXml/itemProps1.xml': `<ds:datastoreItem ds:itemID="${ID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>`,
  };
  return WordprocessingMLPackage.load(zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, strToU8(v)]))), repair ? { repair } : {});
}
const binding = (prefix, xpath) => `<${prefix}:dataBinding w:prefixMappings="" w:xpath="${xpath}" w:storeItemID="${ID}"/>`;
const control = (type, xpath, content, prefix = 'w') => `<w:sdt><w:sdtPr>${type}${binding(prefix, xpath)}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const section = (xpath, ...items) => `<w:sdt><w:sdtPr>${binding('w15', xpath)}<w15:repeatingSection/></w:sdtPr><w:sdtContent>`
  + `${items.map((item) => `<w:sdt><w:sdtPr><w15:repeatingSectionItem/></w:sdtPr><w:sdtContent>${item}</w:sdtContent></w:sdt>`).join('')}</w:sdtContent></w:sdt>`;
const p = (runs) => `<w:p>${runs}</w:p>`;
const r = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const TBL = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid>';
const tc = (text) => `<w:tc>${p(r(text))}</w:tc>`;
const tr = (...cells) => `<w:tr>${cells.map(tc).join('')}</w:tr>`;
const bound = (content) => control('<w:text/>', '/a/v', content);
const text = async (pkg, options) => Texts.plainText(pkg, options);

/** What a body reads as in each mode: its shape, whether the difference is said, and `repaired`; and the inspector agreeing. */
async function reads(body, value, stored, word) {
  for (const mode of MODES) {
    const xml = `<a><v>${value}</v></a>`;
    const result = await Texts.of(await document(body, xml, mode));
    const shape = shapeOf(result);
    assert.equal(`${shape} ${differs(result) > 0} ${repaired(result)}`, mode === 'word' ? word : stored, mode);
    // the inspector says the stored text is unseen just where it isn't what is read
    assert.equal((await stale(await document(body, xml, mode))).length > 0, differs(result) > 0 && !shape.includes('OLD'), `${mode}: ${shape}`);
  }
}

test('BoundControlTextTest: round several cells, a row or a table, the stored text, flagged; at repair: word the value in one cell', async () => {
  const after = `</w:tbl>${p(r('after'))}`;
  await reads(TBL + tr('A', 'B') + bound(tr('OLD1', 'OLD2')) + tr('C', 'D') + after, 'NEW',
    '[A,B]/[OLD1,OLD2]/[C,D]/after/ true none', '[A,B]/[NEW]/[C,D]/after/ true word');
  await reads(TBL + tr('A') + bound(tr('OLD1')) + after, 'NEW', '[A]/[OLD1]/after/ true none', '[A]/[NEW]/after/ true word');
  await reads(TBL + tr('A', 'B') + bound(tr('OLD1', 'OLD2') + tr('OLD3', 'OLD4')) + after, 'NEW',
    '[A,B]/[OLD1,OLD2]/[OLD3,OLD4]/after/ true none', '[A,B]/[NEW]/after/ true word');
  await reads(`${TBL}<w:tr>${bound(tc('OLD1') + tc('OLD2'))}${tc('beside')}</w:tr>${after}`, 'NEW',
    '[OLD1,OLD2,beside]/after/ true none', '[NEW,beside]/after/ true word');
  await reads(`${bound(`${TBL}${tr('OLD1', 'OLD2')}${tr('OLD3', 'OLD4')}</w:tbl>`)}${p(r('after'))}`, 'NEW',
    '[OLD1,OLD2]/[OLD3,OLD4]/after/ true none', '[NEW]/after/ true word');
  await reads(`${bound(`${TBL}${tr('NEW', 'OLD2')}</w:tbl>`)}${p(r('after'))}`, 'NEW', '[NEW,OLD2]/after/ true none', '[NEW]/after/ true word');
  await reads(`${bound(`${TBL}${tr('OLD1', 'OLD2')}</w:tbl>${p(r('OLD3'))}`)}${p(r('after'))}`, 'NEW', '[OLD1,OLD2]/OLD3/after/ true none', 'NEW/after/ true word');
});

test('BoundControlTextTest: round one cell, or a table of one, the value with no repair, the table kept and its paragraph at its own address', async () => {
  await reads(`${TBL}<w:tr>${bound(tc('OLD1'))}${tc('beside')}</w:tr></w:tbl>${p(r('after'))}`, 'NEW', '[NEW,beside]/after/ true none', '[NEW,beside]/after/ true none');
  const table = `${bound(`${TBL}${tr('OLD1')}</w:tbl>`)}${p(r('after'))}`;
  await reads(table, 'NEW', '[NEW]/after/ true none', '[NEW]/after/ true none');
  const [block] = (await Texts.of(await document(table, '<a><v>NEW</v></a>'))).blocks;
  assert.equal(block.kind, 'TABLE');
  assert.equal(block.rows[0].cells[0].blocks[0].address, 'body/0/0/0/0/0');
  const cell = `${TBL}<w:tr>${control('', '/a/v', `<w:tc>${p(r('old'))}${p(r('older'))}</w:tc>`)}${tc('beside')}</w:tr></w:tbl>${p('')}`;
  assert.match(await text(await document(cell, '<a><v>new</v></a>')), /^new\tbeside\n/);
  for (const options of [undefined, { bindings: 'surface' }]) {
    const [cells] = (await Texts.of(await document(cell, '<a><v>new</v></a>'), options)).blocks;
    assert.equal(cells.rows[0].cells[0].blocks[0].address, 'body/0/0/0/0/0');
  }
});

test('BoundControlTextTest: where the stored text is the value already, or a placeholder shows, Word keeps the cells', async () => {
  const after = `</w:tbl>${p(r('after'))}`;
  await reads(TBL + tr('A', 'B') + bound(tr('NEW', '')) + after, 'NEW', '[A,B]/[NEW,]/after/ false none', '[A,B]/[NEW,]/after/ false none');
  await reads(TBL + tr('A', 'B') + control('<w:showingPlcHdr/><w:text/>', '/a/v', tr('click', 'here')) + after, '',
    '[A,B]/[click,here]/after/ false none', '[A,B]/[click,here]/after/ false none');
  await reads(TBL + tr('A', 'B') + bound(tr('OLD1', 'OLD2')) + after, '', '[A,B]/[OLD1,OLD2]/after/ true none', '[A,B]/[]/after/ true word');
});

test('a block control\'s value is one paragraph at the control\'s address, with its first paragraph\'s style, id and number; its source the control', async () => {
  const pkg = await document(control('', '/a/v', `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>${r('old')}</w:p>${p(r('older'))}`), '<a><v>new</v></a>');
  const { blocks } = await Texts.of(pkg);
  assert.deepEqual(blocks.map((b) => [b.address, b.text, b.style]), [['body/0', 'new', 'Heading2']]);
  assert.equal(blocks[0].source.TYPE_NAME, 'org_docx4j_wml.SdtBlock');
  assert.equal(await MarkdownExporter.export(pkg), '## new\n');
  // one holding nothing, and an empty value with no placeholder, which is an empty paragraph
  assert.deepEqual((await Texts.of(await document(control('<w:text/>', '/a/v', ''), '<a><v>new</v></a>'))).blocks.map((b) => [b.address, b.text]), [['body/0', 'new']]);
  assert.equal(await text(await document(control('', '/a/v', p(r('old'))) + p(r('after')), '<a><v/></a>')), '\nafter\n');
});

test('BoundControlTextTest: the ones left as stored: OpenDoPE\'s XHTML and Word documents, a picture, a whole document by w15:dataBinding, a position condition', async () => {
  const xml = '<a><v>VALUE</v></a>';
  const w15 = (type) => p(control(type, '/a/v', r('old'), 'w15'));
  for (const type of ['<w:tag w:val="od:xpath=x1&amp;od:ContentType=application/xhtml+xml"/>', '<w:tag w:val="od:xpath=x1&amp;od:progid=Word.Document"/>', '<w:picture/>', '<w:tag w:val="od:RptPosCon=c1"/>']) {
    assert.equal(await text(await document(p(control(type, '/a/v', r('old'))), xml)), 'old\n', type);
  }
  assert.equal(await text(await document(w15(''), xml)), 'VALUE\n', 'Word shows plain text linked so');
  assert.deepEqual(await stale(await document(w15(''), xml)), ['old'], 'its stored text is unseen');
  const flat = '<a><v>&lt;pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"/></v></a>';
  assert.equal(await text(await document(w15(''), flat)), 'old\n');
  assert.equal(await text(await document(w15('<w:richText/>'), xml)), 'old\n');
  assert.equal(await text(await document(p(control('', '/a/other', r('old'))), xml)), 'old\n', 'no such node');
  assert.equal(await text(await document(p(control('', '/a/v[', r('old'))) + p(control('', '/a/v', r('old'))), xml)), 'old\nVALUE\n', 'an XPath that can\'t be evaluated is that control\'s alone');
  assert.match(await text(await load('w15-linked-document.docx')), /\nRT1_STALE_SURFACE\n/);
  // by w:dataBinding the same markup is shown as text, as Word shows it
  assert.match(await text(await load('word365/bind-rich-flatopc.docx')), /<pkg:package .*RT1_FLATOPC_VALUE/);
});

test('a typed control: a date by its language, a list\'s item, a check box\'s characters; what is no date, item or tick', async () => {
  const xml = '<a><d>2026-10-22</d><t>2026-10-22T15:05:00Z</t><bad>not-a-date</bad><v>c2</v><free>free</free><on>1</on><off>yes</off><odd>true\n</odd></a>';
  const date = (format, lid) => `<w:date><w:dateFormat w:val="${format}"/>${lid ? `<w:lid w:val="${lid}"/>` : ''}</w:date>`;
  const list = (name) => `<w:${name}><w:listItem w:displayText="Second" w:value="c2"/><w:listItem w:value="free"/></w:${name}>`;
  const box = '<w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="00FE" w14:font="Wingdings"/><w14:uncheckedState w14:val="00A8" w14:font="Wingdings"/></w14:checkbox>';
  const CASES = [
    [date('d MMMM yyyy', 'de-DE'), '/a/d', '22 Oktober 2026'],
    [date('d MMMM yyyy'), '/a/d', '22 octobre 2026'],                  // the document's default language
    [date('HH:mm', 'en-AU'), '/a/t', '15:05'],                          // as stored, in every zone (D2)
    [date('d MMMM yyyy', 'en-AU'), '/a/bad', 'not-a-date'],
    ['<w:date/>', '/a/d', 'old'],                                       // no format: what it shows can't be said
    [list('dropDownList'), '/a/v', 'Second'],
    [list('comboBox'), '/a/v', 'Second'],
    [list('comboBox'), '/a/free', 'free'],                              // an item with no display text
    [list('dropDownList'), '/a/bad', 'not-a-date'],
    ['<w14:checkbox/>', '/a/on', '\u2612'],
    ['<w14:checkbox/>', '/a/off', '\u2610'],
    [box, '/a/on', '\u00FE'],
    [box, '/a/off', '\u00A8'],
    ['<w14:checkbox/>', '/a/odd', 'old'],                               // Word leaves the box as it is (docx4j-python's cr014-cb)
  ];
  for (const [type, xpath, expected] of CASES) {
    const pkg = await document(p(control(type, xpath, r('old'))), xml);
    assert.equal(await text(pkg), `${expected}\n`, `${type} ${xpath}`);
    assert.equal(await text(pkg, { bindings: 'surface' }), 'old\n');
    assert.equal(differs(await Texts.of(pkg)), expected === 'old' ? 0 : 1);
    assert.equal((await stale(pkg)).length, expected === 'old' ? 0 : 1, 'the inspector agrees');
  }
  // a box in a symbol font that shows its state already
  const shown = await document(p(control(box, '/a/off', '<w:r><w:sym w:font="Wingdings" w:char="00A8"/></w:r>')), xml);
  assert.deepEqual([await text(shown), differs(await Texts.of(shown))], ['\u00A8\n', 0]);
});

test('a filled document has nothing to say: no sdt.binding_differs, no sdt.stored_surface', async () => {
  const pkg = await load('word365/bind-typed.docx');
  assert.equal((await stale(pkg)).length, 4);
  assert.equal(differs(await Texts.of(pkg)), 4);
  await pkg.customXmlParts.load();
  await pkg.customXmlParts.applyBindings();
  assert.deepEqual(await stale(pkg), []);
  assert.equal(differs(await Texts.of(pkg)), 0);
});

test('a line feed in the value of a control that isn\'t multi-line is read, as docx4j reads it, where Word 365 runs the lines together: a known difference', async () => {
  // Word 365: docx4j's MultiLineBindingTest (ML1, ML3) and check 56 here (`start1\r\nNEWPARA1` shown as start1NEWPARA1)
  const pkg = await document(p(control('<w:text/>', '/a/v', r('old'))), '<a><v>one\ntwo</v></a>');
  assert.equal(await text(pkg), 'one\ntwo\n');
  await pkg.customXmlParts.load();
  await pkg.customXmlParts.applyBindings();
  assert.equal(await text(pkg, { bindings: 'surface' }), 'onetwo\n');
});

// ------------------------------------------------------------------ repeating sections

test('BoundControlTextTest: a repeating section has an item for each node; a stored item is read as it is, the first again for a node with none', async () => {
  const items = [1, 2, 3].map((i) => p(r(`own ${i}: `) + control('<w:text/>', `/a/i[${i}]/n`, r('old'))));
  const xml = '<a><i><n>one</n></i><i><n>two</n></i><i><n>three</n></i></a>';
  assert.equal(await text(await document(section('/a/i', ...items), xml)), 'own 1: one\nown 2: two\nown 3: three\n');
  const more = await document(section('/a/i', items[0], items[1]), xml);
  assert.equal(await text(more), 'own 1: one\nown 2: two\nown 1: three\n');
  const fewer = await document(section('/a/i', ...items), '<a><i><n>one</n></i></a>');
  assert.equal(await text(fewer), 'own 1: one\n');
  assert.equal(await text(fewer, { bindings: 'surface' }), 'own 1: old\nown 2: old\nown 3: old\n');
  assert.equal(await text(await document(section('/a/none', items[0]), xml)), 'own 1: one\n', 'no node: Word keeps the items it has');

  // an item read again is at the first's address, and its text is in no Paragraph.text; the section is flagged
  const result = await Texts.of(more);
  assert.deepEqual(result.blocks.map((b) => b.address), ['body/0/0/0', 'body/0/1/0', 'body/0/0/0']);
  assert.deepEqual(result.blocks.map((b) => b.runs[0].officeOffset), [0, 0, undefined]);
  assert.ok(result.warnings.some((w) => w.kind === 'sdt.binding_differs' && w.address === 'body/0'));
});

test('BoundControlTextTest: a repeat within a repeat, and a repeat of table rows', async () => {
  const inner = section('/a/i[1]/s', p(r('- ') + control('<w:text/>', '/a/i[1]/s[1]', r('old'))));
  const nested = await document(section('/a/i', p(control('<w:text/>', '/a/i[1]/n[1]', r('old'))) + inner), '<a><i><n>one</n><s>x</s><s>y</s></i><i><n>two</n><s>z</s></i></a>');
  assert.equal(await text(nested), 'one\n- x\n- y\ntwo\n- z\n');
  const cell = (xpath) => `<w:tc>${p(control('<w:text/>', xpath, r('old')))}</w:tc>`;
  const table = `${TBL}${section('/a/i', `<w:tr>${cell('/a/i[1]/n')}${cell('/a/i[1]/v')}</w:tr>`)}</w:tbl>${p('')}`;
  assert.match(await text(await document(table, '<a><i><n>one</n><v>1</v></i><i><n>two</n><v>2</v></i></a>')), /one\t1\ntwo\t2\n/);
});

test('repeated items are bounded, so that a small file with a large store can\'t make a text of any size; and a long repeat is read in time', async () => {
  const xml = `<a>${'<i/>'.repeat(60000)}</a>`;
  const { blocks } = await Texts.of(await document(section('/a/i', p(r('x').repeat(200))), xml));
  assert.ok(blocks.length > 5000 && blocks.length < 60000, String(blocks.length));

  // the xpath package sorts a step's nodes again for each [n]: 400 rows of five controls took it over 40 seconds (section 27.7)
  const fields = [0, 1, 2, 3, 4];
  const rows = `<a>${`<i>${fields.map((f) => `<n${f}>v${f}</n${f}>`).join('')}</i>`.repeat(1000)}</a>`;
  const row = (k) => p(fields.map((f) => control('<w:text/>', `/a/i[${k}]/n${f}`, r('x'))).join(''));
  const start = Date.now();
  const lines = (await text(await document(section('/a/i', row(1)), rows))).trimEnd().split('\n');
  assert.deepEqual([lines.length, new Set(lines).size, lines[999]], [1000, 1, 'v0v1v2v3v4']);
  const filled = await document(Array.from({ length: 1000 }, (_, k) => row(k + 1)).join(''), rows);
  await filled.customXmlParts.load();
  assert.equal((await filled.customXmlParts.applyBindings()).bound, 5000);
  assert.ok(Date.now() - start < 30000, `${Date.now() - start} ms`);
});

test('XPathEnhancerTest: a repeat\'s XPath for another of its items', () => {
  const same = (prefix, index, ...paths) => { for (const path of paths) assert.equal(enhanceXPath(prefix, index, path), path); };
  const changed = (prefix, index, pairs) => { for (const [path, to] of Object.entries(pairs)) assert.equal(enhanceXPath(prefix, index, path), to); };
  same('/prefix', 12, '/somewhere/else', '/short', '/', "string(/prefi/*[5])='got'");
  changed('/prefix', 12, {
    '/prefix': '/prefix[12]', '/prefix/further': '/prefix[12]/further', '/prefix/further/@hand': '/prefix[12]/further/@hand',
    "string(/prefix/property) = 'wisdom' and boolean(/prefix/imaginary)": "string(/prefix[12]/property) = 'wisdom' and boolean(/prefix[12]/imaginary)",
    '/prefix/further[last()]': '/prefix[12]/further[last()]', '/prefix[1]/further': '/prefix[12][1]/further',
  });
  // one that names its own item by position is left
  same('/prefix', 12, '/prefix[last()]', '/prefix[last()]/further', '/prefix[last()-1]/further', '/prefix[position()=last()]/further',
    "string(/prefix[last()]/property) = 'wisdom'", "/prefix[@type='a'][last()]/further");
  // and so is another element whose name starts alike
  same('/root[1]/item', 2, '/root[1]/itemCount[1]', '/root[1]/items/item[1]', '/root[1]/item-total[1]', '/root[1]/item.x', '/root[1]/item_y', '/root[1]/item2',
    '/root[1]/item\u00e9', '/root[1]/total[1]', 'count(/root[1]/itemCount)');
  changed('/root[1]/item', 2, {
    '/root[1]/item': '/root[1]/item[2]', '/root[1]/item/foo': '/root[1]/item[2]/foo', '/root[1]/item[1]/foo': '/root[1]/item[2][1]/foo', '/root[1]/item[1]/@id': '/root[1]/item[2][1]/@id',
    '/root[1]/item[1]/item-total[1]': '/root[1]/item[2][1]/item-total[1]', '/root[1]/item [1]/foo': '/root[1]/item[2] [1]/foo',
    'count(/root[1]/item[1]/sub)>0': 'count(/root[1]/item[2][1]/sub)>0', '/root[1]/item|/root[1]/itemCount': '/root[1]/item[2]|/root[1]/itemCount',
    "string(/root[1]/item[1]/foo)='x' and /root[1]/itemCount[1]>1": "string(/root[1]/item[2][1]/foo)='x' and /root[1]/itemCount[1]>1",
    // this package's own: a path in a predicate, operators beside a path, a quoted path, a relative one
    '/x[y=/root[1]/item[1]/k]/z': '/x[y=/root[1]/item[2][1]/k]/z', '/root[1]/item[1]/n * /root[1]/item[1]/m div 2': '/root[1]/item[2][1]/n * /root[1]/item[2][1]/m div 2',
    "concat('/root[1]/item', /root[1]/item/n)": "concat('/root[1]/item', /root[1]/item[2]/n)", 'root/item | /root[1]/item/text()': 'root/item | /root[1]/item[2]/text()',
  });
  changed('/root[1]/item[2][1]/sub', 3, { '/root[1]/item[2][1]/sub[1]/z[1]': '/root[1]/item[2][1]/sub[3][1]/z[1]' });
  same('/root[1]/item[2][1]/sub', 3, '/root[1]/item[2][1]/subtotal[1]', '/a[', "unclosed('", 'a ~ b');
  // the prefix, a repeat's own XPath without what round-tripping put on it
  assert.deepEqual(['/a/b[1]', '/a/b/', '/a/b', '/a/*[1]'].map(repeatXPathBase), ['/a/b', '/a/b', '/a/b', '/a/*']);
  changed(repeatXPathBase('/y/c[1]/*[1]'), 78, { '/y/c[1]/*[1]/p[1]': '/y/c[1]/*[78][1]/p[1]', '/y/c[1]/*': '/y/c[1]/*[78]' });
  changed(repeatXPathBase('/y/*/p[1]'), 78, { '/y/*/p[1]': '/y/*/p[78][1]' });
});

test('the plain text and Markdown of a repeat and of a bound table agree with the blocks', async () => {
  const pkg = await load('linked-place/tbl-one-old.docx');
  assert.equal(PlainText.of(await Texts.of(pkg)), await Texts.plainText(pkg));
  assert.match(await MarkdownExporter.export(pkg), /NEWVALUE/);
});
