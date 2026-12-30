// CR-035: measures and widths written with a unit or a percentage, a cell's start and end margins, a negative font size and an
// absent page margin, read as Word 365 reads them (docx4j CR-089), and a save that would lose a value nobody measured Word to
// refuse, refused (D5). universal-measures/ has six Word rounds' parts beside Word's saves. docx4j's CellMarginsTest and
// CellMarginStartEndTest are mirrored.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { createRequire } from 'node:module';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { WordprocessingMLPackage, SaveLossException, applyTblPr, applyTcPr, applyRPr, isEmptyTcPr, parseXml, writableWidthEmu } from '../dist/index.mjs';
import { textWidthTwips } from '../dist/model/content/tableColumns.mjs';
import { measuredRefusal } from '../dist/opc/refusedValues.mjs';
import { plain } from './helpers.mjs';
import { WORD_MEASURES } from '@docx4j/generated-objects-ts/helpers/wml';

const DIR = new URL('universal-measures/', import.meta.url);
const MANIFEST = JSON.parse(readFileSync(new URL('manifest.json', DIR), 'utf8'));
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const partOf = (round, job, side) => readFileSync(new URL(`${round}/${job}.${side}.xml`, DIR), 'utf8');

/** A package round a main part, with a styles part where given. */
function docx(documentXml, stylesXml) {
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const type = (name) => `application/vnd.openxmlformats-officedocument.wordprocessingml.${name}+xml`;
  const rels = (list) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list}</Relationships>`;
  return zipSync(Object.fromEntries(Object.entries({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + `<Override PartName="/word/document.xml" ContentType="${type('document.main')}"/>${stylesXml ? `<Override PartName="/word/styles.xml" ContentType="${type('styles')}"/>` : ''}</Types>`,
    '_rels/.rels': rels(`<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/>`),
    'word/document.xml': documentXml,
    ...(stylesXml ? { 'word/styles.xml': stylesXml, 'word/_rels/document.xml.rels': rels(`<Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/>`) } : {}),
  }).map(([k, v]) => [k, strToU8(v)])));
}
const load = (documentXml, { styles, ...options } = {}) => WordprocessingMLPackage.load(docx(documentXml, styles), options);
const body = (xml) => `<w:document xmlns:w="${W}"><w:body>${xml}</w:body></w:document>`;
const styles = (xml) => `<w:styles xmlns:w="${W}">${xml}</w:styles>`;
const saved = async (pkg) => strFromU8(unzipSync(await pkg.save())['word/document.xml']);
const edit = (pkg) => pkg.body.insertParagraph('edited', 'End');

test('the parts are the ones the objects package holds', () => {
  let n = 0;
  for (const [round, jobs] of Object.entries(MANIFEST)) for (const [job, entry] of Object.entries(jobs)) for (const side of ['source', 'word365']) {
    if (!entry[side]) continue;
    assert.equal(createHash('sha256').update(partOf(round, job, side)).digest('hex'), entry[side], `${job} ${side}`);
    n++;
  }
  assert.equal(n, 136);
});

// ------------------------------------------------------------------ the rounds

/** Each probe's element and attribute with a unit or a percentage, as the source writes it and as `xml` holds it. */
function valuesIn(xml, names) {
  const doc = parseXml(xml);
  return names.map(([local, attribute, parent]) => {
    const found = Array.from(doc.getElementsByTagNameNS(W, local)).filter((e) => (!parent || e.parentNode.localName === parent) && e.hasAttributeNS(W, attribute));
    return found.map((e) => `${e.getAttributeNS(W, attribute)}${e.hasAttributeNS(W, 'type') ? ` ${e.getAttributeNS(W, 'type')}` : ''}`).join(' ');
  });
}

test('every probe reads as Word 365 saved it, by both load routes, each value reported; an edited save writes Word\'s integers and loses nothing', async () => {
  // Word ignores a percentage indent and writes its own; leaves out a cell margin that is its default; and stores -24 half-points
  // in 16 unsigned bits
  const KNOWN = { 'cr089-w1-w13-tblind-10pct-a': '500 pct', 'cr089-w1-w15-tblcellmar-start-5.40pt-a': '108 dxa', 'cr043-c2-p14-sz-neg-a': '-24' };
  const kinds = {};
  let refused = 0;
  for (const round of ['cr089-j1', 'cr089-w1', 'cr043-c', 'cr043-c2', 'cr043-d1']) {
    for (const [job, entry] of Object.entries(MANIFEST[round])) {
      for (const mcePreprocess of [false, true]) {
        const pkg = await load(partOf(round, job, 'source'), { mcePreprocess });
        const main = pkg.getMainDocumentPart();
        await main.getContents();
        const read = main.warnings.filter((w) => ['value.universal', 'value.percentage', 'value.refused'].includes(w.code));
        if (job === 'j00-twips') { assert.deepEqual(read, [], job); continue; }
        assert.ok(read.length > 0, job);
        for (const w of read) kinds[w.code] = (kinds[w.code] ?? 0) + 1;
        edit(pkg);
        const xml = await saved(pkg);
        assert.deepEqual([pkg.lastSave.lost, pkg.lastSave.lostValues], [[], []], job);
        if (!entry.word365) {
          assert.equal(entry.opened, 'refused');
          assert.ok(read.every((w) => w.code === 'value.refused' && w.measured && w.onSave === undefined), job);
          refused++;
          continue;
        }
        // each attribute read by Word's rule, under the element the source has it under: Word adds others of the name, a table's cell
        // spacing on each row or a table's margins beside a cell's
        const source = parseXml(partOf(round, job, 'source'));
        const parentOf = (local, attribute, text) => Array.from(source.getElementsByTagNameNS(W, local))
          .find((e) => e.getAttributeNS(W, attribute) === text)?.parentNode.localName;
        const names = [...new Map(read.map((w) => {
          const [local, attribute] = [w.element.slice(2), w.attribute.slice(2)];
          return [`${local}@${attribute}`, [local, attribute, parentOf(local, attribute, w.text)]];
        })).values()];
        const ours = valuesIn(xml, names);
        // Word writes a margin's start as its left
        const word = valuesIn(partOf(round, job, 'word365'), names.map(([local, a, parent]) => [local === 'start' && /Mar$/.test(parent) ? 'left' : local, a, parent]));
        if (KNOWN[job]) { assert.deepEqual(ours, [KNOWN[job]], job); assert.notDeepEqual(ours, word, `${job} now agrees`); } else assert.deepEqual(ours, word, job);
      }
    }
  }
  assert.equal(refused, 4, 'Word refused 10MM and 1e1mm');
  assert.ok(kinds['value.universal'] > 80 && kinds['value.percentage'] > 20, JSON.stringify(kinds));
});

test("Word's saves of the probes hold nothing to report", async () => {
  let n = 0;
  for (const [round, jobs] of Object.entries(MANIFEST)) for (const [job, entry] of Object.entries(jobs)) {
    if (!entry.word365) continue;
    const pkg = await load(partOf(round, job, 'word365'));
    await pkg.getMainDocumentPart().getContents();
    assert.deepEqual(pkg.getMainDocumentPart().warnings.filter((w) => w.code.startsWith('value.')).map((w) => w.message), [], job);
    n++;
  }
  assert.equal(n, 67);
});

test('a cell margin given as start or end, in a table or a cell, resolves to the margin Word\'s save writes as left or right (round cr089-w2)', async () => {
  let compared = 0;
  for (const [job, entry] of Object.entries(MANIFEST['cr089-w2'])) {
    const sides = async (xml) => {
      const pkg = await load(xml);
      const contents = await pkg.getMainDocumentPart().getContents();
      const resolver = await pkg.getPropertyResolver();
      const tbl = contents.body.content.map((o) => o.value ?? o).find((v) => v.TYPE_NAME === 'org_docx4j_wml.Tbl');
      const row = tbl.content.map((o) => o.value ?? o)[0];
      const cell = row.content.map((o) => o.value ?? o)[0];
      const table = resolver.getEffectiveTableStyle(tbl.tblPr).tblPr.tblCellMar;
      const own = applyTcPr(cell.tcPr, undefined)?.tcMar;
      assert.deepEqual([table?.start, table?.end, own?.start, own?.end], [undefined, undefined, undefined, undefined], 'held as left and right');
      return [own?.left?.w ?? table?.left?.w, own?.right?.w ?? table?.right?.w];
    };
    assert.deepEqual(await sides(partOf('cr089-w2', job, 'source')), await sides(partOf('cr089-w2', job, 'word365')), job);
    assert.ok(entry.word365);
    compared++;
  }
  assert.equal(compared, 11);
});

// ------------------------------------------------------------------ docx4j's merges

const dxa = (w) => ({ w, type: 'dxa' });

test('CellMarginsTest: each level is read as Word reads it before they are merged; a start alone isn\'t empty', () => {
  const tbl = (...levels) => plain(levels.reduce((under, tblCellMar) => applyTblPr({ tblCellMar }, under), undefined).tblCellMar);
  // a style's start, then the table's own left, and the other way round
  assert.deepEqual(tbl({ start: dxa(560) }, { left: dxa(280) }), { left: dxa(280) });
  assert.deepEqual(tbl({ left: dxa(280), right: dxa(420) }, { start: dxa(560) }), { left: dxa(560), right: dxa(420) });
  // a start with no value leaves the left's
  assert.equal(tbl({ left: dxa(280), start: { type: 'dxa' } }).left.w, 280);
  const cell = applyTcPr({ tcMar: { left: dxa(280), start: dxa(560), end: dxa(840) } }, undefined).tcMar;
  assert.deepEqual([cell.left.w, cell.right.w, cell.start, cell.end], [560, 840, undefined, undefined]);
  assert.equal(isEmptyTcPr({ tcMar: { start: dxa(560) } }), false);
  assert.equal(isEmptyTcPr({ tcMar: {} }), true);
});

test('a negative font size leaves the size beneath it, w:sz, w:szCs and w:kern alike; the document keeps it as written, and it is still reported', async () => {
  for (const name of ['sz', 'szCs', 'kern']) {
    assert.equal(applyRPr({ [name]: { val: -24 } }, { [name]: { val: 22 } })[name].val, 22);
    assert.equal(applyRPr({ [name]: { val: -24 } }, undefined)?.[name], undefined);
    assert.equal(applyRPr({ [name]: { val: 0 } }, { [name]: { val: 22 } })[name].val, 0, 'nought is stated');
  }
  assert.equal(applyRPr({ position: { val: -6 } }, { position: { val: 4 } }).position.val, -6, 'text can be lowered');
  const pkg = await load(body('<w:p><w:pPr><w:pStyle w:val="Big"/></w:pPr><w:r><w:rPr><w:sz w:val="-24"/></w:rPr><w:t>small</w:t></w:r></w:p>'), {
    styles: styles('<w:style w:type="paragraph" w:styleId="Big"><w:name w:val="Big"/><w:rPr><w:sz w:val="40"/></w:rPr></w:style>'),
  });
  await pkg.getMainDocumentPart().getContents();
  await pkg.getPropertyResolver();
  const paragraph = pkg.body.paragraphs[0];
  assert.equal(paragraph.font.size, 20);
  assert.equal(paragraph.getFont({ direct: true }).size, -12);
  const warning = pkg.getMainDocumentPart().warnings.find((w) => w.code === 'value.out_of_range');
  assert.deepEqual([warning.value, warning.wordReads], [-24, 65512]);
  edit(pkg);
  assert.match(await saved(pkg), /<w:sz w:val="-24"\/>/);
});

test('the eight negative sizes in docx4j\'s two CR-066 probes resolve to the size beneath, their warnings unchanged', async () => {
  const seen = [];
  for (const [file, expected] of [['groups/cr066-N', { sz: 18 }], ['round6/groups/cr066-r6-R', { szCs: 18, kern: 20 }]]) {
    const pkg = await WordprocessingMLPackage.load(new Uint8Array(readFileSync(new URL(`integer-attributes/cr066/${file}.docx`, import.meta.url))));
    const main = pkg.getMainDocumentPart();
    await main.getContents();
    const resolver = await pkg.getPropertyResolver();
    for (const { element: { value: paragraph } } of pkg.body.paragraphs) for (const { value: run } of paragraph.content ?? []) for (const [name, size] of Object.entries(expected)) {
      if (!(run?.rPr?.[name]?.val < 0)) continue;
      assert.equal(resolver.getEffectiveRPr(run.rPr, paragraph.pPr)[name].val, size, `${file} ${name}=${run.rPr[name].val}`);
      assert.ok(main.warnings.some((w) => w.code === 'value.out_of_range' && w.element === `w:${name}` && w.value === run.rPr[name].val));
      seen.push(`${name} ${run.rPr[name].val}`);
    }
  }
  assert.deepEqual(seen.sort(), ['kern -1', 'kern -32768', 'kern -32769', 'sz -1', 'sz -32769', 'szCs -1', 'szCs -32768', 'szCs -32769']);
});

test('a page margin the section doesn\'t state is an inch, in the width a table or a picture gets; the document isn\'t changed (round cr089-p5)', async () => {
  const sect = (margins) => body(`<w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/>${margins}</w:sectPr>`);
  for (const [margins, width] of [['', 9360], ['<w:pgMar w:gutter="0"/>', 9360], ['<w:pgMar w:left="720"/>', 10080], ['<w:pgMar w:left="0" w:right="0"/>', 12240], ['<w:pgMar w:left="720" w:right="720" w:gutter="240"/>', 10800]]) {
    const pkg = await load(sect(margins));
    const { body: container } = await pkg.getMainDocumentPart().getContents();
    assert.equal(textWidthTwips(container), margins.includes('240') ? width - 240 : width, margins);
    assert.equal(writableWidthEmu(container), width * 635, margins);
    const table = pkg.body.insertTable(1, 2, 'End');
    assert.equal(table.element.value.tblGrid.gridCol.reduce((sum, col) => sum + col.w, 0), width, margins);
    const xml = await saved(pkg);
    const margin = (text) => /<w:pgMar([^>]*)\/>/.exec(text)?.[1].trim().split(/\s+/).sort();
    assert.deepEqual(margin(xml), margin(sect(margins)), 'as it was');
  }
});

// ------------------------------------------------------------------ D5

test('a value nobody measured Word to refuse isn\'t lost unasked: an edited save is refused, naming the part, unless checkLossOnSave is off', async () => {
  const xml = body('<w:tbl><w:tblPr><w:tblW w:w="10px" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>'
    + '<w:p><w:pPr><w:ind w:left="12px"/><w:spacing w:before="abc"/></w:pPr></w:p>');
  const pkg = await load(xml);
  await pkg.getMainDocumentPart().getContents();
  const refused = pkg.getMainDocumentPart().warnings.filter((w) => w.code === 'value.refused');
  assert.deepEqual(refused.map((w) => [w.element, w.attribute, w.text, w.onSave, w.measured]), [
    ['w:tblW', 'w:w', '10px', 'lost', undefined], ['w:ind', 'w:left', '12px', 'lost', undefined], ['w:spacing', 'w:before', 'abc', undefined, 'cr065-A7'],
  ]);
  assert.match(refused[0].message, /dropped: how Word 365 reads this value has not been measured$/);
  assert.match(refused[2].message, /dropped: Word 365 refuses a document with this value$/);

  assert.equal(await saved(pkg), xml, 'read and not changed: copied');
  assert.deepEqual(pkg.lastSave.lostValues, []);
  edit(pkg);
  await assert.rejects(pkg.save(), (e) => {
    assert.ok(e instanceof SaveLossException);
    assert.deepEqual([e.code, e.losses], ['save.content_lost', [{ partName: '/word/document.xml', kind: 'values', count: 2 }]]);
    assert.match(e.message, /attribute values the load couldn't read, which Word may: \/word\/document\.xml holds 2 \(value\.refused, onSave lost\)/);
    return true;
  });
  pkg.checkLossOnSave = false;
  assert.doesNotMatch(await saved(pkg), /px|abc/);
  assert.deepEqual(pkg.lastSave.lostValues.map((w) => w.text), ['10px', '12px']);
  // a caller who sets the value has mended it, the part's contents given afresh
  const mended = await load(xml);
  const contents = await mended.getMainDocumentPart().getContents();
  mended.getMainDocumentPart().setContents(contents);
  await mended.save();
  assert.deepEqual(mended.lastSave.lostValues, []);
});

test('one Word was measured to refuse is dropped as before, and says which file shows it', async () => {
  const pkg = await load(body('<w:p><w:pPr><w:spacing w:before="1e3"/></w:pPr></w:p>'));
  await pkg.getMainDocumentPart().getContents();
  edit(pkg);
  await pkg.save();
  assert.deepEqual([pkg.lastSave.lost, pkg.lastSave.lostValues], [[], []]);
});

test('the list of measured refusals: the objects package\'s twips and half-point attributes, on the elements the model has them on, and the forms Word\'s files hold', () => {
  const { org_docx4j_wml: module } = createRequire(import.meta.url)('@docx4j/generated-objects-ts/modules/org_docx4j_wml');
  const classOf = (t) => (typeof t === 'string' && t.startsWith('.') ? `org_docx4j_wml${t}` : t);
  const nameOf = (e, other) => (typeof e === 'string' ? e : e?.localPart ?? other);
  const typed = [
    ...module.typeInfos.flatMap((t) => (t.propertyInfos ?? []).filter((q) => q.type !== 'attribute')
      .flatMap((q) => (q.elementTypeInfos ? q.elementTypeInfos.map((e) => [nameOf(e.elementName), e.typeInfo]) : [[nameOf(q.elementName, q.name), q.typeInfo]]))),
    ...module.elementInfos.map((e) => [nameOf(e.elementName), e.typeInfo]),
  ];
  let measures = 0;
  const widths = [];
  for (const [element, type] of typed) for (const [attribute, kind] of Object.entries(WORD_MEASURES[classOf(type)] ?? {})) {
    if (kind === 'width') { widths.push([element, attribute]); continue; }
    measures++;
    assert.equal(measuredRefusal(element, attribute, 'abc'), 'cr065-A7', `${element}/@${attribute}`);
  }
  assert.ok(measures > 90, String(measures));
  for (const [element, attribute] of [...widths, ['numId', 'val'], ['gridSpan', 'val'], ['ilvl', 'val'], ['ind', 'constructor']]) assert.equal(measuredRefusal(element, attribute, 'abc'), undefined, element);

  const forms = { ' 240.5 ': 'cr065-A2', ' 240 ': 'cr065-A2', '240,5': 'cr065-A3', '0x10': 'cr065-A4', '1.5e2': 'cr065-A5', '2.5e0': 'cr065-A5', '1e3': 'cr065-A5', abc: 'cr065-A7', '10MM': 'cr043-c2-p11', '1e1mm': 'cr043-c2-p12' };
  for (const [form, file] of Object.entries(forms)) assert.equal(measuredRefusal('spacing', 'before', form), file, form);
  for (const form of ['10px', '10 mm', '10CM', '1e1cm', '240 5', '--5', '10%', '1.2.3']) assert.equal(measuredRefusal('spacing', 'before', form), undefined, form);
});
