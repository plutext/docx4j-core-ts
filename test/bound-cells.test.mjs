// CR-002 section 73: a content control bound to custom XML round a table cell, a row, several cells or a table. Word 365 reads
// such a control as plain text, which holds one paragraph of one cell, and repairs a file holding any other, losing text.
// bound-cells/ has the inputs of docx4j-python's Word rounds cr049-w0, -w1 and -w2 and what Word did with each (word.tsv). The
// rules are docx4j's CR-106, docx4j-python's CR-049 and the portfolio's policy of 2026-12-30: a control round more than one value's
// place (a row, several cells, a table of several, a table with something beside it, a cell holding a table, other controls) left as
// it is, both ways; a cell cut to one paragraph; an edit reaching the data, or refused before anything changes. bound-cells/kinds/
// is this package's own round, core-ts-bound-kinds: a list, a combo box, a date, a check box and a rich-text binding round two paragraphs.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile, readdir } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import xpath from 'xpath';
import { WordprocessingMLPackage, Docx4JException } from '../dist/index.mjs';
import { FontoXPathEngine } from '../dist/model/customxml/xpath-fonto.mjs';
import { NotSupportedError } from '../dist/office-js/index.mjs';
import { FILES, buildFile } from './bound-cells/build-kinds.mjs';

const dir = new URL('bound-cells/', import.meta.url);
const read = async (name) => new Uint8Array(await readFile(new URL(name, dir)));
const XPATH = '/ns0:check56[1]/ns0:value1[1]';
const PREFIXES = "xmlns:ns0='urn:check56'";
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const P = (text) => `<w:p ${W}><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** A file of a round, its document.xml changed by `edit` where one is given, its custom XML parts read. */
async function load(name, edit) {
  let bytes = await read(`${name}.docx`);
  if (edit) {
    const entries = unzipSync(bytes);
    const xml = strFromU8(entries['word/document.xml']);
    const changed = edit(xml);
    assert.notEqual(changed, xml, `${name}: nothing to change`);
    entries['word/document.xml'] = strToU8(changed);
    bytes = zipSync(entries);
  }
  const pkg = await WordprocessingMLPackage.load(bytes);
  await pkg.customXmlParts.load();
  return pkg;
}

const unbound = (xml) => xml.replace(/<w:dataBinding[^>]*\/>/, '');
const ofKind = (kind) => (xml) => xml.replace(/<w:text(?=[ />])[^>]*\/>/, kind);
const both = (...edits) => (xml) => edits.reduce((x, edit) => edit(x), xml);
const LIST = '<w:dropDownList><w:listItem w:displayText="New" w:value="NEWVALUE"/><w:listItem w:displayText="Old" w:value="OLD1"/></w:dropDownList>';
const DATE = '<w:date><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="en-US"/><w:storeMappedDataAs w:val="date"/><w:calendar w:val="gregorian"/></w:date>';

/** The main part's XML, marshalled from its objects, so that two readings compare. */
const xmlOf = async (pkg) => { await pkg.getBody(); return pkg.getMainDocumentPart().getXml(); };
const controlOf = async (pkg) => (await pkg.getBody()).contentControls[0];
const nodeOf = (pkg) => pkg.customXmlParts.items.map((part) => part.selectSingleNode(XPATH, PREFIXES)).find((node) => node !== undefined);

/** The control's shape: its cells and its paragraphs, a table inside a cell included, and their text. */
async function shapeOf(pkg) {
  const xml = await xmlOf(pkg);
  const from = xml.indexOf('<w:sdtContent>');
  const inside = xml.slice(from, xml.indexOf('</w:sdtContent>', from));
  const paragraphs = [...inside.matchAll(/<w:p(?=[ >])[^>]*?(?:\/>|>(.*?)<\/w:p>)/gs)]
    .map((m) => [...(m[1] ?? '').matchAll(/<w:t(?=[ >])[^>]*>([^<]*)<\/w:t>|<w:br\/>/g)].map((t) => t[1] ?? '/').join(''));
  return { cells: (inside.match(/<w:tc>/g) ?? []).length, paragraphs: paragraphs.length, text: paragraphs.join('|') };
}

/** What Word did, by file: whether it opened it silently, and its save's cells, paragraphs and text. */
async function wordOf(round) {
  const [, ...lines] = (await readFile(new URL(`${round}/word.tsv`, dir), 'utf8')).trimEnd().split('\n');
  return lines.map((line) => { const [shape, opened, cells, paragraphs, text] = line.split('\t'); return { shape, silent: opened === 'silent', cells: Number(cells), paragraphs: Number(paragraphs), text }; });
}

/** What a file's control is round, by its name, where that is more than one value's place; the notes' words for it. */
const ROUND = [[/^(d4j-|same-)?tr-/, 'a table row'], [/^(same-)?tc-cells/, 'several table cells'], [/^(same-)?tc-nested$/, 'a cell that holds a table'],
  [/^tbl-(?!one-old)/, 'a table of several cells']];
const roundOf = (shape) => ROUND.find(([names]) => names.test(shape))?.[1];

test('the rounds\' files are the ones docx4j-python gave Word', async () => {
  for (const round of ['w0', 'w1', 'w2']) {
    const sums = (await readFile(new URL(`${round}/SHA1SUMS`, dir), 'utf8')).trim().split('\n').map((line) => line.split(/\s+\*?/));
    assert.equal(sums.length, (await readdir(new URL(`${round}/`, dir))).filter((f) => f.endsWith('.docx')).length);
    for (const [sum, name] of sums) assert.equal(createHash('sha1').update(await read(`${round}/${name}`)).digest('hex'), sum, name);
  }
});

test('applyBindings: a cell, and a table of one, hold one paragraph of the value, as Word shows it; a row, several cells, a larger table and a cell holding a table are left, with a note', async () => {
  const seen = { left: 0, bound: 0 };
  for (const round of ['w0', 'w2']) {
    for (const word of await wordOf(round)) {
      if (word.shape.startsWith('unbound-')) continue;
      const pkg = await load(`${round}/${word.shape}`);
      const before = await xmlOf(pkg);
      const result = await pkg.customXmlParts.applyBindings();
      const round_ = roundOf(word.shape);
      if (round_) {
        seen.left++;
        assert.equal(await xmlOf(pkg), before, `${word.shape}: left as it is`);
        assert.deepEqual({ ...result, notes: result.notes.length }, { bound: 1, updated: 0, skipped: 1, notes: 1 }, word.shape);
        assert.match(result.notes[0], new RegExp(`^Bound: bound to .*, and round ${round_}: not bound, and left as it is\\. Word can't open`), word.shape);
        assert.equal(word.silent, false, `${word.shape}: Word opens no such file silently`);
        continue;
      }
      seen.bound++;
      assert.deepEqual([result.bound, result.updated, result.skipped], [1, 1, 0], word.shape);
      const shape = await shapeOf(await WordprocessingMLPackage.load(await pkg.save()));
      assert.deepEqual([shape.cells, shape.paragraphs], [1, 1], word.shape);
      // Word's text, but for an empty node, where this package shows the prompt (section 63 D8)
      const text = word.shape.startsWith('tc-empty') ? 'Click or tap here to enter text.' : word.text;
      assert.equal(shape.text, text, word.shape);
    }
  }
  assert.deepEqual(seen, { left: 23, bound: 16 });
});

test('what a cut takes is noted: how many paragraphs, and whether text went; the cell and the kept paragraph keep their properties', async () => {
  const notes = {};
  for (const name of ['w0/tc-one', 'w0/tc-two', 'w0/same-tc-two', 'w2/tbl-one-old']) {
    const pkg = await load(name);
    notes[name] = (await pkg.customXmlParts.applyBindings()).notes;
  }
  assert.deepEqual(Object.fromEntries(Object.entries(notes).map(([k, v]) => [k, v?.map((n) => n.replace(/^Bound: held | besides its value|: Word holds.*$/g, ''))])), {
    'w0/tc-one': undefined,
    'w0/tc-two': ['1 other block, removed with the text there'],
    'w0/same-tc-two': ['1 other block, removed'],
    'w2/tbl-one-old': undefined,
  });
  const pkg = await load('w0/tc-two');
  const cellOf = async () => (await controlOf(pkg)).sdt.sdtContent.content[0].value;
  const was = structuredClone({ shd: (await cellOf()).tcPr.shd.fill, jc: (await controlOf(pkg)).paragraphs[0].p.pPr.jc.val });
  await pkg.customXmlParts.applyBindings();
  assert.deepEqual({ shd: (await cellOf()).tcPr.shd.fill, jc: (await controlOf(pkg)).paragraphs[0].p.pPr.jc.val }, was);
});

test('a list or a rich-text (w15) binding in a cell of two paragraphs is cut too, as docx4j cuts every kind', async () => {
  for (const [kind, text] of [[ofKind(LIST), 'New'], [both((x) => x.replace('<w:dataBinding ', '<w15:dataBinding xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '), ofKind('')), 'NEWVALUE']]) {
    const pkg = await load('w0/tc-two', kind);
    for (let round = 0; round < 2; round++) {
      await pkg.customXmlParts.applyBindings();
      assert.deepEqual(await shapeOf(pkg), { cells: 1, paragraphs: 1, text });
      await pkg.customXmlParts.updateFromContentControls();
      assert.equal(nodeOf(pkg).text, 'NEWVALUE');
    }
  }
});

test('the comment on a paragraph that a cut takes goes with it when the package is saved', async () => {
  const pkg = await load('w0/tc-two');
  (await controlOf(pkg)).paragraphs[1].insertComment('about a line that goes');
  const texts = async (p) => (await (await p.getBody()).getComments()).map((c) => c.content);
  assert.deepEqual(await texts(await WordprocessingMLPackage.load(await pkg.save())), ['about a line that goes']);
  await pkg.customXmlParts.applyBindings();
  const entries = unzipSync(await pkg.save());
  assert.deepEqual(await texts(await WordprocessingMLPackage.load(zipSync(entries))), []);
  assert.equal(Object.entries(entries).some(([name, bytes]) => /comments/.test(name) && strFromU8(bytes).includes('about a line that goes')), false);
});

const para = (text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (content) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const table = (...rows) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join('')}</w:tbl>`;
const inner = (content, pr = '<w:tag w:val="inner"/>') => `<w:sdt><w:sdtPr><w:id w:val="77"/>${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
/** The control's content replaced, in a file whose control stands where the shape needs it. */
const holding = (content) => (xml) => xml.replace(/<w:sdtContent>.*?<\/w:sdtContent>/s, `<w:sdtContent>${content}</w:sdtContent>`);
const asW15 = (xml) => xml.replace('<w:dataBinding ', '<w15:dataBinding xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" ');

test("a control round more than one value's place is left as it is, both ways, with a note saying what it is round, whatever its kind; none of its text is deleted or read into the data", async () => {
  const ONE = table(cell(para('A')));
  const branch = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps">'
    + `${ONE}</mc:Choice><mc:Fallback>${para('A')}</mc:Fallback></mc:AlternateContent>`;
  const shapes = [
    ['w0/block-one', table(cell(para('A')) + cell(para('B'))), 'a table of several cells'],
    ['w0/block-one', table(cell(para('A')), cell(para('B'))), 'a table of several cells'],
    ['w0/block-one', ONE + para('between') + ONE, 'a table of several cells'],
    ['w0/block-one', ONE + para('AFTER'), 'a table and what stands beside it'],
    ['w0/block-one', para('BEFORE') + ONE, 'a table and what stands beside it'],
    ['w0/block-one', para('BEFORE') + branch, 'a table and what stands beside it'],
    ['w0/block-one', table(cell(ONE + para('OWN'))), 'a cell that holds a table'],
    ['w0/tc-one', cell(ONE + para('OWN')), 'a cell that holds a table'],
    ['w0/tc-one', cell(para('OWN') + ONE + para('')), 'a cell that holds a table'],
    ['w0/block-one', para('OUT') + inner(para('IN')), 'other content controls'],
    ['w0/block-one', inner(para('IN')), 'other content controls'],
    ['w0/block-one', `<w:p><w:r><w:t>OUT</w:t></w:r>${inner('<w:r><w:t>IN</w:t></w:r>')}</w:p>`, 'other content controls'],
    ['w0/block-one', table(cell(inner(para('IN')))), 'other content controls'],
    ['w0/tc-one', cell(para('OUT') + inner(para('IN')) + para('')), 'other content controls'],
  ];
  for (const [file, content, round] of shapes) {
    for (const [kind, edit] of Object.entries({ text: (x) => x, none: ofKind(''), rich: ofKind('<w:richText/>'), list: ofKind(LIST), date: ofKind(DATE), w15: both(asW15, ofKind('')) })) {
      const label = `${kind}: ${content.replace(/<\/?w:(tblPr|tblW|tblGrid|gridCol|tcPr|tcW|r|t)\b[^>]*>/g, '')}`;
      const pkg = await load(file, both(holding(content), edit));
      const before = await xmlOf(pkg);
      const filled = await pkg.customXmlParts.applyBindings();
      assert.deepEqual([filled.bound, filled.updated, filled.skipped, filled.notes?.length], [1, 0, 1, 1], label);
      assert.ok(filled.notes[0].includes(`, and round ${round}: not bound, and left as it is`), `${label}\n${filled.notes[0]}`);
      // Word's repair is said of w:dataBinding, which it was measured on
      assert.equal(filled.notes[0].includes("Word can't open"), kind !== 'w15', label);
      const written = await pkg.customXmlParts.updateFromContentControls();
      assert.deepEqual([written.updated, written.notes?.length], [0, 1], label);
      assert.ok(written.notes[0].endsWith(`, and round ${round}: its text is not written to the data`), `${label}\n${written.notes[0]}`);
      assert.equal(await xmlOf(pkg), before, `${label}: left as it is`);
      assert.equal(nodeOf(pkg).text, 'NEWVALUE', label);
    }
  }
});

test('the bound controls inside a control left as it is are filled and written back on their own', async () => {
  const own = (x) => x.match(/<w:dataBinding [^>]*>/)[0].replace('value1', 'value2');
  const pkg = await load('w0/block-one', (x) => holding(para('OUT') + inner(para('IN'), `<w:tag w:val="inner"/>${own(x)}<w:text/>`))(x));
  const second = pkg.customXmlParts.items.map((part) => part.selectSingleNode(XPATH.replace('value1', 'value2'), PREFIXES)).find((node) => node !== undefined)
    ?? pkg.customXmlParts.items.find((part) => part.selectSingleNode(XPATH, PREFIXES)).insertElement('/ns0:check56[1]', '<value2 xmlns="urn:check56"/>', PREFIXES);
  second.text = 'INNERNEW';
  const result = await pkg.customXmlParts.applyBindings();
  assert.deepEqual([result.bound, result.updated, result.skipped, result.notes.length], [2, 1, 1, 1]);
  assert.equal((await shapeOf(pkg)).text.startsWith('OUT|INNERNEW'), true);
  (await controlOf(pkg)).contentControls[0].insertText('EDITED', 'Replace');
  assert.deepEqual([nodeOf(pkg).text, second.text], ['NEWVALUE', 'EDITED']);
});

test('a date, a list, a check box or a w15 binding round a table of one cell is left with a note, which plain text fills', async () => {
  const CHECK = '<w14:checkbox xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:checked w14:val="0"/></w14:checkbox>';
  for (const [kind, edit] of Object.entries({ list: ofKind(LIST), date: ofKind(DATE), check: ofKind(CHECK), w15: both(asW15, ofKind('')) })) {
    const pkg = await load('w2/tbl-one-old', edit);
    const before = await xmlOf(pkg);
    const filled = await pkg.customXmlParts.applyBindings();
    const written = await pkg.customXmlParts.updateFromContentControls();
    assert.deepEqual([filled.updated, written.updated], [0, 0], kind);
    assert.match(filled.notes[0], /and round a table: not bound, and left as it is; only a plain-text control is bound there$/, kind);
    assert.match(written.notes[0], /and round a table: its text is not written to the data$/, kind);
    assert.equal(await xmlOf(pkg), before, kind);
    assert.equal(nodeOf(pkg).text, 'NEWVALUE', kind);
  }
});

test('an edit inside a control left as it is changes the document and not the data; one that replaces it whole by one paragraph makes it a value\'s place, and reaches the data', async () => {
  for (const mode of ['Off', 'TrackAll']) {
    for (const file of ['w0/tc-nested', 'w2/tbl-first', 'w2/tbl-para', 'w0/tr-pair', 'w0/tc-cells']) {
      const pkg = await load(file);
      pkg.changeTrackingMode = mode;
      (await controlOf(pkg)).paragraphs[0].text = 'X';
      assert.equal(nodeOf(pkg).text, 'NEWVALUE', `${file}, ${mode}`);
      assert.match(await xmlOf(pkg), />X</, `${file}, ${mode}`);
    }
  }
  const nested = await load('w0/tc-nested');
  (await nested.getBody()).tables[0].getCell(1, 0).value = 'X';
  assert.deepEqual([await shapeOf(nested), nodeOf(nested).text], [{ cells: 1, paragraphs: 1, text: 'X' }, 'X']);
  for (const file of ['w2/tbl-first', 'w2/tbl-para']) {
    const pkg = await load(file);
    (await controlOf(pkg)).insertText('X', 'Replace');
    assert.deepEqual([await shapeOf(pkg), nodeOf(pkg).text], [{ cells: 0, paragraphs: 1, text: 'X' }, 'X'], file);
  }
});

test("an OpenDoPE position condition (od:RptPosCon) is no value: not filled or written back, with no note, whatever it is round, and a second paragraph is taken in its cell", async () => {
  const condition = (xpath) => (xml) => xml.replace('w:val="bound"', 'w:val="od:RptPosCon=x7"').replace(/w:xpath="[^"]*"/, `w:xpath="${xpath}"`);
  for (const file of ['w0/tr-pair', 'w0/tc-cells', 'w0/tc-one', 'w0/tc-two', 'w0/tc-nested', 'w2/tbl-first', 'w2/tbl-one-old', 'w0/block-one']) {
    // the condition OpenDoPE writes, which selects nothing, and one that selects the node, which its tag still makes a condition
    for (const xpath of ['position()=last()', 'position()&lt;last()-1', '/ns0:check56[1]/ns0:value1[position()=last()]']) {
      const pkg = await load(file, condition(xpath));
      const before = await xmlOf(pkg);
      assert.deepEqual(await pkg.customXmlParts.applyBindings(), { bound: 1, updated: 0, skipped: 1 }, `${file} ${xpath}`);
      assert.deepEqual(await pkg.customXmlParts.updateFromContentControls(), { bound: 1, updated: 0, skipped: 1 }, `${file} ${xpath}`);
      assert.equal(await xmlOf(pkg), before, `${file} ${xpath}`);
      assert.equal(nodeOf(pkg).text, 'NEWVALUE', `${file} ${xpath}`);
    }
  }
  const pkg = await load('w0/tc-one', condition('position()=last()'));
  const control = await controlOf(pkg);
  control.paragraphs[0].insertParagraph('second', 'After');
  assert.equal(control.paragraphs.length, 2);
  control.paragraphs[0].text = 'X';
  assert.equal(nodeOf(pkg).text, 'NEWVALUE');
});

/** The custom XML parts read, their documents with a browser's `document.evaluate`: the DOM's, which throws a type error where nodes are asked of a value that isn't any. */
async function asInABrowser(pkg) {
  await pkg.customXmlParts.load();
  const asked = [];
  for (const part of pkg.customXmlParts.items) {
    part.document.evaluate = (expression, context, resolver, type, result) => { asked.push(expression); return xpath.evaluate(expression, context, resolver, type, result); };
  }
  return asked;
}

test("in a browser a position condition, or any XPath that gives a value and no nodes, doesn't stop the document being filled, written back or read (section 74)", async () => {
  const two = (first) => (xml) => {
    const [sdt] = xml.match(/<w:sdt>.*?<\/w:sdt>/s);
    return xml.replace(sdt, first(sdt).replace(/<w:id [^>]*>/, '<w:id w:val="78"/>') + sdt);   // the condition first, then a plain control
  };
  const condition = (sdt) => sdt.replace('w:val="bound"', 'w:val="od:RptPosCon=x7"').replace(/w:xpath="[^"]*"/, 'w:xpath="position()=last()"');
  const xpathOf = (x) => (sdt) => sdt.replace(/w:xpath="[^"]*"/, `w:xpath="${x}"`);
  for (const [label, first] of [['tagged', condition], ['untagged', xpathOf('position()&lt;last()-1')], ['a number', xpathOf('count(//*)')], ['text', xpathOf("concat('a','b')")]]) {
    const pkg = await load('w0/block-one', two(first));
    const asked = await asInABrowser(pkg);
    const [left, filled] = (await pkg.getBody()).contentControls;
    const text = left.text;
    assert.deepEqual(await pkg.customXmlParts.applyBindings(), { bound: 2, updated: 1, skipped: 1 }, label);
    assert.deepEqual([left.text, filled.text], [text, 'NEWVALUE'], label);
    filled.paragraphs[0].insertText('X', 'End');
    assert.equal(nodeOf(pkg).text, 'NEWVALUEX', label);
    assert.deepEqual(await pkg.customXmlParts.updateFromContentControls(), { bound: 2, updated: 0, skipped: 2 }, label);
    assert.deepEqual([left.xmlMapping.isMapped, filled.xmlMapping.isMapped], [false, true], label);
    assert.ok(asked.length > 0, `${label}: the document's own evaluator was used`);
  }
});

test("an XPath that can't be evaluated leaves its own control alone, with a note giving the reason, by every pass and engine; the rest of the document is filled and written back (section 74)", async () => {
  const faults = {
    'no XPath at all': ['w:xpath="/a/b["', "bound to /a/b\\[, an XPath that can't be evaluated \\(.+\\)"],
    'a prefix nothing declares': ['w:xpath="/nope:a[1]"', "bound to /nope:a\\[1\\], an XPath that can't be evaluated \\(.+\\)"],
    'no w:xpath': ['', 'its binding has no XPath'],
  };
  const engines = {
    'the xpath package': (pkg) => pkg.customXmlParts.load(),
    'a browser': asInABrowser,
    FontoXPath: (pkg) => { pkg.xpathEngine = new FontoXPathEngine(); return pkg.customXmlParts.load(); },
  };
  const PICTURE = '<w:picture/>';
  for (const [fault, [attribute, reason]] of Object.entries(faults)) {
    for (const [engine, use] of Object.entries(engines)) {
      for (const [kind, edit] of [['text', (x) => x], ['picture', (x) => x.replace('<w:text/>', PICTURE)]]) {
        const label = `${fault}, ${engine}, ${kind}`;
        const pkg = await load('w0/block-one', (xml) => {
          const [sdt] = xml.match(/<w:sdt>.*?<\/w:sdt>/s);
          return xml.replace(sdt, edit(sdt.replace(/<w:id [^>]*>/, '<w:id w:val="78"/>').replace('w:val="bound"', 'w:val="broken"').replace(/w:xpath="[^"]*"/, attribute)) + sdt);
        });
        await use(pkg);
        const [left, filled] = (await pkg.getBody()).contentControls;
        const was = left.text;
        const result = await pkg.customXmlParts.applyBindings();
        assert.deepEqual([result.bound, result.updated, result.skipped, result.notes?.length], [2, 1, 1, 1], label);
        assert.match(result.notes[0], new RegExp(`^\\S.*: ${reason}; left as it is$`), label);
        assert.deepEqual([left.text, filled.text], [was, 'NEWVALUE'], label);
        // an edit in either is taken, and the filled one's reaches its node
        if (kind === 'text') left.paragraphs[0].insertText('Y', 'End');
        filled.paragraphs[0].insertText('X', 'End');
        assert.equal(nodeOf(pkg).text, 'NEWVALUEX', label);
        const back = await pkg.customXmlParts.updateFromContentControls();
        assert.deepEqual([back.bound, back.updated, back.skipped, back.notes?.length], [2, 0, 2, 1], label);
        assert.match(back.notes[0], new RegExp(`^\\S.*: ${reason}; its (text|picture) is not written to the data$`), label);
        await WordprocessingMLPackage.load(await pkg.save());
      }
    }
  }
  // an error of this package's own says nothing of the XPath, and isn't a note: an engine that isn't ready
  const pkg = await load('w0/block-one');
  pkg.xpathEngine = { ready: async () => {}, isReady: false, select: () => { throw new Docx4JException('The XPath engine is not ready yet'); }, selectValue: () => undefined };
  await assert.rejects(pkg.customXmlParts.applyBindings(), /not ready yet/);
});

test('a position condition whose w:storeItemID names no part is left with no note either: it says nothing about a part', async () => {
  const pkg = await load('w0/tc-one', (x) => x.replace('w:val="bound"', 'w:val="od:RptPosCon=x7"').replace(/w:xpath="[^"]*"/, 'w:xpath="position()=last()"')
    .replace(/w:storeItemID="[^"]*"/, 'w:storeItemID="{00000000-0000-4000-8000-000000000001}"'));
  assert.deepEqual(await pkg.customXmlParts.applyBindings(), { bound: 1, updated: 0, skipped: 1 });
});

test('updateFromContentControls with nothing edited changes no data, after a fill or before one, however often', async () => {
  for (const round of ['w0', 'w1', 'w2']) {
    for (const { shape } of await wordOf(round)) {
      if (shape.startsWith('unbound-')) continue;
      const pkg = await load(`${round}/${shape}`);
      const value = nodeOf(pkg).text;
      for (let i = 0; i < 2; i++) {
        await pkg.customXmlParts.applyBindings();
        await pkg.customXmlParts.updateFromContentControls();
        // a date is written back in Word's stored form
        assert.equal(nodeOf(pkg).text, shape === 'tc-date' ? `${value}T00:00:00` : value, `${shape}, round ${i + 1}`);
      }
    }
  }
  // before a fill: the files whose first cell shows the value already, with other text or none beside it
  for (const name of ['w0/same-tr-pair', 'w0/same-tr-rows', 'w0/same-tc-cells', 'w0/same-tc-two', 'w2/tr-first', 'w2/tr-rows-first', 'w2/tc-cells-first', 'w2/tbl-first']) {
    const pkg = await load(name);
    await pkg.customXmlParts.updateFromContentControls();
    assert.equal(nodeOf(pkg).text, 'NEWVALUE', name);
  }
  // a row says so, and a cell of two paragraphs gives its first alone, the one a fill writes
  const row = await load('w0/tr-pair');
  const left = await row.customXmlParts.updateFromContentControls();
  assert.deepEqual([left.updated, left.skipped], [0, 1]);
  assert.match(left.notes[0], /round a table row: its text is not written to the data/);
  const two = await load('w0/tc-two');
  const first = await two.customXmlParts.updateFromContentControls();
  assert.equal(nodeOf(two).text, 'OLD1');
  assert.match(first.notes[0], /only the first is its value/);
});

/** Edits of what a bound control holds, by a body view over its paragraph's holder; those Word's one paragraph can't take last. */
const EDITS = {
  "body.insertText('Start')": [(b) => b.insertText('X', 'Start'), 'XOLD1'],
  "body.insertText('End')": [(b) => b.insertText('X', 'End'), 'OLD1X'],
  "body.insertText('Replace')": [(b) => b.insertText('X', 'Replace'), 'X'],
  'body.insertText of two lines': [(b) => b.insertText('A\nB', 'Replace'), 'AB'],
  'body.clear': [(b) => b.clear(), ''],
  'body.replaceText': [(b) => b.replaceText('LD', 'X'), 'OX1'],
  'paragraph.text': [(b) => { b.paragraphs[0].text = 'X'; }, 'X'],
  "paragraph.insertText('Replace')": [(b) => b.paragraphs[0].insertText('X', 'Replace'), 'X'],
  'paragraph.insertText of two lines': [(b) => b.paragraphs[0].insertText('A\nB', 'End'), 'OLD1AB'],
  'paragraph.delete': [(b) => b.paragraphs[0].delete(), ''],
  "range.insertText('Replace')": [(b) => b.getRange('Content').insertText('X', 'Replace'), 'X'],
  'range.delete': [(b) => b.getRange('Whole').delete(), ''],
  "a hit's insertText('Replace')": [(b) => b.search('LD')[0].insertText('X', 'Replace'), 'OX1'],
  "paragraph.insertOoxml('End')": [(b) => b.paragraphs[0].insertOoxml(P('X'), 'End'), 'OLD1X'],
  "range.insertOoxml('Replace')": [(b) => b.getRange('Content').insertOoxml(P('X'), 'Replace'), 'X'],
  // a break of its own is written in a single-line control too, where a typed one is dropped (section 73.5)
  "paragraph.insertBreak('Line')": [(b) => b.paragraphs[0].insertBreak('Line', 'End'), 'OLD1\n'],
  // several paragraphs, or a table, at an edge
  "paragraph.insertOoxml of two at 'End'": [(b) => b.paragraphs[0].insertOoxml(P('X') + P('Y'), 'End'), /^GeneralException/],
  "paragraph.insertOoxml('After')": [(b) => b.paragraphs[0].insertOoxml(P('X'), 'After'), /^GeneralException/],
  "a hit's insertOoxml of two": [(b) => b.search('LD')[0].insertOoxml(P('X') + P('Y'), 'Before'), /^GeneralException/],
  // tracked, what they replace stays beside what goes in, so there they are refused
  "body.insertOoxml('Replace')": [(b) => b.insertOoxml(P('X'), 'Replace'), 'X', /^GeneralException/],
  "paragraph.insertOoxml('Replace')": [(b) => b.paragraphs[0].insertOoxml(P('X'), 'Replace'), 'X', /^GeneralException/],
  'body.insertOoxml of two': [(b) => b.insertOoxml(P('X') + P('Y'), 'Replace'), /^GeneralException/],
  'range.insertOoxml of two': [(b) => b.getRange('Content').insertOoxml(P('X') + P('Y'), 'Replace'), /^GeneralException/],
  'body.insertXml': [(b) => b.insertXml(P('X'), 'End'), /^GeneralException/],
  'body.insertParagraph': [(b) => b.insertParagraph('X', 'End'), /^NotSupportedError|^NotImplemented/],
  'paragraph.insertParagraph': [(b) => b.paragraphs[0].insertParagraph('X', 'Before'), /^NotSupportedError|^NotImplemented/],
  'range.insertParagraph': [(b) => b.search('LD')[0].insertParagraph('X', 'After'), /^NotSupportedError|^NotImplemented/],
  'body.insertTable': [(b) => b.insertTable(1, 1, 'End'), /^InvalidArgument/],
  'body.insertContentControl': [(b) => b.insertContentControl(), /^NotSupportedError|^NotImplemented/],
  'paragraph.insertContentControl': [(b) => b.paragraphs[0].insertContentControl(), /^NotSupportedError|^NotImplemented/],
};

test('every edit in a bound cell, a bound table of one cell and a bound block control alike reaches the node, or is refused with nothing changed; tracked and untracked', async () => {
  for (const [name, [edit, untracked, tracked = untracked]] of Object.entries(EDITS)) {
    for (const mode of ['Off', 'TrackAll']) {
      const expected = mode === 'Off' ? untracked : tracked;
      for (const file of ['w0/tc-one', 'w2/tbl-one-old', 'w0/block-one']) {
        const label = `${name}, ${file}, ${mode}`;
        const pkg = await load(file, file === 'w2/tbl-one-old' ? (x) => x.replace(/(<w:sdtContent>.*?<w:t[^>]*>)[^<]*/s, '$1OLD1') : undefined);
        const node = nodeOf(pkg);
        node.text = 'OLD1';
        const paragraph = (await controlOf(pkg)).paragraphs[0];
        assert.equal(paragraph.text, 'OLD1', label);
        const body = paragraph.parentBody.sub(paragraph.p.PARENT);
        pkg.changeTrackingMode = mode;
        const before = await xmlOf(pkg);
        if (typeof expected !== 'string') {
          await assert.rejects(async () => edit(body), (e) => expected.test(`${e.code ?? e.name}`) || expected.test(e.name), label);
          assert.equal(await xmlOf(pkg), before, `${label}: nothing changed`);
          assert.equal(node.text, 'OLD1', label);
          continue;
        }
        await edit(body);
        assert.equal(node.text, expected, label);
        assert.equal((await controlOf(pkg)).text.replaceAll('\u000b', '\n'), expected, label);
        assert.ok((await shapeOf(pkg)).paragraphs <= 1, `${label}: one paragraph`);
      }
    }
  }
});

test('cell.value, row.values and table.values reach the node of a bound cell; in a bound row they leave the data alone', async () => {
  for (const mode of ['Off', 'TrackAll']) {
    for (const [name, edit] of [
      ['cell.value', (t) => { t.getCell(1, 0).value = 'EDITED'; }],
      ['row.values', (t) => { t.rows[1].values = ['EDITED', 'RIGHT']; }],
      ['table.values', (t) => { t.values = [['a', 'b'], ['EDITED', 'c'], ['d', 'e']]; }],
    ]) {
      for (const [file, value] of [['w0/tc-one', 'EDITED'], ['w0/tc-one-none', 'EDITED'], ['w0/tc-one-rich', 'EDITED'], ['w0/tr-pair', 'NEWVALUE']]) {
        const pkg = await load(file);
        pkg.changeTrackingMode = mode;
        const table = (await pkg.getBody()).tables[0];
        edit(table);
        assert.equal(nodeOf(pkg).text, value, `${name}, ${file}, ${mode}`);
        assert.equal(table.getCell(1, 0).value, 'EDITED', `${name}, ${file}, ${mode}`);
      }
    }
  }
  // a list's node takes the entry's value; the cell keeps its paragraph's own properties
  const list = await load('w0/tc-one', ofKind(LIST));
  (await list.getBody()).tables[0].getCell(1, 0).value = 'Old';
  assert.equal(nodeOf(list).text, 'OLD1');
  const plain = await load('w0/tc-one');
  const jc = (await controlOf(plain)).paragraphs[0].p.pPr.jc.val;
  (await plain.getBody()).tables[0].getCell(1, 0).value = 'EDITED';
  assert.equal((await controlOf(plain)).paragraphs[0].p.pPr.jc.val, jc);
  // a cell with no control round it is replaced as before, by one paragraph
  const free = (await plain.getBody()).tables[0].getCell(2, 0);
  free.value = 'one\ntwo';
  assert.equal(free.value, 'one\u000btwo');
});

test('text written over a bound cell\'s prompt takes its place, clears the flag and reaches the node, by every route', async () => {
  const routes = {
    'control.insertText': (c) => c.insertText('X', 'Replace'),
    'body.insertText': (c, cell) => cell.body.insertText('X', 'End'),
    'cell.value': (c, cell) => { cell.value = 'X'; },
    'paragraph.text': (c, cell) => { cell.paragraphs[0].text = 'X'; },
    'paragraph.insertText': (c, cell) => cell.paragraphs[0].insertText('X', 'Start'),
  };
  for (const kind of [undefined, ofKind(''), ofKind('<w:comboBox/>')]) {
    for (const [name, write] of Object.entries(routes)) {
      const pkg = await load('w0/tc-empty', kind);
      await pkg.customXmlParts.applyBindings();
      const control = await controlOf(pkg);
      assert.equal(control.isShowingPlaceholder, true, name);
      write(control, (await pkg.getBody()).tables[0].getCell(1, 0));
      assert.equal(control.isShowingPlaceholder, false, name);
      assert.equal(control.text, 'X', name);
      assert.equal(nodeOf(pkg).text, 'X', name);
      assert.doesNotMatch(JSON.stringify(control.paragraphs[0].p.content.map((r) => r.value.rPr?.rStyle ?? null)), /Placeholder/, name);
    }
  }
});

test('a control round a cell: insertText replaces the cell\'s text where it is bound; a bound one reads as plain text, as Word reads it', async () => {
  const pkg = await load('w0/tc-one');
  (await controlOf(pkg)).insertText('EDITED', 'Replace');
  assert.deepEqual(await shapeOf(pkg), { cells: 1, paragraphs: 1, text: 'EDITED' });
  assert.equal(nodeOf(pkg).text, 'EDITED');
  for (const name of ['w0/tc-one', 'w0/tc-one-none', 'w0/tc-one-rich', 'w2/tbl-one-old']) {
    const other = await load(name);
    assert.equal((await controlOf(other)).type, 'PlainText', name);
    assert.equal((await other.getBody()).getContentControls({ types: ['PlainText'] }).length, 1, name);
  }
  assert.equal((await controlOf(await load('w0/tc-one-none', unbound))).type, 'RichText');
  // an unbound one takes blocks as before, and insertText('Replace') on it is refused as before
  const free = await load('w0/tc-one-none', unbound);
  const controlled = await controlOf(free);
  const cell = (await free.getBody()).tables[0].getCell(1, 0);
  cell.body.insertParagraph('second', 'End');
  assert.equal(cell.paragraphs.length, 2);
  assert.throws(() => controlled.insertText('x', 'Replace'), /holds cells; replace the text of its cells/);
});

test('a new column goes beside a bound or plain-text control round an edge cell, never into it; into a rich-text one, as before', async () => {
  const rowOf = async (pkg) => (await xmlOf(pkg)).split('<w:tr')[2].match(/<w:sdt>|<\/w:sdt>|<w:tc>/g).join('').replace(/<\/?w:/g, '').replace(/>/g, ' ').trim();
  const values = [['n'], ['n'], ['n']];
  const added = async (name, edit, add) => { const pkg = await load(name, edit); const table = (await pkg.getBody()).tables[0]; add(table); const out = await rowOf(pkg); await WordprocessingMLPackage.load(await pkg.save()); return out; };
  const start = (t) => t.addColumns('Start', 1, values);
  const before = (t) => t.getCell(1, 0).insertColumns('Before', 1, values);
  const end = (t) => t.addColumns('End', 1, values);
  assert.equal(await added('w0/tc-one', undefined, start), 'tc sdt tc sdt tc');
  assert.equal(await added('w0/tc-one', undefined, before), 'tc sdt tc sdt tc');
  assert.equal(await added('w0/tc-one', unbound, start), 'tc sdt tc sdt tc', 'w:text, unbound');
  assert.equal(await added('w0/tc-one', undefined, (t) => t.getCell(1, 0).insertColumns('After', 1, values)), 'sdt tc sdt tc tc');
  assert.equal(await added('w0/tc-span', undefined, end), 'sdt tc sdt tc');
  assert.equal(await added('w0/tc-cells', undefined, end), 'sdt tc tc sdt tc');
  assert.equal(await added('w0/tc-cells', undefined, start), 'tc sdt tc tc sdt');
  assert.equal(await added('w0/tc-one', both(unbound, ofKind('')), start), 'sdt tc tc sdt tc', 'rich text, unbound');
});

test('setMapping on a control round a row, several cells, a table or a cell of two paragraphs is refused with nothing changed, whatever its kind', async () => {
  for (const kind of [undefined, ofKind(LIST), ofKind(DATE), ofKind('<w:richText/>')]) {
    for (const file of ['w0/tr-pair', 'w0/tr-single', 'w0/tc-cells', 'w0/tc-two', 'w2/tbl-first']) {
      const rich = kind?.('<w:text/>') === '<w:richText/>';
      if (rich && ['w0/tc-two', 'w2/tbl-first'].includes(file)) continue;   // w15:dataBinding, which may hold blocks (section 61.6)
      const pkg = await load(file, kind ? both(unbound, kind) : unbound);
      const control = await controlOf(pkg);
      const before = await xmlOf(pkg);
      assert.throws(() => control.xmlMapping.setMapping(XPATH, PREFIXES), NotSupportedError, file);
      assert.throws(() => control.xmlMapping.setMappingByNode(nodeOf(pkg)), NotSupportedError, file);
      assert.equal(await xmlOf(pkg), before, file);
    }
  }
  // a cell of one paragraph takes one, and its value
  const cell = await load('w0/tc-one', unbound);
  assert.equal((await controlOf(cell)).xmlMapping.setMapping(XPATH, PREFIXES), true);
  assert.deepEqual(await shapeOf(cell), { cells: 1, paragraphs: 1, text: 'NEWVALUE' });
  // a repeating section wraps rows by design
  const repeat = await load('w0/tr-pair', both(unbound, ofKind('<w15:repeatingSection xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"/>')));
  assert.equal((await controlOf(repeat)).xmlMapping.setMapping(XPATH, PREFIXES), true);
  const result = await repeat.customXmlParts.applyBindings();
  assert.deepEqual(result, { bound: 1, updated: 0, skipped: 1 });
});

test('xmlMapping.delete takes the w:text off a control round a row, several cells or a table, which Word repairs unbound too, and leaves a cell\'s', async () => {
  for (const [file, kept] of [['w0/tr-pair', false], ['w0/tc-cells', false], ['w2/tbl-first', false], ['w0/tc-one', true], ['w2/tbl-one-old', true], ['w0/block-one', true]]) {
    const pkg = await load(file);
    const control = await controlOf(pkg);
    control.xmlMapping.delete();
    const xml = await xmlOf(pkg);
    assert.doesNotMatch(xml, /dataBinding/, file);
    assert.equal(/<w:text\/>/.test(xml), kept, file);
  }
});

test("insertContentControl('PlainText') over a table of more than one cell is refused with nothing changed; a rich-text one, and one over a table of one cell, are made", async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = await pkg.getBody();
  body.insertParagraph('before', 'End');
  const table = body.insertTable(2, 2, 'End', [['a', 'b'], ['c', 'd']]);
  const before = await xmlOf(pkg);
  assert.throws(() => table.getRange().insertContentControl('PlainText'), NotSupportedError);
  assert.throws(() => body.insertContentControl('PlainText'), NotSupportedError);
  assert.equal(await xmlOf(pkg), before);
  assert.equal(table.getRange().insertContentControl('RichText').type, 'RichText');
  const one = body.insertTable(1, 1, 'End', [['only']]);
  assert.equal(one.getRange().insertContentControl('PlainText').type, 'PlainText');
});

test('a control in each branch of an mc:AlternateContent is bound in every branch; one in a text box is not reached, a known gap (Word fills it on open)', async () => {
  for (const { shape } of await wordOf('w1')) {
    const pkg = await load(`w1/${shape}`);
    const result = await pkg.customXmlParts.applyBindings();
    const xml = await xmlOf(pkg);
    if (shape.startsWith('box-')) {
      assert.deepEqual(result, { bound: 0, updated: 0, skipped: 0 }, shape);
      assert.match(xml, /OLDC/, shape);
    } else {
      assert.deepEqual(result, { bound: 1, updated: 1, skipped: 0 }, shape);
      assert.doesNotMatch(xml, /OLD[CF]/, shape);
    }
  }
});

/** The kinds round's files: the name, whether Word opened it silently, and the value the control shows for its node. */
const SHOWN = { list: 'Shown', combo: 'Shown', date: '29 December 2026', check: '\u2612', w15: 'NEWVALUE', text: 'NEWVALUE' };
const kinds = async () => JSON.parse(await readFile(new URL('kinds/manifest.json', dir), 'utf8')).files.filter((f) => f.opened)
  .map((f) => { const name = f.name.replace('.word.docx', ''); return { name, silent: f.opened === 'silent', ...FILES[name], shown: SHOWN[FILES[name].kind] }; });

test("the kinds round: the files are what build-kinds.mjs writes, and Word's saves of them", async () => {
  const { files } = JSON.parse(await readFile(new URL('kinds/manifest.json', dir), 'utf8'));
  assert.equal(files.length, 2 * Object.keys(FILES).length);
  for (const { name, sha1 } of files) assert.equal(createHash('sha1').update(await read(`kinds/${name}`)).digest('hex'), sha1, name);
  for (const name of Object.keys(FILES)) {
    const built = unzipSync(await buildFile(name));
    const given = unzipSync(await read(`kinds/${name}.docx`));
    for (const part of Object.keys(given)) assert.equal(strFromU8(built[part]), strFromU8(given[part]), `${name} ${part}`);
  }
  for (const { name, silent, count, kind } of await kinds()) assert.equal(silent, count === 'one' || kind === 'w15', name);
});

test('a control of any kind is filled with one paragraph of the value, which is all Word keeps; what follows it stays where it is; and nothing grows', async () => {
  for (const { name, place, count, kind, shown } of await kinds()) {
    const word = await load(`kinds/${name}.word`);
    // Word's save: one paragraph with the value. A w15 block of two loses its paragraph break as well, and the next paragraph goes in
    const swallowed = kind === 'w15' && place === 'block' && count !== 'one';
    assert.deepEqual(await shapeOf(word), { cells: place === 'tc' ? 1 : 0, paragraphs: 1, text: swallowed ? 'NEWVALUEAfter.' : shown }, `Word's ${name}`);
    const pkg = await load(`kinds/${name}`);
    const value = nodeOf(pkg).text;
    const result = await pkg.customXmlParts.applyBindings();
    assert.deepEqual([result.bound, result.updated, result.skipped, result.notes?.length ?? 0], [1, 1, 0, count === 'one' ? 0 : 1], name);
    if (count !== 'one') assert.match(result.notes[0], /^Bound: held 1 other block besides its value, removed with the text there/, name);
    assert.deepEqual(await shapeOf(pkg), { cells: place === 'tc' ? 1 : 0, paragraphs: 1, text: shown }, name);
    assert.equal((await pkg.getBody()).paragraphs.at(-1).text, 'After.', name);
    assert.equal((await controlOf(pkg)).paragraphs[0].p.pPr.jc.val, 'center', `${name}: the first paragraph's own properties, where Word keeps the last's`);
    for (let i = 0; i < 2; i++) {
      await pkg.customXmlParts.updateFromContentControls();
      assert.equal(nodeOf(pkg).text, kind === 'date' ? `${value}T00:00:00` : value, `${name}, round ${i + 1}`);
      await pkg.customXmlParts.applyBindings();
    }
    assert.deepEqual(await shapeOf(pkg), { cells: place === 'tc' ? 1 : 0, paragraphs: 1, text: shown }, name);
  }
});

test("a bookmark's, a comment's or a permission's marker beside the control's paragraph doesn't stop the fill, and stays, its other half inside or out", async () => {
  const markers = [['<w:bookmarkStart w:id="5" w:name="b5"/>', '<w:bookmarkEnd w:id="5"/>'], ['<w:commentRangeStart w:id="0"/>', '<w:commentRangeEnd w:id="0"/>'], ['<w:permStart w:id="9" w:edGrp="everyone"/>', '<w:permEnd w:id="9"/>']];
  for (const [start, end] of markers) {
    for (const { name, place, count, kind, shown } of (await kinds()).filter((f) => f.kind !== 'text')) {
      for (const from of ['<w:sdtContent>', '<w:sdt>']) {   // both halves in the control, or only the end
        const label = `${name}, ${start.slice(3, 15)}, ${from}`;
        const pkg = await load(`kinds/${name}`, (x) => x.replace(from, from === '<w:sdt>' ? start + from : from + start).replace('</w:sdtContent>', `${end}</w:sdtContent>`));
        const result = await pkg.customXmlParts.applyBindings();
        assert.equal(result.updated, 1, label);
        assert.equal(result.notes?.length ?? 0, count === 'one' ? 0 : 1, `${label}: a marker is no block`);
        assert.deepEqual(await shapeOf(pkg), { cells: place === 'tc' ? 1 : 0, paragraphs: 1, text: shown }, label);
        const xml = await xmlOf(pkg);
        for (const marker of [start, end]) assert.ok(xml.includes(marker.match(/<w:\w+/)[0]), `${label}: ${marker}`);
      }
    }
  }
});

test('a second paragraph in a bound list, combo box, date or check box is refused with nothing changed, at block level and in a cell, tracked and not', async () => {
  for (const { name, kind } of (await kinds()).filter((f) => ['block-one', 'tc-two'].includes(`${f.place}-${f.count}`) && !['w15', 'text'].includes(f.kind))) {
    for (const mode of ['Off', 'TrackAll']) {
      const pkg = await load(`kinds/${name}`);
      await pkg.customXmlParts.applyBindings();
      pkg.changeTrackingMode = mode;
      const paragraph = (await controlOf(pkg)).paragraphs[0];
      const body = paragraph.parentBody.sub(paragraph.p.PARENT);
      const before = await xmlOf(pkg);
      const value = nodeOf(pkg).text;
      for (const edit of [(b) => b.insertParagraph('X', 'End'), (b) => b.paragraphs[0].insertParagraph('X', 'After'), (b) => b.insertTable(1, 1, 'End'),
        (b) => b.insertOoxml(P('X') + P('Y'), 'Replace'), (b) => b.paragraphs[0].insertOoxml(P('X') + P('Y'), 'End')]) {
        await assert.rejects(async () => edit(body), /one paragraph/, `${name}, ${mode}, ${edit}`);
      }
      assert.equal(await xmlOf(pkg), before, `${name}, ${mode}`);
      assert.equal(nodeOf(pkg).text, value);
      if (kind === 'check') continue;
      // the text goes in place of the one paragraph's, and an entry's text into the data as its value
      body.insertText(kind === 'date' ? 'soon' : 'Other', 'Replace');
      assert.equal((await controlOf(pkg)).paragraphs.length, 1, `${name}, ${mode}`);
      if (kind !== 'date') assert.equal(nodeOf(pkg).text, 'v2', `${name}, ${mode}`);
    }
  }
});

test("mapping a rich-text block control of two paragraphs to a node holding text leaves it one, as Word's own mapping does (check 35, 1b)", async () => {
  const pkg = await load('kinds/block-two-w15', (x) => x.replace(/<w15:dataBinding[^>]*\/>/, ''));
  const control = await controlOf(pkg);
  assert.equal(control.paragraphs.length, 2);
  assert.equal(control.xmlMapping.setMapping(XPATH, PREFIXES), true);
  assert.match(await xmlOf(pkg), /<w15:dataBinding /);
  assert.deepEqual(await shapeOf(pkg), { cells: 0, paragraphs: 1, text: 'NEWVALUE' });
});
