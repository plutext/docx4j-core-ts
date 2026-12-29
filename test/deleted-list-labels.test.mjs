// CR-012 section 34: a paragraph whose mark is tracked as deleted (or moved away) isn't counted by its list in
// Body.listLabels() and ListItem.listString, and has its level's first number wherever it stands, as Office JS has it. Held to
// Word twice: the round core-ts-delcount-labels (test/deleted-list-labels/: each job's own script, run here through the Word
// shim), and Word's ListFormat.ListString for the 79 list paragraphs of docx4j's clause-numbers probe (test/clause-numbers/).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { WordprocessingMLPackage } from '../dist/index.mjs';
import { Word } from '../dist/office-js/index.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const probe = (name) => readFile(join(here, 'clause-numbers', name));
const CHANGE = ' w:id="1" w:author="A" w:date="2026-12-29T00:00:00Z"';
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

/** The labels of a body's paragraphs, each by its text, or its text in the original where it is deleted. */
async function labelsOf(pkg) {
  const body = await pkg.getBody();
  const labels = body.listLabels();
  return body.paragraphs.map((p) => [p.text || p.getText({ view: 'original' }), labels.get(p.p)]);
}

test('the probes and Word\'s answers are the files recorded', async () => {
  for (const [dir, count] of [['clause-numbers', 3], ['deleted-list-labels', 18]]) {
    const { files } = JSON.parse(await readFile(join(here, dir, 'manifest.json'), 'utf8'));
    assert.equal(files.length, count, dir);
    for (const { name, sha1 } of files) assert.equal(createHash('sha1').update(await readFile(join(here, dir, name))).digest('hex'), sha1, name);
  }
});

/** Each document's paragraphs, and those of them whose mark is deleted or moved away. */
const ROUND = { 'dc1-one-level': [43, 17], 'dc2-levels-moves': [32, 8], 'dc3-start-override': [17, 8], 'dc4-headings': [22, 4] };
const round = (name) => readFile(join(here, 'deleted-list-labels', name));

/** The round's own script, run on a document through the Word shim. */
async function shimRun(name) {
  const pkg = await WordprocessingMLPackage.load(await round(`${name}.docx`));
  await pkg.getBody();
  let click;
  const out = { value: '' };
  const document = { getElementById: (id) => (id === 'out' ? out : { addEventListener: (_, f) => { click = f; } }) };
  new Function('document', 'Word', 'Office', (await round('check-script.js')).toString('utf8'))(
    document, { run: (fn) => Word.run(pkg, fn) }, { context: { diagnostics: {} } });
  click();
  for (let i = 0; i < 800 && !out.value; i++) await new Promise((r) => setTimeout(r, 10));
  return JSON.parse(out.value);
}

test('the round: listString, level and siblingIndex are Office JS\'s for every paragraph of the four documents', async () => {
  for (const [name, [paragraphs, deleted]] of Object.entries(ROUND)) {
    const result = JSON.parse(await round(`results/${name}.result.json`));
    assert.equal(result.opened, 'silent', name);
    assert.equal(result.complete, true, name);
    const word = JSON.parse(await round(`results/${name}.check-result.json`));
    assert.deepEqual(word.errors, {}, name);
    assert.deepEqual([word.viewBefore, word.viewAfter], [{ markup: 'All', view: 'Final' }, { markup: 'All', view: 'Final' }], name);
    assert.equal(word.paragraphs.length, paragraphs, name);
    const ours = await shimRun(name);
    assert.deepEqual(ours.paragraphs.map((p) => p.item), word.paragraphs.map((p) => p.item), name);
    // the paragraphs whose mark is gone in the current text: each at its level's first number, whatever stands before it
    const gone = word.paragraphs.filter((p) => p.original.endsWith('\r') && !p.current.endsWith('\r'));
    assert.equal(gone.length, deleted, name);
    for (const p of gone) assert.equal(p.item.siblingIndex, 0, p.original);
    assert.deepEqual([...new Set(gone.map((p) => p.item.listString))].filter((s) => !['1.', '(a)', '1', '1.1'].includes(s)), [], name);
  }
});

test('every label is Word\'s: the 79 list paragraphs of clause-numbers, a deleted one and those after it among them', async () => {
  const log = (await probe('clause-numbers-log.txt')).toString('utf8').replace(/\r/g, '').split('\n');
  const from = log.findIndex((line) => line.includes('cn-1 : 79 list paragraphs'));
  const word = [];
  for (let i = from + 1; word.length < 79; i++) {
    const m = /  label (\S+) '(.*)' level (\d+) type \d+$/.exec(log[i]);
    assert.ok(m, log[i]);
    word.push([m[1], m[2], Number(m[3]) - 1]);
  }
  const ours = (await labelsOf(await WordprocessingMLPackage.load(await probe('cn-1-labels.docx'))))
    .filter(([, label]) => label !== undefined).map(([text, label]) => [text.split(' ')[0], label.listString, label.level]);
  assert.deepEqual(ours, word);
  const T = Object.fromEntries(word.map(([id, label]) => [id, label]));
  assert.deepEqual([T.T1, T.T2, T.T3, T.T4], ['1.', '1.', '(a)', '2.'], 'T2 is the deleted one');
});

/** docx4j's labels-and-struck document with this body, and its numbering part replaced: list 1 `1.` `(a)`, list 2 the same restarted. */
async function built(paragraphs) {
  const entries = unzipSync(await readFile(join(here, 'labels-and-struck', 'text-labels-and-struck.docx')));
  const MARK = { deleted: `<w:rPr><w:del${CHANGE}/></w:rPr>`, moved: `<w:rPr><w:moveFrom${CHANGE}/></w:rPr>`, inserted: `<w:rPr><w:ins${CHANGE}/></w:rPr>` };
  // the text's own revision, as Word writes it beside its mark's; a move's source between its range markers
  const RUN = {
    deleted: (t) => `<w:del${CHANGE}><w:r><w:delText>${t}</w:delText></w:r></w:del>`,
    inserted: (t) => `<w:ins${CHANGE}><w:r><w:t>${t}</w:t></w:r></w:ins>`,
    moved: (t) => `<w:moveFromRangeStart w:id="7" w:author="A" w:date="2026-12-29T00:00:00Z" w:name="m"/><w:moveFrom${CHANGE}><w:r><w:t>${t}</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id="7"/>`,
  };
  const body = paragraphs.map(([text, mark = '', { numId = 1, ilvl = 0 } = {}]) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>${MARK[mark] ?? ''}</w:pPr>`
    + `${RUN[mark]?.(text) ?? `<w:r><w:t>${text}</w:t></w:r>`}</w:p>`).join('');
  const level = (ilvl, fmt, text) => `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/></w:lvl>`;
  entries['word/document.xml'] = strToU8(strFromU8(entries['word/document.xml']).replace(/<w:body>.*<\/w:body>/s, `<w:body>${body}</w:body>`));
  entries['word/numbering.xml'] = strToU8(`<w:numbering ${NS}><w:abstractNum w:abstractNumId="0">${level(0, 'decimal', '%1.')}${level(1, 'lowerLetter', '(%2)')}</w:abstractNum>`
    + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    + '<w:num w:numId="2"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num></w:numbering>');
  return WordprocessingMLPackage.load(zipSync(entries));
}
const strings = async (paragraphs) => (await labelsOf(await built(paragraphs))).map(([, label]) => label.listString);

test('a live paragraph has the number it has once every change is accepted; an inserted one counts', async () => {
  const rows = [['a'], ['b', 'deleted'], ['c'], ['d', 'moved'], ['e', 'deleted'], ['f', 'inserted'], ['g']];
  assert.deepEqual(await strings(rows), ['1.', '1.', '2.', '1.', '1.', '3.', '4.']);
  const accepted = await built(rows);
  await accepted.acceptAllRevisions();
  assert.deepEqual((await labelsOf(accepted)).map(([, label]) => label.listString), ['1.', '2.', '3.', '4.']);
});

test('deleted at the start of a list, or alone in one: the first number, which the next paragraph then takes', async () => {
  assert.deepEqual(await strings([['a', 'deleted'], ['b', 'deleted'], ['c'], ['d']]), ['1.', '1.', '1.', '2.']);
  // a w:num that starts the list again: at its own start, not where the shared count was left
  const two = { numId: 2 };
  assert.deepEqual(await strings([['a'], ['b'], ['c', 'deleted', two], ['d', '', two], ['e', 'deleted', two], ['f', '', two]]), ['1.', '2.', '1.', '1.', '1.', '2.']);
});

test('levels: a deleted paragraph doesn\'t start the deeper ones again, and in a deeper level has that level\'s first number', async () => {
  const deep = { ilvl: 1 };
  assert.deepEqual(await strings([['a'], ['b', '', deep], ['c', 'deleted'], ['d', '', deep], ['e', 'deleted', deep], ['f'], ['g', 'deleted', deep], ['h', '', deep]]),
    ['1.', '(a)', '1.', '(b)', '(a)', '2.', '(a)', '(a)']);
});

test('ListItem.listString and siblingIndex are the same walk\'s', async () => {
  const body = await (await built([['a'], ['b', 'deleted'], ['c']])).getBody();
  assert.deepEqual(body.paragraphs.map((p) => [p.listItem.listString, p.listItem.siblingIndex]), [['1.', 0], ['1.', 0], ['2.', 1]]);
  // reading twice gives the same: a label takes no number from anything
  assert.deepEqual([...body.listLabels().values()], [...body.listLabels().values()]);
});
