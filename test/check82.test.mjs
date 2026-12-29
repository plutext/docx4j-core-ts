// Word check 82 (CR-012 section 32.1): what Office JS's text does with a run hidden by a table style's w:vanish, its own or a
// conditional format's, and with the toggle cases of the portfolio's round toggle-w1. The portfolio's Word bridge round
// core-ts-table-vanish (test/check82/, Word's results copied unedited with a SHA-1 manifest): Office JS's Paragraph.text and
// Word's PDF both follow the full resolution, the table style a level beneath the paragraph style and toggles combined, as
// the text model reads it since section 32. This package's Paragraph.text, whose hidden rule (`hiddenRunsOf`) left the
// table style out and so differed from Word's in 11 cases, reads it too since section 32.2.
import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { OpcPackage, WordprocessingMLPackage, Texts, PlainText, TextOptions } from '../dist/index.mjs';
import { Word } from '../dist/office-js/index.mjs';
import { parseXml, serializeXml } from '../dist/xml/dom.mjs';
import { check82Template } from './check82/build.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const dir = join(here, 'check82');
const read = (name) => readFile(join(dir, name));
const manifest = JSON.parse(await read('manifest.json'));

/** Each check job's input. */
const INPUTS = {
  '82a-toggle-styles': join(here, 'toggle-w1', 'tg1-styles.docx'),
  '82b-toggle-defaults': join(here, 'toggle-w1', 'tg2-defaults.docx'),
  '82c-table-vanish': join(dir, '82-table-vanish.docx'),
};


class DOMParser { parseFromString(text) { return parseXml(text); } }
class XMLSerializer { serializeToString(node) { return serializeXml(node); } }

/** The check's script run through the Word shim on a job's input: its report. */
async function shimRun(input) {
  const pkg = await OpcPackage.load(new Uint8Array(await readFile(input)));
  await pkg.getBody();
  let click;
  const out = { value: '' };
  const document = { getElementById: (id) => (id === 'out' ? out : { addEventListener: (_, f) => { click = f; } }) };
  new Function('document', 'Word', 'Office', 'DOMParser', 'XMLSerializer', (await read('check82-script.js')).toString('utf8'))(
    document, { run: (fn) => Word.run(pkg, fn) }, { context: { diagnostics: {} } }, DOMParser, XMLSerializer);
  click();
  for (let i = 0; i < 800 && !out.value; i++) await new Promise((r) => setTimeout(r, 10));
  return JSON.parse(out.value);
}

/** A case's label (`T09`, `X04a`) to its paragraph's text, for the paragraphs that hold one. */
function byCase(report) {
  const out = {};
  for (const p of report.paragraphs) {
    const m = /^([A-Za-z]\d\d[A-Za-z]?) \[/.exec(p.text);
    if (m) out[m[1].toUpperCase()] = p.text;
  }
  return out;
}

/** The tokens a case's paragraph shows: what is between its brackets. */
const shown = (text) => /\[(.*)\]/.exec(text)?.[1] ?? '';

test("check 82's template is build.mjs's, and Word's results are as the manifest has them", async () => {
  assert.deepEqual(new Uint8Array(await read('82-table-vanish.docx')), check82Template());
  for (const { name, sha1 } of manifest.files) assert.equal(createHash('sha1').update(await read(name)).digest('hex'), sha1, name);
});

test("check 82: Word's six jobs silent and complete, each check answered with no error", async () => {
  for (const job of ['82a-toggle-styles', '82b-toggle-defaults', '82c-table-vanish', '82d-table-vanish-save']) {
    const r = JSON.parse(await read(`${job}.result.json`));
    assert.equal(r.opened, 'silent', job);
    assert.equal(r.complete, true, job);
    assert.deepEqual(r.dialogs, [], job);
    if (job !== '82d-table-vanish-save') {
      const c = JSON.parse(await read(`${job}.check-result.json`));
      assert.deepEqual(c.errors, {}, job);
      assert.equal(c.failed, undefined, job);
    }
  }
});

test("check 82: the text model shows each case's token exactly where Office JS's Paragraph.text does, in Word's casing", async () => {
  for (const [job, input] of Object.entries(INPUTS)) {
    const word = byCase(JSON.parse(await read(`${job}.check-result.json`)));
    const text = PlainText.of(await Texts.of(await WordprocessingMLPackage.load(await readFile(input)), TextOptions.of({ list_labels: false, struck: 'asis' })));
    const ours = {};
    for (const line of text.split('\n')) for (const cell of line.split(/\t|; /)) {
      const m = /^([A-Za-z]\d\d[A-Za-z]?) \[/.exec(cell.trim());
      if (m) ours[m[1].toUpperCase()] = cell.trim();
    }
    assert.deepEqual(Object.keys(ours).sort(), Object.keys(word).sort(), job);
    // Paragraph.text keeps the stored case under w:caps; the text model writes capitals, as Word's PDF draws them
    for (const k of Object.keys(word)) assert.equal(shown(ours[k]).toLowerCase(), shown(word[k]).toLowerCase(), `${job} ${k}`);
  }
  assert.ok((await read('82d-table-vanish-save.utf8.txt')).toString('utf8').includes('X10A [X10A_CAPS_HEADER] END'));
});

test("check 82: this package's Paragraph.text is Word's in every case, the table style's w:vanish read (CR-012 section 32.2), and Table.values but a nested table's end", async () => {
  for (const [job, input] of Object.entries(INPUTS)) {
    const report = JSON.parse(await read(`${job}.check-result.json`));
    const ours = await shimRun(input);
    assert.deepEqual(byCase(ours), byCase(report), job);
    // Table.values agrees but in a cell holding a nested table, whose end Word writes as \t\t where this package writes
    // \r\n: found on the way, not this section's (CR-012 section 32.2), pinned
    const values = (r) => JSON.stringify(r.tables.map((t) => t.values));
    const nested = (v) => v.replaceAll('X09b_INNER_NO_STYLE] END\\r\\n', 'X09b_INNER_NO_STYLE] END\\t\\t');
    if (job === '82c-table-vanish') assert.notEqual(values(ours), values(report), job);
    assert.equal(nested(values(ours)), values(report), job);
  }
});
