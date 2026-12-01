// CR-036 section 5.4 and CR-012 section 32: docx4j's ToggleWordTest (9296d18b0, CR-050 phase 6) mirrored, on the
// portfolio's Word round toggle-w1 (test/toggle-w1/, copied unedited with a SHA-1 manifest; README.txt the cases and
// Word's readings). Toggle properties at several levels of the style hierarchy (ECMA-376-1 17.7.3): each style level
// (table, paragraph, character) switches a toggle it sets on, a basedOn chain counts once, a level setting it false
// changes nothing, direct formatting sets it outright, and an "on" in w:docDefaults is never switched off by the styles.
// The PropertyResolver, the text model (which reads a cell in its table context since CR-012 section 32: before, T09 to
// T12 came out inverted) and the inspector (through the resolver since CR-036 section 5.4: before, T01, T08, T09 and T11
// came out wrong) each give Word's reading for every case.
import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { WordprocessingMLPackage, Inspect, Texts, TextOptions } from '../dist/index.mjs';

const dir = join(dirname(fileURLToPath(import.meta.url)), 'toggle-w1');
const manifest = JSON.parse(await readFile(join(dir, 'manifest.json'), 'utf8'));
const load = async (name) => WordprocessingMLPackage.load(await readFile(join(dir, name)));

/** The tokens Word hides (absent from its PDF's text), of both probes. */
const WORD_HIDDEN = ['T00_DIRECT_HIDDEN', 'T02_P_ONLY', 'T03_C_ONLY', 'T04_C_CHAIN', 'T05_P_CHAIN', 'T06_P_C_DIRECT_ON',
  'T08_P_C_FALSE', 'T10_TBL_ONLY', 'T12_TBL_P_C', 'D01_DEFAULTS_ONLY', 'D02_DEFAULTS_AND_P', 'D03_DEFAULTS_AND_C', 'D04_DEFAULTS_P_C'].sort();

/** Every token of both probes: those Word hides and those it shows. */
const ALL = ['T00_DIRECT_HIDDEN', 'T01_P_AND_C', 'T02_P_ONLY', 'T03_C_ONLY', 'T04_C_CHAIN', 'T05_P_CHAIN', 'T06_P_C_DIRECT_ON',
  'T07_P_DIRECT_OFF', 'T08_P_C_FALSE', 'T09_TBL_AND_P', 'T10_TBL_ONLY', 'T11_TBL_AND_C', 'T12_TBL_P_C', 'D01_DEFAULTS_ONLY',
  'D02_DEFAULTS_AND_P', 'D03_DEFAULTS_AND_C', 'D04_DEFAULTS_P_C', 'D05_DEFAULTS_DIRECT_OFF'].sort();

const PROBES = ['tg1-styles.docx', 'tg2-defaults.docx'];

test("toggle-w1's probes and README are as the manifest has them", async () => {
  for (const { name, sha1 } of manifest.files) {
    assert.equal(createHash('sha1').update(await readFile(join(dir, name))).digest('hex'), sha1, name);
  }
});

/** A shown token is joined with its label in one run (the same formatting); a hidden one is a run of its own. */
function collect(b, hidden, seen) {
  for (const r of b.runs) {
    const t = r.text ?? '';
    for (const token of ALL) {
      if (!t.includes(token)) continue;
      seen.add(token);
      if (r.hidden) hidden.add(token);
    }
  }
  for (const row of b.rows) for (const c of row.cells) for (const x of c.blocks) collect(x, hidden, seen);
}

test('the text model: every token, read with hidden text kept, marked hidden as Word hides it (docx4j ToggleWordTest)', async () => {
  const hidden = new Set(), seen = new Set();
  for (const name of PROBES) {
    for (const b of (await Texts.of(await load(name), TextOptions.of({ hidden: true }))).blocks) collect(b, hidden, seen);
  }
  assert.deepEqual([...seen].filter((t) => ALL.includes(t)).sort(), ALL);
  assert.deepEqual([...hidden].sort(), WORD_HIDDEN);
});

test("the inspector: its text.hidden findings are Word's hidden tokens (docx4j ToggleWordTest)", async () => {
  const hidden = new Set();
  for (const name of PROBES) {
    for (const f of (await Inspect.of(await load(name))).findings) if (f.kind === 'text.hidden' && f.excerpt) hidden.add(f.excerpt.trim());
  }
  assert.deepEqual([...hidden].sort(), WORD_HIDDEN);
});

test("the resolver: w:strike and w:b toggle across the paragraph and character styles, w:dstrike doesn't (docx4j ToggleWordTest)", async () => {
  const pkg = await load('tg1-styles.docx');
  const resolver = await pkg.getPropertyResolver();
  const on = (b) => (b !== undefined && b !== null && b.val !== false ? 'on' : 'off');
  const got = {};
  for (const item of (await pkg.getMainDocumentPart().getContents()).body.content) {
    const p = item.value ?? item;
    if (p.TYPE_NAME !== 'org_docx4j_wml.P') continue;
    for (const c of p.content ?? []) {
      const run = c.value ?? c;
      if (run.TYPE_NAME !== 'org_docx4j_wml.R') continue;
      const t = (run.content ?? []).map((x) => (x.name?.localPart === 't' ? (x.value.value ?? '') : '')).join('').trim();
      if (!/^[SB]0\d_/.test(t)) continue;
      const e = resolver.getEffectiveRPr(run.rPr, p.pPr);
      got[t] = `${on(e.strike)} ${on(e.dstrike)} ${on(e.b)}`;
    }
  }
  assert.deepEqual(got, {
    B01_BOLD_P_AND_C: 'off off off', // not bold
    B02_BOLD_P_ONLY: 'off off on',
    S01_STRIKE_P_AND_C: 'off off off', // not struck
    S02_STRIKE_P_ONLY: 'on off off',
    S03_DSTRIKE_P_AND_C: 'off on off', // double-struck: no toggle
    S04_DSTRIKE_P_ONLY: 'off on off',
  });
});
