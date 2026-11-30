// CR-036 phase 2: `value.out_of_range` (docx4j CR-066 D6, its section 10; docx4j's InspectRangesTest): one finding per
// attribute occurrence, in every WordprocessingML part, with Word's reading; an inspection that reports none of its own
// marshal's ranges (CR-066 D14). The inspector reads docx4j's word-integer-storage.tsv (src/model/text/
// wordIntegerStorage.generated.mts), the oracle's table; the load's warnings (CR-017) read the objects package's
// WORD_INTEGER_STORAGE. On every probe of docx4j CR-065's and CR-066's rounds (test/integer-attributes/) the two say the same
// values are out of range, part by part, but for one stated difference (a -1 Word's own save writes for 65535), so the two
// tables can't drift unseen.
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync, statSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { WordprocessingMLPackage, Inspect, InspectFinding } from '../dist/index.mjs';
import { InspectRanges } from '../dist/model/text/InspectRanges.mjs';
import { WORD_INTEGER_STORAGE_ROWS } from '../dist/model/text/wordIntegerStorage.generated.mjs';
import { parseXml } from '../dist/xml/dom.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const encode = (s) => new TextEncoder().encode(s);

const BODY = '<w:p><w:pPr><w:spacing w:before="65537"/><w:ind w:left="66256"/></w:pPr><w:r><w:t>wrapped</w:t></w:r></w:p>'
  + '<w:p><w:pPr><w:spacing w:before="65535"/><w:ind w:left="32767"/></w:pPr><w:r><w:t>at the edge</w:t></w:r></w:p>'
  + '<w:tbl><w:tblPr><w:tblW w:w="65536" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="70000"/></w:tblGrid>'
  + '<w:tr><w:trPr><w:trHeight w:val="65537" w:hRule="exact"/></w:trPr>'
  + '<w:tc><w:tcPr><w:tcW w:w="70000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc>'
  + '<w:tc><w:tcPr><w:tcW w:w="99999" w:type="auto"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>'
  + '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="32768"/></w:tabs><w:spacing w:line="65535" w:lineRule="exact"/>'
  + '<w:ind w:firstLine="65535"/></w:pPr><w:r><w:rPr><w:w w:val="65636"/></w:rPr><w:t>scaled</w:t></w:r></w:p>'
  + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"'
  + ' w:header="708" w:footer="708" w:gutter="0"/><w:pgNumType w:start="4294967295"/><w:cols w:space="708"/></w:sectPr>';
const EXPECTED = [
  '/w:document[1]/w:body[1]/w:p[1]/w:pPr[1]/w:spacing[1]|attribute=w:spacing/@w:before; value=65537; storage=uint16; range=0..65535; word_reads=1',
  '/w:document[1]/w:body[1]/w:p[1]/w:pPr[1]/w:ind[1]|attribute=w:ind/@w:left; value=66256; storage=int16; range=-32768..32767; word_reads=720',
  '/w:document[1]/w:body[1]/w:tbl[1]/w:tblPr[1]/w:tblW[1]|attribute=w:tblW/@w:w; type=pct; value=65536; storage=int16; range=-32768..32767; word_reads=0',
  '/w:document[1]/w:body[1]/w:tbl[1]/w:tblGrid[1]/w:gridCol[1]|attribute=w:gridCol/@w:w; value=70000; storage=16 bits; range=-32768..65535; word_reads=changed',
  '/w:document[1]/w:body[1]/w:tbl[1]/w:tr[1]/w:trPr[1]/w:trHeight[1]|attribute=w:trHeight/@w:val; hRule=exact; value=65537; storage=int16; range=1..32768; word_reads=exact 1',
  '/w:document[1]/w:body[1]/w:tbl[1]/w:tr[1]/w:tc[1]/w:tcPr[1]/w:tcW[1]|attribute=w:tcW/@w:w; type=dxa; value=70000; storage=int16; range=-32768..32767; word_reads=4464',
  '/w:document[1]/w:body[1]/w:p[3]/w:pPr[1]/w:tabs[1]/w:tab[1]|attribute=w:tab/@w:pos; value=32768; storage=int16; range=-31680..31680; word_reads=-31680',
  '/w:document[1]/w:body[1]/w:p[3]/w:pPr[1]/w:spacing[1]|attribute=w:spacing/@w:line; lineRule=exact; value=65535; storage=int16; range=1..32768; word_reads=atLeast 1',
  '/w:document[1]/w:body[1]/w:p[3]/w:pPr[1]/w:ind[1]|attribute=w:ind/@w:firstLine; value=65535; storage=int16; range=0..32767; word_reads=hanging 1',
  '/w:document[1]/w:body[1]/w:p[3]/w:r[1]/w:rPr[1]/w:w[1]|attribute=w:w/@w:val; value=65636; storage=uint16; range=0..65535; word_reads=100',
  '/w:document[1]/w:body[1]/w:sectPr[1]/w:pgNumType[1]|attribute=w:pgNumType/@w:start; value=4294967295; storage=int32; range=-2147483648..2147483647; word_reads=-1',
];

async function document(body) {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.getMainDocumentPart().setBytes(encode(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`));
  return pkg;
}

const ranges = (i) => i.findings.filter((f) => f.kind === InspectFinding.VALUE_OUT_OF_RANGE)
  .map((f) => `${f.location.part}|${f.location.path}|${f.summary}`);
const inMain = (expected) => expected.map((e) => `/word/document.xml|${e}`);

test('CR-036 phase 2: one value.out_of_range finding per attribute, with Word\'s reading (docx4j InspectRangesTest)', async () => {
  const i = await Inspect.of(await document(BODY));
  assert.deepEqual(ranges(i), inMain(EXPECTED));
  for (const f of i.findings.filter((x) => x.kind === InspectFinding.VALUE_OUT_OF_RANGE)) {
    assert.equal(f.visible, '-');
    assert.equal(f.reveal.form, 'unextractable');
    assert.equal(f.excerpt, '');
    assert.equal(f.group(undefined, 'plain'), 'info');
    assert.equal(f.group(undefined, 'blocks'), 'info');
  }
  assert.equal(i.status, 'COMPLETE');
});

test('CR-036 phase 2: a run\'s property in the run after one with the same finding is the same finding (docx4j InspectRangesTest)', async () => {
  const pkg = await document('<w:p><w:r><w:rPr><w:w w:val="65636"/></w:rPr><w:t>split </w:t></w:r><w:bookmarkStart w:id="1" w:name="b"/>'
    + '<w:r><w:rPr><w:w w:val="65636"/></w:rPr><w:t>in two</w:t></w:r>'
    + '<w:r><w:t>plain</w:t></w:r><w:r><w:rPr><w:w w:val="65636"/></w:rPr><w:t>again</w:t></w:r>'
    + '<w:r><w:rPr><w:w w:val="65637"/></w:rPr><w:t>another value</w:t></w:r></w:p>'
    + '<w:p><w:pPr><w:rPr><w:w w:val="65636"/></w:rPr></w:pPr><w:r><w:rPr><w:w w:val="65636"/></w:rPr><w:t>mark and run</w:t></w:r></w:p>');
  assert.deepEqual(ranges(await Inspect.of(pkg)).map((f) => f.split('|')[1]), [
    '/w:document[1]/w:body[1]/w:p[1]/w:r[1]/w:rPr[1]/w:w[1]', // the second run merges into it (a bookmark between is no run)
    '/w:document[1]/w:body[1]/w:p[1]/w:r[4]/w:rPr[1]/w:w[1]', // a run without the property between: a finding again
    '/w:document[1]/w:body[1]/w:p[1]/w:r[5]/w:rPr[1]/w:w[1]', // another value: its own finding
    '/w:document[1]/w:body[1]/w:p[2]/w:pPr[1]/w:rPr[1]/w:w[1]', // a paragraph mark's never merges
    '/w:document[1]/w:body[1]/w:p[2]/w:r[1]/w:rPr[1]/w:w[1]',
  ]);
});

test('CR-036 phase 2: an inspection reports none of its own marshal\'s ranges, and logs nothing (docx4j InspectRangesTest, CR-066 D14)', async () => {
  const pkg = await document(BODY);
  const main = pkg.getMainDocumentPart();
  await main.getContents();
  const before = main.warnings.length;
  const logged = [];
  const saved = { warn: console.warn, error: console.error, log: console.log };
  console.warn = console.error = console.log = (...args) => logged.push(args.join(' '));
  try {
    await Inspect.of(pkg);
  } finally {
    Object.assign(console, saved);
  }
  assert.deepEqual(logged, []);
  assert.equal(main.warnings.length, before, 'no warning added to the part');
  assert.equal(pkg.lastSave, undefined, 'no save reported');
});

test('CR-036 phase 2: the values are held as written through a save and a reload (docx4j InspectRangesTest)', async () => {
  const pkg = await document(BODY);
  pkg.checkLossOnSave = true;
  const again = await WordprocessingMLPackage.load(await pkg.save());
  assert.deepEqual(ranges(await Inspect.of(again)), inMain(EXPECTED));
});

test('CR-036 phase 2: the styles and settings parts are checked after the main document (docx4j InspectRangesTest)', async () => {
  const pkg = await document('<w:p><w:pPr><w:ind w:left="66256"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>');
  const main = pkg.getMainDocumentPart();
  const styles = main.styleDefinitionsPart;
  const xml = new TextDecoder().decode(await styles.getBytes());
  const count = [...parseXml(xml).documentElement.childNodes].filter((n) => n.nodeType === 1 && n.localName === 'style').length + 1;
  styles.setBytes(encode(xml.replace('</w:styles>', '<w:style w:type="paragraph" w:styleId="Wide"><w:pPr><w:ind w:left="7205001"/></w:pPr></w:style></w:styles>')));
  main.documentSettingsPart.setBytes(encode(`<w:settings xmlns:w="${W}"><w:hyphenationZone w:val="65537"/></w:settings>`));
  const found = ranges(await Inspect.of(pkg));
  assert.equal(found.length, 3);
  assert.ok(found[0].startsWith('/word/document.xml|/w:document[1]/w:body[1]/w:p[1]/w:pPr[1]/w:ind[1]|attribute=w:ind/@w:left; value=66256;'), found[0]);
  assert.ok(found[1].startsWith('/word/settings.xml|/w:settings[1]/w:hyphenationZone[1]|attribute=w:hyphenationZone/@w:val; value=65537; storage=uint16; range=0..65535; word_reads=1'), found[1]);
  assert.equal(found[2], `/word/styles.xml|/w:styles[1]/w:style[${count}]/w:pPr[1]/w:ind[1]|attribute=w:ind/@w:left; value=7205001; storage=int16; range=-32768..32767; word_reads=-3959`);
});

test('CR-036 phase 2: Word\'s lexical reading and the readings past a double\'s precision', () => {
  const rule = (element, attribute) => InspectRanges.rules().get(`${element}/${attribute}`)[0];
  const read = (text) => {
    const v = InspectRanges.parse(text);
    return v === undefined ? undefined : `${v.negative ? '-' : ''}${v.digits}`;
  };
  assert.equal(read(' +0012.9 '), '12');
  assert.equal(read('-'), '0');
  assert.equal(read('.'), '0');
  assert.equal(read('1e3'), undefined);
  assert.equal(read(' 12'), undefined, 'Java\'s \\s is ASCII white space');
  // 2^64 + 1: past every bound, its residues exact
  const big = InspectRanges.parse('18446744073709551617');
  assert.equal(InspectRanges.reading(rule('ind', 'left'), big), '1');
  assert.equal(InspectRanges.reading(rule('pgNumType', 'start'), big), '1');
  assert.equal(InspectRanges.reading(rule('ind', 'hanging'), big), 'hanging 1');
  assert.equal(InspectRanges.reading(rule('ind', 'firstLine'), InspectRanges.parse('-18446744073709551617')), 'hanging 1');
});

test('CR-036 phase 2: the table is docx4j 17.3.7\'s, 118 rows, every storage known', () => {
  assert.equal(WORD_INTEGER_STORAGE_ROWS.length, 118);
  const source = readFileSync(join(here, '..', 'src', 'model', 'text', 'wordIntegerStorage.generated.mts'), 'utf8');
  assert.match(source, /docx4j-17\.3\.7 \(6bd641973e32f37362caa928fa90d4369d69de3b\)/);
  for (const [element, attribute, , storage, range] of WORD_INTEGER_STORAGE_ROWS) {
    if (storage === 'ignored') continue;
    const rule = InspectRanges.rules().get(`${element}/${attribute}`).find((r) => r.storage === storage && r.range === range);
    assert.doesNotThrow(() => InspectRanges.reading(rule, InspectRanges.parse('7205001')), `${element}/${attribute}`);
  }
});

/** Every `.docx` under a directory, Word's saves left out. */
function probes(dir) {
  const out = [];
  for (const n of readdirSync(dir).sort()) {
    const p = join(dir, n);
    if (statSync(p).isDirectory()) out.push(...probes(p));
    else if (n.endsWith('.docx') && !n.includes('-word365')) out.push(p);
  }
  return out;
}

/**
 * The inspector's table and the objects package's agree: on every probe of docx4j CR-065's and CR-066's rounds, each part's
 * `value.out_of_range` findings name the attribute values the load's `value.out_of_range` warnings (CR-017, the objects
 * package's WORD_INTEGER_STORAGE) name, and Word's reading where it is a plain number.
 */
test('CR-036 phase 2: the inspector\'s table and the objects package\'s agree on every probe of docx4j CR-065\'s and CR-066\'s rounds', async () => {
  let compared = 0, numbers = 0;
  const differences = [];
  for (const file of probes(join(here, 'integer-attributes'))) {
    const pkg = await WordprocessingMLPackage.load(new Uint8Array(readFileSync(file)));
    await pkg.unmarshalAll();
    const warned = new Map();
    for (const part of pkg.parts) {
      for (const w of part.warnings ?? []) {
        if (w.code !== 'value.out_of_range') continue;
        const key = `${part.partName.name} ${w.element}/@${w.attribute}=${w.value}`;
        warned.set(key, w);
      }
    }
    const found = new Map();
    for (const f of (await Inspect.of(pkg)).findings) {
      if (f.kind !== InspectFinding.VALUE_OUT_OF_RANGE) continue;
      const m = /^attribute=(w:[^/]+)\/@(w:[^;]+);.*? value=([^;]+);.* word_reads=(.*)$/.exec(f.summary);
      found.set(`${f.location.part} ${m[1]}/@${m[2]}=${m[3]}`, m[4]);
    }
    for (const key of found.keys()) if (!warned.has(key)) differences.push(`inspector only: ${key} (word_reads=${found.get(key)})`);
    for (const key of warned.keys()) if (!found.has(key)) differences.push(`load only: ${key}`);
    for (const [key, reads] of found) {
      if (!warned.has(key)) continue;
      compared++;
      const w = warned.get(key);
      if (/^-?\d+$/.test(reads) && w.readAs === undefined && w.rule === undefined) {
        assert.equal(Number(reads), w.wordReads, `${file}: ${key}`);
        numbers++;
      }
    }
  }
  // the one difference: -1 in the seven attributes whose 65535 Word's own save writes as -1 (the objects table's
  // `maxWrittenAs`). The load reads it as Word's spelling of 65535 and keeps it (CR-017); docx4j's table, and so its
  // inspector and this one (D1), reports it, Word reading 65535: correct, Jason ruled on 2026-12-01 (CR-036 section 5.3)
  assert.deepEqual([...new Set(differences)].sort(), [
    'inspector only: /word/document.xml w:pgMar/@w:footer=-1 (word_reads=65535)',
    'inspector only: /word/document.xml w:pgMar/@w:gutter=-1 (word_reads=65535)',
    'inspector only: /word/document.xml w:pgMar/@w:header=-1 (word_reads=65535)',
    'inspector only: /word/document.xml w:pgMar/@w:left=-1 (word_reads=65535)',
    'inspector only: /word/document.xml w:pgMar/@w:right=-1 (word_reads=65535)',
    'inspector only: /word/document.xml w:spacing/@w:after=-1 (word_reads=65535)',
    'inspector only: /word/document.xml w:spacing/@w:before=-1 (word_reads=65535)',
  ]);
  assert.ok(compared > 400, `values compared: ${compared}`);
  assert.ok(numbers > 300, `readings compared: ${numbers}`);
});
