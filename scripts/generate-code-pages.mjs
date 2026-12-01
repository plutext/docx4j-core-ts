#!/usr/bin/env node
// Writes the code pages a metafile's 8-bit text records are read in (CR-036 section 2.6.3, D11), from what JDK 21's
// charsets give through Apache POI's call in docx4j:
//
//   node scripts/generate-code-pages.mjs [--check] [--seed=<n>]
//
// It runs scripts/CodePages.java (`java` on the PATH, JDK 21, the release docx4j's tests run) over every byte and every
// pair of bytes of each page docx4j's InspectImages.CHARSETS names, models each page as a state machine over a byte and
// the byte after it, holds the model to Java on every pair, on every lead byte's re-read trail with a byte after it, and
// on random whole strings, and only then writes
//   src/model/text/codePages.singleByte.generated.mts, the eleven single-byte pages, and
//   src/model/text/codePages.<charset>.generated.mts, each double-byte page, which codePages.mts imports when first needed.
// With --check nothing is written: the files are regenerated in memory and compared with the committed ones, and
// codePages.mts's decodeCodePage as built in dist/ (npm run build first) is held to Java on every byte and pair of every
// page, on every UTF-16 code unit and the shapes around a surrogate, and on random whole strings of each charset.
// --seed picks the random strings (1 by default). Needs a JDK, so it is run by hand, as npm run generate:fonts is; CI runs
// the tests over the committed tables.
import { spawnSync } from 'node:child_process';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const root = dirname(dirname(fileURLToPath(import.meta.url)));
const args = process.argv.slice(2);
const check = args.includes('--check');
const seedArg = args.find((a) => a.startsWith('--seed='));
const seed = seedArg === undefined ? 1 : Number(seedArg.slice('--seed='.length));
if (args.some((a) => a !== '--check' && !a.startsWith('--seed=')) || !Number.isInteger(seed)) {
  console.error('usage: node scripts/generate-code-pages.mjs [--check] [--seed=<n>]');
  process.exit(2);
}
const command = 'node scripts/generate-code-pages.mjs';

/** docx4j's InspectImages.CHARSETS (9296d18b0), each with the OpenJDK source its JDK charset is built from. */
const SINGLE_BYTE = [
  ['windows-1250', 'MS1250.map'], ['windows-1251', 'MS1251.map'], ['windows-1252', 'MS1252.map'],
  ['windows-1253', 'MS1253.map'], ['windows-1254', 'MS1254.map'], ['windows-1255', 'MS1255.map'],
  ['windows-1256', 'MS1256.map'], ['windows-1257', 'MS1257.map'], ['windows-1258', 'MS1258.map'],
  ['x-windows-874', 'MS874.map'], ['x-MacRoman', 'MacRoman.map'],
];
const DOUBLE_BYTE = [
  ['windows-31j', 'MS932.map', 'Microsoft code page 932 as the Japanese Win32 platforms map it to Unicode'],
  ['x-windows-949', 'MS949.map', "Microsoft's CP949 table as unicode.org published it, with the EUDC rows added"],
  ['x-Johab', 'Johab.map', "unicode.org's Johab table (EASTASIA/KSC/JOHAB.TXT), with KS X 1001:1998's two code points added"],
  ['GBK', 'GBK.map', 'GBK, with 0xA140 to 0xA7A0 following GB18030 and MS936 and the euro sign at 0xA2E3'],
  ['x-windows-950', 'MS950.map', "Microsoft's CP950 table as unicode.org published it, with the EUDC rows added"],
];
const MAPPINGS = 'OpenJDK 21\'s make/data/charsetmapping/';

// --- Java ------------------------------------------------------------------------------------------------------------

const javaVersion = (() => {
  const r = spawnSync('java', ['-version'], { encoding: 'utf8' });
  if (r.status !== 0) throw new Error(`java -version failed: ${r.stderr}`);
  return r.stderr.trim().split('\n').map((l) => l.trim());
})();
if (!/^openjdk version "21\./.test(javaVersion[0])) {
  console.error(`JDK 21 is the release docx4j's tests run; java -version says ${javaVersion[0]}`);
  process.exit(2);
}

const hex2 = (b) => (b < 16 ? '0' : '') + b.toString(16).toUpperCase();
const bytesHex = (bytes) => Array.from(bytes, hex2).join('');

/** Java's answers, new String(bytes, charset) as code units, for every request in one run of CodePages.java. */
function java(requests) {
  const input = requests.map(([name, bytes]) => `${name}\t${typeof bytes === 'string' ? bytes : bytesHex(bytes)}\n`).join('');
  const r = spawnSync('java', [join(root, 'scripts', 'CodePages.java')], { input, encoding: 'latin1', maxBuffer: 1 << 30 });
  if (r.status !== 0) throw new Error(`CodePages.java failed: ${r.stderr}`);
  const lines = r.stdout.split('\n');
  lines.pop();
  if (lines.length !== requests.length) throw new Error(`CodePages.java answered ${lines.length} of ${requests.length}`);
  return lines.map((line, i) => (requests[i][0] === '!info' ? line : unitsOf(line)));
}

function unitsOf(hex) {
  const units = new Array(hex.length / 4);
  for (let i = 0; i < units.length; i++) units[i] = Number.parseInt(hex.slice(4 * i, 4 * i + 4), 16);
  return units;
}

const same = (a, b) => a.length === b.length && a.every((u, i) => u === b[i]);
const show = (units) => units.map((u) => `U+${u.toString(16).toUpperCase().padStart(4, '0')}`).join(' ') || '(nothing)';

// --- the random strings ----------------------------------------------------------------------------------------------

/** mulberry32: the same strings for the same seed. */
function random(s) {
  let a = s >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const STRINGS_PER_PAGE = 4000;

/** Whole strings for a page, weighted to its lead bytes and the trail bytes after them. */
function randomStrings(name, leads, next) {
  const out = [];
  for (let k = 0; k < STRINGS_PER_PAGE; k++) {
    const length = Math.floor(next() * 48);
    const bytes = new Uint8Array(length);
    for (let i = 0; i < length; i++) {
      const r = next();
      if (r < 0.35 && leads.length > 0) bytes[i] = leads[Math.floor(next() * leads.length)];
      else if (r < 0.7) bytes[i] = 0x40 + Math.floor(next() * 0xbf);
      else if (r < 0.8) bytes[i] = 0x20 + Math.floor(next() * 0x5f);
      else bytes[i] = Math.floor(next() * 256);
    }
    out.push([name, bytes]);
  }
  return out;
}

/** UTF-16LE's strings: code units weighted to surrogates, the byte order marks and NUL, an odd byte at the end of some. */
function randomUtf16(next) {
  const units = [0xd800, 0xdbff, 0xdc00, 0xdfff, 0xdabc, 0xdd01, 0xfeff, 0xfffe, 0xffff, 0x0000, 0x0041, 0x4e00];
  const out = [];
  for (let k = 0; k < STRINGS_PER_PAGE; k++) {
    const length = Math.floor(next() * 24);
    const bytes = [];
    for (let i = 0; i < length; i++) {
      const u = next() < 0.7 ? units[Math.floor(next() * units.length)] : Math.floor(next() * 65536);
      bytes.push(u & 0xff, u >> 8);
    }
    if (next() < 0.3) bytes.push(Math.floor(next() * 256));
    out.push(['UTF-16LE', Uint8Array.from(bytes)]);
  }
  return out;
}

// --- the model -------------------------------------------------------------------------------------------------------

/** A trail byte's cell: U+FFFD, and the trail byte read again. */
const REREAD = -1;

/**
 * A page as a state machine: a byte that is not a lead gives its character alone; a lead byte at the end gives its
 * `single`; a lead byte with a byte after it gives its pair's cell, a character for both bytes, or `REREAD`.
 */
function modelOf(name, singles, pairs) {
  const fail = (why) => {
    throw new Error(`${name} doesn't fit a model over a byte and the byte after it: ${why}`);
  };
  const single = singles.map((u, b) => {
    if (u.length !== 1) fail(`the byte 0x${hex2(b)} alone gives ${show(u)}`);
    return u[0];
  });
  const leads = [];
  for (let b = 0; b < 256; b++) {
    for (let t = 0; t < 256; t++) {
      if (!same(pairs[b * 256 + t], [single[b], single[t]])) {
        leads.push(b);
        break;
      }
    }
  }
  const cells = new Int32Array(leads.length * 256);
  leads.forEach((b, li) => {
    for (let t = 0; t < 256; t++) {
      const a = pairs[b * 256 + t];
      if (a.length === 1) cells[li * 256 + t] = a[0];
      else if (a.length === 2 && a[0] === 0xfffd && a[1] === single[t]) cells[li * 256 + t] = REREAD;
      else fail(`0x${hex2(b)} 0x${hex2(t)} gives ${show(a)}, and 0x${hex2(t)} alone ${show([single[t]])}`);
    }
  });
  return { name, single, leads, cells };
}

/** The model's decoding, to hold it to Java before anything is written. */
function decodeByModel(model, bytes) {
  const leadIndex = new Int16Array(256).fill(-1);
  model.leads.forEach((b, i) => { leadIndex[b] = i; });
  const out = [];
  for (let i = 0; i < bytes.length;) {
    const b = bytes[i];
    const li = leadIndex[b];
    if (li < 0 || i + 1 === bytes.length) {
      out.push(model.single[b]);
      i++;
      continue;
    }
    const cell = model.cells[li * 256 + bytes[i + 1]];
    if (cell === REREAD) {
      out.push(0xfffd);
      i++;
    } else {
      out.push(cell);
      i += 2;
    }
  }
  return out;
}

/** The model's shapes: what each lead byte and trail byte give, and the shapes of the two-byte strings in a range. */
function shapesOf(model, pairs, lo, hi, tlo, thi) {
  const shapes = { character: 0, fffdBoth: 0, reread: 0, rereadCharacter: 0, rereadFffd: 0 };
  for (let li = 0; li < model.leads.length; li++) {
    for (let t = 0; t < 256; t++) {
      const cell = model.cells[li * 256 + t];
      if (cell === REREAD) {
        shapes.reread++;
        if (model.single[t] === 0xfffd) shapes.rereadFffd++;
        else shapes.rereadCharacter++;
      } else if (cell === 0xfffd) shapes.fffdBoth++;
      else shapes.character++;
    }
  }
  // the 2026-12-01 measurement's shapes, over the two-byte strings lo..hi then tlo..thi
  const strings = { fffdThenTrail: 0, oneFffd: 0, twoFffd: 0, characterThenFffd: 0, character: 0, other: 0 };
  for (let b = lo; b <= hi; b++) {
    for (let t = tlo; t <= thi; t++) {
      const a = pairs[b * 256 + t];
      if (a.length === 1) strings[a[0] === 0xfffd ? 'oneFffd' : 'character']++;
      else if (a.length === 2 && a[0] === 0xfffd && a[1] === 0xfffd) strings.twoFffd++;
      else if (a.length === 2 && a[0] === 0xfffd) strings.fffdThenTrail++;
      else if (a.length === 2 && a[1] === 0xfffd) strings.characterThenFffd++;
      else strings.other++;
    }
  }
  return { shapes, strings };
}

// --- the encoding ----------------------------------------------------------------------------------------------------

/** The digits of the cell streams, six bits each: five of the value, low first, and whether another digit follows. */
const ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_';
/** The shortest run of consecutive code units written as a run rather than one by one. */
const MIN_RUN = 3;

function varint(v) {
  let s = '';
  do {
    let d = v % 32;
    v = Math.floor(v / 32);
    if (v > 0) d += 32;
    s += ALPHABET[d];
  } while (v > 0);
  return s;
}
const zigzag = (d) => (d >= 0 ? 2 * d : -2 * d - 1);
const mapped = (c) => c !== REREAD && c !== 0xfffd;

/**
 * Cells as codePages.mts's decodeCells reads them: a run of operations, each a varint `(count - 1) * 4 + kind`, kind 0
 * `count` cells REREAD, 1 `count` cells U+FFFD, 2 `count` consecutive code units from the last code unit written plus a
 * zigzag varint, 3 `count` code units, each the last plus a zigzag varint. The last code unit starts at 0.
 */
function encodeCells(cells) {
  let out = '';
  let prev = 0;
  const n = cells.length;
  const runEnd = (k) => {
    let j = k + 1;
    while (j < n && mapped(cells[j]) && cells[j] === cells[j - 1] + 1) j++;
    return j;
  };
  for (let i = 0; i < n;) {
    const c = cells[i];
    if (!mapped(c)) {
      let j = i + 1;
      while (j < n && cells[j] === c) j++;
      out += varint((j - i - 1) * 4 + (c === REREAD ? 0 : 1));
      i = j;
      continue;
    }
    const j = runEnd(i);
    if (j - i >= MIN_RUN) {
      out += varint((j - i - 1) * 4 + 2) + varint(zigzag(c - prev));
      prev = cells[j - 1];
      i = j;
      continue;
    }
    let k = i;
    while (k < n && mapped(cells[k]) && runEnd(k) - k < MIN_RUN) k++;
    out += varint((k - i - 1) * 4 + 3);
    for (let m = i; m < k; m++) {
      out += varint(zigzag(cells[m] - prev));
      prev = cells[m];
    }
    i = k;
  }
  return out;
}

/** The encoding read back, to hold the encoder to the cells before anything is written. */
function decodeCells(s, count) {
  const cells = new Int32Array(count);
  let p = 0;
  let prev = 0;
  const next = () => {
    let v = 0;
    let scale = 1;
    let d;
    do {
      d = ALPHABET.indexOf(s[p++]);
      v += (d % 32) * scale;
      scale *= 32;
    } while (d >= 32);
    return v;
  };
  const unzig = (v) => (v % 2 === 1 ? -(v + 1) / 2 : v / 2);
  let i = 0;
  while (i < count) {
    const op = next();
    const kind = op % 4;
    const len = Math.floor(op / 4) + 1;
    if (kind === 0 || kind === 1) {
      cells.fill(kind === 0 ? REREAD : 0xfffd, i, i + len);
      i += len;
    } else if (kind === 2) {
      let v = prev + unzig(next());
      for (let k = 0; k < len; k++) cells[i++] = v++;
      prev = v - 1;
    } else {
      for (let k = 0; k < len; k++) {
        prev += unzig(next());
        cells[i++] = prev;
      }
    }
  }
  if (i !== count || p !== s.length) throw new Error('the cell stream does not read back');
  return cells;
}

/** A long string literal in lines of `width` characters. */
function literal(s, width = 112) {
  const lines = [];
  for (let i = 0; i < s.length; i += width) lines.push(`  '${s.slice(i, i + width)}'`);
  return lines.length === 0 ? "  ''" : lines.join(' +\n');
}

const hexByte = (b) => `0x${hex2(b)}`;
const u4 = (u) => `\\u${u.toString(16).toUpperCase().padStart(4, '0')}`;

function rangesOf(bytes) {
  const ranges = [];
  for (const b of bytes) {
    const last = ranges[ranges.length - 1];
    if (last && last[1] === b - 1) last[1] = b;
    else ranges.push([b, b]);
  }
  return ranges;
}

/** A paragraph as `//` comment lines of at most 120 characters. */
function comment(text, indent = '') {
  const lines = [];
  let line = `${indent}//`;
  for (const word of text.split(/\s+/).filter((w) => w !== '')) {
    if (line.length + 1 + word.length > 120 && line !== `${indent}//`) {
      lines.push(line);
      line = `${indent}//`;
    }
    line += ` ${word}`;
  }
  lines.push(line);
  return lines.join('\n');
}

function generatedBy(info) {
  return `// Generated by scripts/generate-code-pages.mjs (${command}), which ran scripts/CodePages.java on
${javaVersion.map((l) => `//   ${l}`).join('\n')}
// (java.runtime.version ${info[3]}, ${info[4]}).`;
}

// --- the run ---------------------------------------------------------------------------------------------------------

const ALL = [...SINGLE_BYTE.map(([n]) => n), ...DOUBLE_BYTE.map(([n]) => n)];
const requests = [];
const at = new Map();
for (const name of ALL) {
  at.set(name, requests.length);
  requests.push(['!info', name]);
  for (let b = 0; b < 256; b++) requests.push([name, Uint8Array.of(b)]);
  for (let b = 0; b < 256; b++) for (let t = 0; t < 256; t++) requests.push([name, Uint8Array.of(b, t)]);
}
console.log(`asking Java for ${requests.length} strings`);
const answers = java(requests);

const infos = new Map();
const models = new Map();
const pairsOf = new Map();
for (const name of ALL) {
  const base = at.get(name);
  infos.set(name, answers[base].split('\t'));
  const singles = answers.slice(base + 1, base + 257);
  const pairs = answers.slice(base + 257, base + 257 + 65536);
  pairsOf.set(name, pairs);
  models.set(name, modelOf(name, singles, pairs));
}

// every lead byte's re-read trail that is a lead itself, with each byte after it, and random whole strings
const rng = random(seed);
const more = [];
for (const name of ALL) {
  const model = models.get(name);
  const leadSet = new Set(model.leads);
  model.leads.forEach((b, li) => {
    for (let t = 0; t < 256; t++) {
      if (model.cells[li * 256 + t] !== REREAD || !leadSet.has(t)) continue;
      for (const u of [0x00, 0x31, 0x40, 0x41, 0x5c, 0x7f, 0x80, 0x81, 0xa1, 0xfe, 0xff]) more.push([name, Uint8Array.of(b, t, u)]);
    }
  });
  more.push(...randomStrings(name, model.leads, rng));
}
console.log(`asking Java for ${more.length} more`);
const moreAnswers = java(more);

const summary = [];
for (const name of ALL) {
  const model = models.get(name);
  const pairs = pairsOf.get(name);
  for (let b = 0; b < 256; b++) {
    for (let t = 0; t < 256; t++) {
      const got = decodeByModel(model, [b, t]);
      if (!same(got, pairs[b * 256 + t])) throw new Error(`${name}: the model gives ${show(got)} for 0x${hex2(b)} 0x${hex2(t)}, Java ${show(pairs[b * 256 + t])}`);
    }
  }
}
let wholeStrings = 0;
more.forEach(([name, bytes], i) => {
  const got = decodeByModel(models.get(name), bytes);
  if (!same(got, moreAnswers[i])) throw new Error(`${name}: the model gives ${show(got)} for ${bytesHex(bytes)}, Java ${show(moreAnswers[i])}`);
  wholeStrings++;
});
const heldTo = new Map(ALL.map((n) => [n, 0]));
for (const [name] of more) heldTo.set(name, heldTo.get(name) + 1);

// --- the files -------------------------------------------------------------------------------------------------------

const files = new Map();

{
  const rows = [];
  for (const [name, map] of SINGLE_BYTE) {
    const model = models.get(name);
    if (model.leads.length !== 0) throw new Error(`${name} has lead bytes: ${model.leads.map(hexByte).join(', ')}`);
    for (let b = 0; b < 0x80; b++) if (model.single[b] !== b) throw new Error(`${name}: 0x${hex2(b)} is ${show([model.single[b]])}, not ASCII`);
    const undefinedBytes = [];
    for (let b = 0x80; b < 0x100; b++) if (model.single[b] === 0xfffd) undefinedBytes.push(b);
    const info = infos.get(name);
    const lines = [];
    for (let r = 0x80; r < 0x100; r += 16) {
      lines.push(`    '${model.single.slice(r, r + 16).map(u4).join('')}'${r === 0xf0 ? ',' : ' +'} // ${hexByte(r)}`);
    }
    rows.push(`${comment(`${info[0]}: ${info[1]}, from ${map}; U+FFFD at ${undefinedBytes.length === 0 ? 'no byte' : undefinedBytes.map(hexByte).join(', ')}`, '  ')}
  '${name}':
${lines.join('\n')}`);
    summary.push(`${name}: ${undefinedBytes.length} bytes U+FFFD (${undefinedBytes.map(hexByte).join(' ') || 'none'})`);
  }
  const info = infos.get('windows-1252');
  files.set('codePages.singleByte.generated.mts', `${comment(`The eleven single-byte code pages docx4j decodes a metafile's
8-bit text records in, as JDK 21's charsets decode them through Apache POI's call in docx4j, for codePages.mts (CR-036
section 2.6.3, D11).`)}
//
${generatedBy(info)}
${comment(`Each byte of each page, alone and before every byte, was decoded by new String(byte[], Charset.forName(name)), the
call docx4j's copy of POI makes in HwmfText's WmfTextOut.getText and WmfExtTextOut.getText (docx4j 9296d18b0): every
byte gives one character whatever follows it, 0x00 to 0x7F their ASCII ones, and a byte the charset has no character for
gives U+FFFD. Held to Java on every pair of bytes and on ${STRINGS_PER_PAGE} random strings a page.`)}
//
${comment(`The mappings are the JDK's: each charset is built from the file of ${MAPPINGS} named beside it below.`)}
// Do not edit; run the script instead.

/** Each page's characters for the bytes 0x80 to 0xFF, by its JDK charset's name; 0x00 to 0x7F are ASCII in every page. */
export const SINGLE_BYTE_PAGES: { readonly [charset: string]: string } = {
${rows.join('\n')}
};
`);
}

for (const [name, map, from] of DOUBLE_BYTE) {
  const model = models.get(name);
  const info = infos.get(name);
  const singleStream = encodeCells(Int32Array.from(model.single));
  const pairStream = encodeCells(model.cells);
  if (!same(Array.from(decodeCells(singleStream, 256)), model.single)) throw new Error(`${name}: the single bytes do not read back`);
  if (!same(Array.from(decodeCells(pairStream, model.cells.length)), Array.from(model.cells))) throw new Error(`${name}: the pairs do not read back`);
  const { shapes, strings } = shapesOf(model, pairsOf.get(name), 0x81, 0xfe, 0x40, 0xfe);
  const leadsAtEnd = model.leads.filter((b) => model.single[b] !== 0xfffd);
  if (leadsAtEnd.length !== 0) throw new Error(`${name}: a lead byte at the end gives other than U+FFFD: ${leadsAtEnd.map(hexByte).join(', ')}`);
  const undefinedSingles = [];
  for (let b = 0; b < 256; b++) if (!model.leads.includes(b) && model.single[b] === 0xfffd) undefinedSingles.push(b);
  const ranges = rangesOf(model.leads);
  const rangeText = ranges.map(([a, b]) => (a === b ? hexByte(a) : `${hexByte(a)} to ${hexByte(b)}`)).join(', ');
  summary.push([
    `${name}: ${model.leads.length} leads (${rangeText}); of their ${model.cells.length} pairs ${shapes.character} a character,`,
    `${shapes.fffdBoth} one U+FFFD for both, ${shapes.reread} U+FFFD and the trail read again`,
    `(${shapes.rereadCharacter} of them a character, ${shapes.rereadFffd} U+FFFD);`,
    `single bytes U+FFFD: ${undefinedSingles.map(hexByte).join(' ') || 'none'};`,
    `two-byte strings 0x81-0xFE x 0x40-0xFE: ${JSON.stringify(strings)}`,
  ].join(' '));
  files.set(`codePages.${name}.generated.mts`, `${comment(`The ${name} code page as JDK 21's charset decodes it through
Apache POI's call in docx4j, for codePages.mts, which imports this module the first time a metafile's text record is
decoded in the page (CR-036 section 2.6.3, D11).`)}
//
${generatedBy(info)}
${comment(`Every byte, alone and before every byte, was decoded by new String(byte[], Charset.forName("${name}")), the call
docx4j's copy of POI makes in HwmfText's WmfTextOut.getText and WmfExtTextOut.getText (docx4j 9296d18b0); the charset is
${info[0]}, ${info[1]}, its decoder ${info[2]}.`)}
${comment(`${model.leads.length} lead bytes (${rangeText}) read the byte after them. Of those ${model.cells.length} pairs,
${shapes.character} give a character, ${shapes.fffdBoth} give one U+FFFD for both bytes, and ${shapes.reread} give U+FFFD and read the
second byte again (it then gives a character in ${shapes.rereadCharacter} and U+FFFD in ${shapes.rereadFffd}). A lead byte at the end
gives U+FFFD. A byte that is no lead gives one character whatever follows it${undefinedSingles.length === 0 ? '' : `, U+FFFD at
${undefinedSingles.map(hexByte).join(', ')}`}. Held to Java on every pair, on every lead byte before a lead byte it reads again
with a byte after that, and on ${STRINGS_PER_PAGE} random strings.`)}
//
${comment(`The mapping is the JDK's: the charset is built from ${MAPPINGS}${map}, which its comments say is ${from}.`)}
// Do not edit; run the script instead.

/** The lead bytes, as ranges: the first and last byte of each. */
export const LEAD_RANGES: readonly number[] = [${ranges.map(([a, b]) => `${hexByte(a)}, ${hexByte(b)}`).join(', ')}];

/**
 * The 256 bytes' cells (codePages.mts's decodeCells): each byte's character where it is no lead, and where it is one,
 * the character it gives at the end of the input.
 */
export const SINGLES =
${literal(singleStream)};

/** Each lead byte's 256 cells, one for each byte after it, in the order of LEAD_RANGES. */
export const PAIRS =
${literal(pairStream)};
`);
}

const dir = join(root, 'src', 'model', 'text');
let differ = 0;
for (const [file, text] of files) {
  const target = join(dir, file);
  if (check) {
    const committed = existsSync(target) ? readFileSync(target, 'utf8') : '';
    if (committed !== text) {
      console.error(`${target}: differs from what the JDK gives`);
      differ++;
    } else {
      console.log(`${target}: the same (${Buffer.byteLength(text)} bytes)`);
    }
  } else {
    writeFileSync(target, text);
    console.log(`${target}: ${Buffer.byteLength(text)} bytes`);
  }
}
for (const line of summary) console.log(line);
console.log(`the model held to Java on every pair of ${ALL.length} pages and ${wholeStrings} more strings (seed ${seed})`);

// --- --check: the decoder as built -----------------------------------------------------------------------------------

if (check) {
  const built = join(root, 'dist', 'model', 'text', 'codePages.mjs');
  if (!existsSync(built)) {
    console.error(`${built} is not built: npm run build first`);
    process.exit(1);
  }
  const { decodeCodePage } = await import(pathToFileURL(built).href);
  const asString = (units) => String.fromCharCode(...units);
  let held = 0;
  const failures = [];
  const hold = async (name, bytes, expected) => {
    const got = await decodeCodePage(name, bytes);
    if (got !== asString(expected)) {
      if (failures.length < 20) failures.push(`${name} ${bytesHex(bytes)}: decodeCodePage gives ${show(Array.from(got, (c) => c.charCodeAt(0)))}, Java ${show(expected)}`);
    }
    held++;
  };
  for (const name of ALL) {
    const base = at.get(name);
    for (let b = 0; b < 256; b++) await hold(name, Uint8Array.of(b), answers[base + 1 + b]);
    for (let b = 0; b < 256; b++) for (let t = 0; t < 256; t++) await hold(name, Uint8Array.of(b, t), answers[base + 257 + b * 256 + t]);
  }
  for (let i = 0; i < more.length; i++) await hold(more[i][0], more[i][1], moreAnswers[i]);

  // UTF-16LE: every code unit, an odd byte after each, the shapes around a surrogate, and random strings
  const utf = [];
  for (let u = 0; u < 65536; u++) utf.push(['UTF-16LE', Uint8Array.of(u & 0xff, u >> 8)]);
  for (let u = 0; u < 65536; u += 257) utf.push(['UTF-16LE', Uint8Array.of(u & 0xff, u >> 8, 0x41)]);
  const interesting = [0x0000, 0x0041, 0xd800, 0xdbff, 0xdc00, 0xdfff, 0xfeff, 0xfffe, 0xffff];
  const le = (units, tail = []) => Uint8Array.from([...units.flatMap((u) => [u & 0xff, u >> 8]), ...tail]);
  for (const a of interesting) {
    for (const b of interesting) {
      utf.push(['UTF-16LE', le([a, b])], ['UTF-16LE', le([a, b], [0x42])]);
      for (const c of interesting) utf.push(['UTF-16LE', le([a, b, c])], ['UTF-16LE', le([a, b, c], [0x42])]);
    }
  }
  utf.push(['UTF-16LE', new Uint8Array(0)], ['UTF-16LE', Uint8Array.of(0x41)]);
  utf.push(...randomUtf16(rng));
  const utfAnswers = java(utf);
  for (let i = 0; i < utf.length; i++) await hold('UTF-16LE', utf[i][1], utfAnswers[i]);

  let refused = false;
  try {
    await decodeCodePage('windows-1252x', new Uint8Array(0));
  } catch {
    refused = true;
  }
  if (!refused) failures.push('an unknown charset was not refused');

  for (const f of failures) console.error(f);
  console.log(`decodeCodePage held to Java on ${held} strings (${utf.length} of them UTF-16LE): ${failures.length === 0 ? 'the same' : 'DIFFERS'}`);
  if (failures.length !== 0 || differ !== 0) process.exit(1);
}
