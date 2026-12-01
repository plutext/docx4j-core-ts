#!/usr/bin/env node
// Writes src/model/text/unicodeLetters.generated.mts, the Unicode data the inspector's face tests read (CR-036 section
// 2.6.2, D12), from the UnicodeData.txt and Blocks.txt of a stated version:
//
//   node scripts/generate-unicode-letters.mjs <UnicodeData.txt> <Blocks.txt> <version> [--check]
//
// The files are https://www.unicode.org/Public/<version>/ucd/UnicodeData.txt and Blocks.txt; the UnicodeData.txt is the
// one the case mapping is generated from (scripts/generate-case-mapping.mjs, the same SHA-256 at 15.0.0). The table holds:
// - each code point's general category as docx4j's InspectWalk.category() gives it (Java's Character.getType: the
//   letters, marks, numbers, separators and C categories by their two letters, punctuation and symbols all "P");
// - the simple lowercase mapping (field 13; Java's Character.toLowerCase(int)); the uppercase is CaseMapping's;
// - for each letter and decimal digit, the first word of its name as docx4j's script() reads Character.getName(int): the
//   name's first word, or for a code point in a range UnicodeData names none of (<CJK Ideograph, First>, ...) the first
//   word of its block's name as Java names the block.
//
// Every run holds the table to the JDK on the PATH (scripts/UnicodeLetters.java, by `java`), which must report the same
// Unicode version, over every code point: the generation stops at the first difference, and the header records the JDK.
// With --check the file is compared, not written. JavaScript's own categories and case mappings are the runtime's ICU,
// a later Unicode than docx4j's JDK 21 (Node 22 and 24 report 17.0), which is why the table is generated (D12).
import { execFileSync, spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = dirname(dirname(fileURLToPath(import.meta.url)));
const [unicodeData, blocksTxt, version, flag] = process.argv.slice(2);
if (!unicodeData || !blocksTxt || !/^\d+\.\d+\.\d+$/.test(version ?? '')) {
  console.error('usage: node scripts/generate-unicode-letters.mjs <UnicodeData.txt> <Blocks.txt> <version, e.g. 15.0.0> [--check]');
  process.exit(2);
}

const CATEGORIES = ['Cn', 'Lu', 'Ll', 'Lt', 'Lm', 'Lo', 'Mn', 'Me', 'Mc', 'Nd', 'Nl', 'No', 'Zs', 'Zl', 'Zp', 'Cc', 'Cf', 'Co', 'Cs', 'P'];
const docx4jCategory = (gc) => (gc[0] === 'P' || gc[0] === 'S' ? 'P' : gc);
const letterOrDigit = (cat) => cat[0] === 'L' || cat === 'Nd';

const dataBytes = readFileSync(unicodeData);
const blockBytes = readFileSync(blocksTxt);

// the blocks, by Java's name for each: upper case, spaces and hyphens to underscores (Character.UnicodeBlock's constants)
const blocks = [];
for (const line of blockBytes.toString('utf8').split('\n')) {
  const m = /^([0-9A-F]+)\.\.([0-9A-F]+); (.+)$/.exec(line.trim());
  if (m) blocks.push([Number.parseInt(m[1], 16), Number.parseInt(m[2], 16), m[3].toUpperCase().replace(/[ -]/g, '_')]);
}
const blockWord = (cp) => {
  const b = blocks.find(([s, e]) => cp >= s && cp <= e);
  if (b === undefined) throw new Error(`U+${cp.toString(16)} is in no block`);
  return b[2].split('_')[0];
};

const category = new Uint8Array(0x110000); // Cn
const lower = new Map();
const word = new Map();
let rangeStart;
for (const line of dataBytes.toString('utf8').split('\n')) {
  if (line === '') continue;
  const f = line.split(';');
  const cp = Number.parseInt(f[0], 16);
  const cat = docx4jCategory(f[2]);
  const index = CATEGORIES.indexOf(cat);
  if (index < 0) throw new Error(`${f[0]}: category ${f[2]}`);
  const assign = (c) => {
    category[c] = index;
    if (f[13] !== '') lower.set(c, Number.parseInt(f[13], 16));
  };
  if (f[1].endsWith(', First>')) {
    rangeStart = cp;
    continue;
  }
  if (f[1].endsWith(', Last>')) {
    for (let c = rangeStart; c <= cp; c++) {
      assign(c);
      if (letterOrDigit(cat)) word.set(c, blockWord(c));
    }
    rangeStart = undefined;
    continue;
  }
  assign(cp);
  if (letterOrDigit(cat)) word.set(cp, f[1].split(' ')[0]);
}

// held to the JDK
const dump = execFileSync('java', [join(root, 'scripts', 'UnicodeLetters.java')], { maxBuffer: 1 << 28, encoding: 'utf8' });
const javaVersion = spawnSync('java', ['-version'], { encoding: 'utf8' }).stderr.trim();
const jdkCategory = new Uint8Array(0x110000);
const jdkLower = new Map();
const jdkWord = new Map();
let jdk;
{
  let at = 0, cat = 0;
  for (const line of dump.split('\n')) {
    if (line === '') continue;
    const [k, a, b] = line.split(' ');
    if (k === 'V') { jdk = { version: a, unicode: b }; continue; }
    const cp = Number.parseInt(a, 16);
    if (k === 'C') {
      for (; at < cp; at++) jdkCategory[at] = cat;
      cat = CATEGORIES.indexOf(b);
    } else if (k === 'L') {
      jdkLower.set(cp, Number.parseInt(b, 16));
    } else if (k === 'N') {
      jdkWord.set(cp, b);
    }
  }
  for (; at < 0x110000; at++) jdkCategory[at] = cat;
}
const differences = [];
for (let c = 0; c < 0x110000 && differences.length < 20; c++) {
  if (category[c] !== jdkCategory[c]) differences.push(`U+${c.toString(16)}: category ${CATEGORIES[category[c]]}, the JDK's ${CATEGORIES[jdkCategory[c]]}`);
  if ((lower.get(c) ?? c) !== (jdkLower.get(c) ?? c)) differences.push(`U+${c.toString(16)}: lowercase ${lower.get(c)}, the JDK's ${jdkLower.get(c)}`);
  if (word.get(c) !== jdkWord.get(c)) differences.push(`U+${c.toString(16)}: name ${word.get(c)}, the JDK's ${jdkWord.get(c)}`);
}
if (jdk?.unicode !== version.replace(/\.0$/, '') || differences.length > 0) {
  console.error(`the JDK (${jdk?.version}, Unicode ${jdk?.unicode}) differs from Unicode ${version}:\n${differences.join('\n')}`);
  process.exit(1);
}

// runs
const categoryRuns = [];
for (let c = 0; c < 0x110000; c++) if (c === 0 || category[c] !== category[c - 1]) categoryRuns.push([c, category[c]]);
const lowerRuns = [];
for (const [cp, l] of [...lower].filter(([c, l]) => c !== l).sort((a, b) => a[0] - b[0])) {
  const delta = l - cp;
  const last = lowerRuns[lowerRuns.length - 1];
  if (last && last[2] === delta) {
    const step = cp - last[1];
    if ((last[0] === last[1] && (step === 1 || step === 2)) || (last[0] !== last[1] && step === last[3])) {
      last[3] = step;
      last[1] = cp;
      continue;
    }
  }
  lowerRuns.push([cp, cp, delta, 1]);
}
// a name run covers letters and digits only: what lies between two of one word, of no other word, joins them
const words = [];
const nameRuns = [];
for (const [cp, w] of [...word].sort((a, b) => a[0] - b[0])) {
  let i = words.indexOf(w);
  if (i < 0) i = words.push(w) - 1;
  const last = nameRuns[nameRuns.length - 1];
  if (last && last[2] === i) last[1] = cp;
  else nameRuns.push([cp, cp, i]);
}

const hex = (n) => `0x${n.toString(16).toUpperCase()}`;
const lines = (items, per) => {
  const out = [];
  for (let i = 0; i < items.length; i += per) out.push(`  ${items.slice(i, i + per).join(', ')},`);
  return out.join('\n');
};
const sha = (b) => createHash('sha256').update(b).digest('hex');
const javaLine = javaVersion.split('\n')[0];
const out = `// The Unicode ${version} data the inspector's face tests read (CR-036 section 2.6.2, D12), as docx4j's InspectWalk reads
// Java's Character: category() (Character.getType), Character.toLowerCase(int), and script() (the first word of
// Character.getName(int)) for the letters and decimal digits.
//
// Generated by scripts/generate-unicode-letters.mjs from https://www.unicode.org/Public/${version}/ucd/UnicodeData.txt
// (SHA-256 ${sha(dataBytes)}) and Blocks.txt (SHA-256 ${sha(blockBytes)}):
// ${categoryRuns.length} category runs, ${lowerRuns.length} lowercase runs (${[...lower].filter(([c, l]) => c !== l).length} code points), ${nameRuns.length} name runs of ${words.length} words.
// Held at generation to ${javaLine} (Unicode ${jdk.unicode}) over every code point: no difference.
// Do not edit; run the script instead.

/** The Unicode version of the table. */
export const UNICODE_LETTERS_VERSION = '${version}';

/** docx4j's two-letter categories, by index; punctuation and symbols are all \`P\`. */
export const CATEGORIES: readonly string[] = [${CATEGORIES.map((c) => `'${c}'`).join(', ')}];

/** The first code point of each run of one category, ascending from 0. */
export const CATEGORY_STARTS: readonly number[] = [
${lines(categoryRuns.map((r) => hex(r[0])), 12)}
];

/** Each run's category, a character a run: \`A\` is \`CATEGORIES[0]\`, \`B\` the next, .... */
export const CATEGORY_OF_RUN = '${categoryRuns.map((r) => String.fromCharCode(65 + r[1])).join('')}';

/**
 * Runs of code points lowercased by one delta: \`start, end, delta, stride\` each, by \`start\`; every \`stride\`th code point
 * from \`start\` to \`end\` maps to itself plus \`delta\`.
 */
export const LOWERCASE_RUNS: readonly number[] = [
${lowerRuns.map((r) => `  ${hex(r[0])}, ${hex(r[1])}, ${r[2]}, ${r[3]},`).join('\n')}
];

/** The first words of the letters' and digits' names, by index. */
export const NAME_WORDS: readonly string[] = [
${lines(words.map((w) => `'${w}'`), 8)}
];

/**
 * Runs of letters and digits whose names begin with one word: \`start, end, word\` each, by \`start\`, the word an index
 * into \`NAME_WORDS\`. A code point between \`start\` and \`end\` that is no letter or digit is not covered.
 */
export const NAME_RUNS: readonly number[] = [
${lines(nameRuns.map((r) => `${hex(r[0])}, ${hex(r[1])}, ${r[2]}`), 6)}
];
`;

const target = join(root, 'src', 'model', 'text', 'unicodeLetters.generated.mts');
if (flag === '--check') {
  if (readFileSync(target, 'utf8') !== out) {
    console.error(`${target} differs from Unicode ${version} as generated with ${javaLine}`);
    process.exit(1);
  }
  console.log(`${target}: the same`);
} else {
  writeFileSync(target, out);
  console.log(`${target}: ${categoryRuns.length} category runs, ${lowerRuns.length} lowercase runs, ${nameRuns.length} name runs (${words.length} words); held to ${javaLine}`);
}
