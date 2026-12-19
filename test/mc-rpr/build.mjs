// Word check 86 (CR-034 D6), the portfolio's Word bridge round core-ts-mc-rpr-nested-repeated: how Word 365 reads the two
// shapes of an mc:AlternateContent in run properties that docx4j CR-091 built without a measurement (its section 10.1,
// items 4 and 5, handed off in its phase 2): an element nested in a branch, and a property a branch gives twice. Two
// neighbours go with them: two elements in one w:rPr, and a plain property beside a nested element. Run from the
// repository root:
//
//   node test/mc-rpr/build.mjs <an empty directory>
//
// writes each probe (the same bytes on every build) and the staging set: core-ts-mc-rpr-nested-repeated/<job>/ (job.json
// and the input) for each job, with the order and sha256 files. Every job is a save, no code: Word opens the file, then
// saves it as docx, PDF and UTF-8 text. Word's save writes a selected branch's children plainly (docx4j CR-091 section 2,
// symex2), so each run's, mark's, style's and tracked original's properties in it are what Word read; the PDF's colours
// and faces confirm the runs.
//
// Every input is built here for the purpose: a main part of labelled paragraphs, a styles part (w:docDefaults and Normal,
// and each probe's styles), a settings part at compatibility mode 15. The element is written as docx4j's symex2 probes
// wrote it: its namespaces (mc, w14, and the unknown zz, urn:zz) declared on the element, w14 understood and zz not.
// The colours name the branch: red a plain property or an outer Choice, green an inner Choice, blue an inner Fallback,
// purple an outer Fallback, orange a third level's Fallback.
import { writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { zipSync, strToU8 } from 'fflate';

const SET = 'core-ts-mc-rpr-nested-repeated';
// a fixed time makes each probe the same on every build; fflate writes the zip's local time fields, so the time is given in local fields (11:00, the UTC midnight these were first built at in Sydney's summer time) and the bytes are the same in any time zone
const MTIME = new Date(2026, 11, 20, 11);

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_R = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const CT = {
  main: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  styles: 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
  settings: 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
};

// the branch colours
const RED = 'FF0000', GREEN = '00B050', BLUE = '0070C0', PURPLE = '7030A0', ORANGE = 'FFC000';
const color = (v) => `<w:color w:val="${v}"/>`;
const sz = (v) => `<w:sz w:val="${v}"/><w:szCs w:val="${v}"/>`;

/** An mc:AlternateContent: `choices` is [[requires, children], ...]; `fallback` the Fallback's children, or none. The
 *  namespaces are declared on the element only where `declare` (an outer one), as docx4j's symex2 probes declare them. */
function ac(choices, fallback, declare = true) {
  const ns = declare ? ` xmlns:mc="${MC}" xmlns:w14="${W14}" xmlns:zz="urn:zz"` : '';
  return `<mc:AlternateContent${ns}>`
    + choices.map(([req, body]) => `<mc:Choice Requires="${req}">${body}</mc:Choice>`).join('')
    + (fallback === undefined ? '' : `<mc:Fallback>${fallback}</mc:Fallback>`)
    + '</mc:AlternateContent>';
}
/** A nested element: declared by its outer one. */
const inner = (choices, fallback) => ac(choices, fallback, false);

/**
 * Each case: [id, label, the w:rPr's children, the reading by docx4j CR-091's rule (and so CR-034's D6 (a))]. Word's
 * save decides.
 */
const NESTED_SELECT = [
  ['N1', 'outer Choice w14 holds an element: Choice w14 green, Fallback blue; outer Fallback purple',
    ac([['w14', inner([['w14', color(GREEN)]], color(BLUE))]], color(PURPLE)), 'green'],
  ['N2', 'outer Choice w14 holds an element: Choice zz green, Fallback blue; outer Fallback purple',
    ac([['w14', inner([['zz', color(GREEN)]], color(BLUE))]], color(PURPLE)), 'blue'],
  ['N3', 'outer Choice zz red; outer Fallback holds an element: Choice w14 green, Fallback blue',
    ac([['zz', color(RED)]], inner([['w14', color(GREEN)]], color(BLUE))), 'green'],
  ['N4', 'outer Choice zz red; outer Fallback holds an element: Choice zz green, Fallback blue',
    ac([['zz', color(RED)]], inner([['zz', color(GREEN)]], color(BLUE))), 'blue'],
  ['N5', 'outer Choice w14 holds an element with only a Choice zz green; outer Fallback purple',
    ac([['w14', inner([['zz', color(GREEN)]])]], color(PURPLE)), 'no colour'],
  ['N6', 'three levels: Choice w14 > Choice w14 > Choice w14 green, Fallback blue; Fallbacks purple and orange',
    ac([['w14', inner([['w14', inner([['w14', color(GREEN)]], color(BLUE))]], color(PURPLE))]], color(ORANGE)), 'green'],
];

const NESTED_COMBINE = [
  ['N7', 'outer Choice w14: red, then an element (Choice w14 green, Fallback blue); outer Fallback purple',
    ac([['w14', color(RED) + inner([['w14', color(GREEN)]], color(BLUE))]], color(PURPLE)), 'green'],
  ['N8', 'outer Choice w14: an element (Choice w14 green, Fallback blue), then red; outer Fallback purple',
    ac([['w14', inner([['w14', color(GREEN)]], color(BLUE)) + color(RED)]], color(PURPLE)), 'red'],
  ['N9', 'outer Choice w14: bold, then an element (Choice w14 italic, Fallback underline); outer Fallback strike',
    ac([['w14', '<w:b/>' + inner([['w14', '<w:i/>']], '<w:u w:val="single"/>')]], '<w:strike/>'), 'bold italic'],
  ['N10', 'red plainly, then an element whose Choice w14 nests Choice w14 green, Fallback blue; outer Fallback purple',
    color(RED) + ac([['w14', inner([['w14', color(GREEN)]], color(BLUE))]], color(PURPLE)), 'green'],
  ['N11', 'an element whose Choice w14 nests Choice w14 green, Fallback blue; outer Fallback purple; then red plainly',
    ac([['w14', inner([['w14', color(GREEN)]], color(BLUE))]], color(PURPLE)) + color(RED), 'red'],
];

const REPEATED = [
  ['R1', 'Choice w14: red, then green; Fallback blue',
    ac([['w14', color(RED) + color(GREEN)]], color(BLUE)), 'green'],
  ['R2', 'Choice zz red; Fallback: red, then green',
    ac([['zz', color(RED)]], color(RED) + color(GREEN)), 'green'],
  ['R3', 'Choice w14: rFonts ascii and hAnsi Courier New, then rFonts eastAsia MS Mincho; Fallback none',
    ac([['w14', '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:rFonts w:eastAsia="MS Mincho"/>']], ''),
    'Courier New (the two merged)'],
  ['R4', 'Choice w14: bold, then bold 0',
    ac([['w14', '<w:b/><w:b w:val="0"/>']], ''), 'not bold'],
  ['R5', 'Choice w14: bold 0, then bold',
    ac([['w14', '<w:b w:val="0"/><w:b/>']], ''), 'bold'],
  ['R6', 'Choice w14: size 40, then size 16',
    ac([['w14', sz(40) + sz(16)]], ''), '8 pt'],
  ['R7', 'Choice w14: underline single, then double',
    ac([['w14', '<w:u w:val="single"/><w:u w:val="double"/>']], ''), 'double underline'],
];

const TWO_ELEMENTS = [
  ['T1', 'two elements: Choice w14 red; then Choice w14 green',
    ac([['w14', color(RED)]], '') + ac([['w14', color(GREEN)]], ''), 'green'],
  ['T2', 'two elements: Choice w14 green; then Choice zz red, Fallback blue',
    ac([['w14', color(GREEN)]], '') + ac([['zz', color(RED)]], color(BLUE)), 'blue'],
  ['T3', 'two elements: Choice w14 bold; then Choice w14 italic',
    ac([['w14', '<w:b/>']], '') + ac([['w14', '<w:i/>']], ''), 'bold italic'],
];

const para = (id, label, rPr) => `<w:p><w:r><w:t xml:space="preserve">${id} ${label} [</w:t></w:r>`
  + `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">Sample text ${id}</w:t></w:r>`
  + `<w:r><w:t xml:space="preserve">]</w:t></w:r></w:p>`;
const title = (text) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** A probe of run-level cases: one paragraph each. */
const runsProbe = (name, cases) => ({ body: title(`check 86 ${name}`) + cases.map(([id, label, rPr]) => para(id, label, rPr)).join('') });

/** The positions probe: the element in a paragraph style's, a character style's, a mark's and a tracked original's
 *  run properties, `shapes` giving [id, label, rPr children, docx4j's reading] for each position in turn. */
function positionsProbe(name, [pStyle, cStyle, mark, original]) {
  const styles = `<w:style w:type="paragraph" w:customStyle="1" w:styleId="ProbePara"><w:name w:val="ProbePara"/>`
    + `<w:basedOn w:val="Normal"/><w:rPr>${pStyle[2]}</w:rPr></w:style>`
    + `<w:style w:type="character" w:customStyle="1" w:styleId="ProbeChar"><w:name w:val="ProbeChar"/>`
    + `<w:rPr>${cStyle[2]}</w:rPr></w:style>`;
  const body = title(`check 86 ${name}`)
    + `<w:p><w:pPr><w:pStyle w:val="ProbePara"/></w:pPr><w:r><w:t xml:space="preserve">${pStyle[0]} ${pStyle[1]}: Sample text</w:t></w:r></w:p>`
    + `<w:p><w:r><w:t xml:space="preserve">${cStyle[0]} ${cStyle[1]} [</w:t></w:r><w:r><w:rPr><w:rStyle w:val="ProbeChar"/></w:rPr>`
    + `<w:t xml:space="preserve">Sample text ${cStyle[0]}</w:t></w:r><w:r><w:t xml:space="preserve">]</w:t></w:r></w:p>`
    + `<w:p><w:r><w:t xml:space="preserve">${mark[0]} ${mark[1]}; the empty paragraph after this one has it</w:t></w:r></w:p>`
    + `<w:p><w:pPr><w:rPr>${mark[2]}</w:rPr></w:pPr></w:p>`
    + `<w:p><w:r><w:t xml:space="preserve">${original[0]} ${original[1]}, as a tracked change's original; the run is plainly red [</w:t></w:r>`
    + `<w:r><w:rPr>${color(RED)}<w:rPrChange w:id="1" w:author="Probe" w:date="2026-12-20T00:00:00Z"><w:rPr>${original[2]}</w:rPr></w:rPrChange></w:rPr>`
    + `<w:t xml:space="preserve">Sample text ${original[0]}</w:t></w:r><w:r><w:t xml:space="preserve">]</w:t></w:r></w:p>`;
  return { body, styles };
}

/** The mark's own shapes: sizes, since a mark has no text to colour. */
const MARK_NESTED = ['M1', 'a mark: outer Choice w14 holds an element (Choice w14 size 48, Fallback size 16); outer Fallback size 32',
  ac([['w14', inner([['w14', sz(48)]], sz(16))]], sz(32)), '24 pt'];
const MARK_REPEATED = ['M2', 'a mark: Choice w14 size 48, then size 16; Fallback size 32',
  ac([['w14', sz(48) + sz(16)]], sz(32)), '8 pt'];

const [N1, N2] = NESTED_SELECT;
const [R1, , R3] = REPEATED;
/** Each probe, by name. */
export const PROBES = {
  '86a-nested-select': runsProbe('86a nested, which branch', NESTED_SELECT),
  '86b-nested-combine': runsProbe('86b nested, with other properties', NESTED_COMBINE),
  '86c-nested-positions': positionsProbe('86c nested, in styles, a mark and a tracked original', [
    ['P1', 'paragraph style, ' + N1[1], N1[2]], ['P2', 'character style, ' + N2[1], N2[2]], MARK_NESTED, ['P3', N1[1], N1[2]]]),
  '86d-repeated': runsProbe('86d a property a branch gives twice', REPEATED),
  '86e-two-elements': runsProbe('86e two elements in one w:rPr', TWO_ELEMENTS),
  '86f-repeated-positions': positionsProbe('86f repeated, in styles, a mark and a tracked original', [
    ['P4', 'paragraph style, ' + R1[1], R1[2]], ['P5', 'character style, ' + R3[1], R3[2]], MARK_REPEATED, ['P6', R1[1], R1[2]]]),
};

/** Every case with the reading docx4j CR-091's rule gives as its section 10.1 describes it (not docx4j run on these
 *  probes), for the CR and for reading Word's results. */
export const CASES = [
  ...[...NESTED_SELECT, ...NESTED_COMBINE, ...REPEATED, ...TWO_ELEMENTS, MARK_NESTED, MARK_REPEATED]
    .map(([id, label, , rule]) => ({ id, label, rule })),
  { id: 'P1', label: `86c paragraph style, ${N1[1]}`, rule: N1[3] },
  { id: 'P2', label: `86c character style, ${N2[1]}`, rule: N2[3] },
  { id: 'P3', label: `86c tracked original, ${N1[1]}`, rule: N1[3] },
  { id: 'P4', label: `86f paragraph style, ${R1[1]}`, rule: R1[3] },
  { id: 'P5', label: `86f character style, ${R3[1]}`, rule: `${R3[3]}, where the styles part merges as the main part does` },
  { id: 'P6', label: `86f tracked original, ${R1[1]}`, rule: R1[3] },
];

const PG = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>';
const STYLES = (own = '') => `${XML}<w:styles xmlns:w="${W}">`
  + '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Times New Roman"/>'
  + '<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-AU" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>'
  + '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
  + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
  + '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>'
  + own + '</w:styles>';
const SETTINGS = `${XML}<w:settings xmlns:w="${W}">`
  + '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>'
  + '</w:settings>';

function probe({ body, styles }) {
  return {
    '[Content_Types].xml': strToU8(`${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + `<Override PartName="/word/document.xml" ContentType="${CT.main}"/><Override PartName="/word/styles.xml" ContentType="${CT.styles}"/>`
      + `<Override PartName="/word/settings.xml" ContentType="${CT.settings}"/></Types>`),
    '_rels/.rels': strToU8(`${XML}<Relationships xmlns="${PKG_R}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`),
    'word/_rels/document.xml.rels': strToU8(`${XML}<Relationships xmlns="${PKG_R}">`
      + `<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${R}/settings" Target="settings.xml"/></Relationships>`),
    'word/document.xml': strToU8(`${XML}<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr>${PG}</w:sectPr></w:body></w:document>`),
    'word/styles.xml': strToU8(STYLES(styles)),
    'word/settings.xml': strToU8(SETTINGS),
  };
}

/** Every probe of check 86, by file name. */
export function check86Probes() {
  return Object.fromEntries(Object.entries(PROBES).map(([name, p]) => [`${name}.docx`, zipSync(probe(p), { mtime: MTIME })]));
}

const save = (name, input) => [name, input, { verb: 'save', input, formats: ['docx', 'pdf', 'txt-utf8'], timeoutSeconds: 120 }];
/** The jobs, in order. */
export const check86Jobs = Object.keys(PROBES).map((name) => save(name, `${name}.docx`));

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const out = process.argv[2];
  if (!out || !existsSync(out) || readdirSync(out).length > 0) {
    console.error('usage: node test/mc-rpr/build.mjs <an empty directory>');
    process.exit(1);
  }
  const probes = check86Probes();
  const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
  for (const [name, bytes] of Object.entries(probes)) writeFileSync(join(out, name), bytes);
  const sums = [];
  const put = (rel, bytes) => {
    mkdirSync(dirname(join(out, SET, rel)), { recursive: true });
    writeFileSync(join(out, SET, rel), bytes);
    sums.push(`${sha256(bytes)}  ${SET}/${rel}`);
  };
  for (const [name, input, spec] of check86Jobs) {
    put(`${name}/${input}`, probes[input]);
    put(`${name}/job.json`, strToU8(JSON.stringify(spec)));
  }
  writeFileSync(join(out, `${SET}.order.txt`), check86Jobs.map(([name]) => name).join('\n') + '\n');
  writeFileSync(join(out, `${SET}.sha256`), sums.join('\n') + '\n');
  for (const [name, bytes] of Object.entries(probes)) console.log(`${name} ${sha256(bytes)}`);
  console.log(`${check86Jobs.length} jobs in ${SET}`);
}
