// Word check 85 (CR-039 phase 0), the portfolio's Word bridge round core-ts-word-defaults-scripts: which face Word 365 draws
// for East Asian and right-to-left text where a package states no run defaults (no styles part), with no theme part and
// with Word's own 2023 Office theme, under each w:themeFontLang. docx4j CR-085's rounds measured Latin text only (its
// section 1, "Unmeasured: East Asian and complex-script runs with no theme part"). Run from the repository root after
// `npm run build`:
//
//   node test/word-defaults/build.mjs <an empty directory>
//
// writes each probe (the same bytes on every build) and the staging set: core-ts-word-defaults-scripts/<job>/ (job.json
// and the input) for each job, with the order and sha256 files. Every job is a save, no code: Word opens the file, then
// saves it as docx, PDF and UTF-8 text. The PDF's fonts say which face drew each script.
//
// Every input is built here for the purpose: a main part of eight paragraphs, one per script, with no properties but an
// RTL paragraph's w:bidi and its run's w:rtl; a settings part (compatibility mode 15, and w:themeFontLang where the probe
// names one); and, for the second five, the 2023 Office theme docx4j bundles (src/model/fonts/themes.generated.mts, the
// minor font scheme Word's own re-save of docx4j's wdd17 adds: latin Aptos, ea and cs empty, the per-script fonts).
import { writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { zipSync, strToU8 } from 'fflate';
import { THEME_2023_XML } from '../../dist/model/fonts/themes.generated.mjs';

const SET = 'core-ts-word-defaults-scripts';
// a fixed time makes each probe the same on every build; fflate writes the zip's local time fields, so the time is given in local fields (11:00, the UTC midnight these were first built at in Sydney's summer time) and the bytes are the same in any time zone
const MTIME = new Date(2026, 11, 13, 11);

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_R = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = {
  main: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  settings: 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
  theme: 'application/vnd.openxmlformats-officedocument.theme+xml',
};

/** One paragraph per script: [label, text, right to left]. */
export const SCRIPTS = [
  ['Latin', 'Latin text in the minor font.', false],
  ['Japanese', '日本語の文章です。ひらがなとカタカナ。', false],
  ['Simplified Chinese', '这是简体中文的句子。', false],
  ['Traditional Chinese', '這是繁體中文的句子。', false],
  ['Korean', '한국어 문장입니다.', false],
  ['Arabic', 'هذه جملة باللغة العربية.', true],
  ['Hebrew', 'זהו משפט בעברית.', true],
  ['Thai', 'นี่คือประโยคภาษาไทย', false],
];

const para = ([, text, rtl]) => rtl
  ? `<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
  : `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const PG = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>';
const DOCUMENT = `${XML}<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${SCRIPTS.map(para).join('')}<w:sectPr>${PG}</w:sectPr></w:body></w:document>`;

/** The settings part: compatibility mode 15, and w:themeFontLang's attributes where given. */
const settings = (lang) => `${XML}<w:settings xmlns:w="${W}">`
  + '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>'
  + (lang ? `<w:themeFontLang ${Object.entries(lang).map(([k, v]) => `w:${k}="${v}"`).join(' ')}/>` : '')
  + '</w:settings>';

/** The w:themeFontLang of each probe pair; none for the first. */
const LANGS = [
  ['none', undefined],
  ['ja-ar', { val: 'en-US', eastAsia: 'ja-JP', bidi: 'ar-SA' }],
  ['zhcn-he', { val: 'en-US', eastAsia: 'zh-CN', bidi: 'he-IL' }],
  ['ko', { val: 'en-US', eastAsia: 'ko-KR' }],
  ['zhtw', { val: 'en-US', eastAsia: 'zh-TW' }],
];

/** Each probe: no styles part; `theme` the 2023 Office theme or none; `lang` the w:themeFontLang. */
export const PROBES = Object.fromEntries([false, true].flatMap((theme, t) => LANGS.map(([name, lang], i) =>
  [`85${String.fromCharCode(97 + t * LANGS.length + i)}-${theme ? 'theme' : 'notheme'}-${name}`, { theme, lang }])));

function probe({ theme, lang }) {
  const overrides = [['/word/document.xml', CT.main], ['/word/settings.xml', CT.settings]];
  const rels = [`<Relationship Id="rId1" Type="${R}/settings" Target="settings.xml"/>`];
  const files = {
    'word/document.xml': strToU8(DOCUMENT),
    'word/settings.xml': strToU8(settings(lang)),
  };
  if (theme) {
    overrides.push(['/word/theme/theme1.xml', CT.theme]);
    rels.push(`<Relationship Id="rId2" Type="${R}/theme" Target="theme/theme1.xml"/>`);
    files['word/theme/theme1.xml'] = strToU8(THEME_2023_XML);
  }
  return {
    '[Content_Types].xml': strToU8(`${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
      + `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + overrides.map(([p, c]) => `<Override PartName="${p}" ContentType="${c}"/>`).join('') + '</Types>'),
    '_rels/.rels': strToU8(`${XML}<Relationships xmlns="${PKG_R}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`),
    'word/_rels/document.xml.rels': strToU8(`${XML}<Relationships xmlns="${PKG_R}">${rels.join('')}</Relationships>`),
    ...files,
  };
}

/** Every probe of check 85, by file name. */
export function check85Probes() {
  return Object.fromEntries(Object.entries(PROBES).map(([name, p]) => [`${name}.docx`, zipSync(probe(p), { mtime: MTIME })]));
}

const save = (name, input) => [name, input, { verb: 'save', input, formats: ['docx', 'pdf', 'txt-utf8'], timeoutSeconds: 120 }];
/** The jobs, in order. */
export const check85Jobs = Object.keys(PROBES).map((name) => save(name, `${name}.docx`));

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const out = process.argv[2];
  if (!out || !existsSync(out) || readdirSync(out).length > 0) {
    console.error('usage: node test/word-defaults/build.mjs <an empty directory>');
    process.exit(1);
  }
  const probes = check85Probes();
  const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
  for (const [name, bytes] of Object.entries(probes)) writeFileSync(join(out, name), bytes);
  const sums = [];
  const put = (rel, bytes) => {
    mkdirSync(dirname(join(out, SET, rel)), { recursive: true });
    writeFileSync(join(out, SET, rel), bytes);
    sums.push(`${sha256(bytes)}  ${SET}/${rel}`);
  };
  for (const [name, input, spec] of check85Jobs) {
    put(`${name}/${input}`, probes[input]);
    put(`${name}/job.json`, strToU8(JSON.stringify(spec)));
  }
  writeFileSync(join(out, `${SET}.order.txt`), check85Jobs.map(([name]) => name).join('\n') + '\n');
  writeFileSync(join(out, `${SET}.sha256`), sums.join('\n') + '\n');
  for (const [name, bytes] of Object.entries(probes)) console.log(`${name} ${sha256(bytes)}`);
  console.log(`${check85Jobs.length} jobs in ${SET}`);
}
