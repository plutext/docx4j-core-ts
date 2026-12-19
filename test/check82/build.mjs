// Word check 82 (CR-012 section 32), the portfolio's Word bridge round core-ts-table-vanish: what Office JS's text
// (Paragraph.text, Body.text, Table.values, search) does with a run hidden by a table style's w:vanish, its own or a
// conditional format's, which this package's Paragraph.text leaves out of its hidden rule unmeasured, and with the toggle
// cases of the portfolio's round toggle-w1 (test/toggle-w1/, whose display Word has already answered). Run from the
// repository root:
//
//   node test/check82/build.mjs <an empty directory>
//
// writes 82-table-vanish.docx (this directory's copy is that file byte for byte) and the staging set: core-ts-table-vanish/
// <job>/ (job.json, check.html, check-script.js, the input) for the three check jobs and the save job, with the order and
// sha256 files. The check jobs read and write nothing; the save job, no code, gives Word's PDF and UTF-8 text of the new file.
import { readFileSync, writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { zipSync, strToU8 } from 'fflate';

const here = dirname(fileURLToPath(import.meta.url));
const SET = 'core-ts-table-vanish';
const TEMPLATE = '82-table-vanish.docx';

// ------------------------------------------------------------------ the template

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const SHOWN = '<w:rPr><w:vanish w:val="0"/></w:rPr>';
const BORDERS = '<w:tblPr><w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((e) => `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('') + '</w:tblBorders></w:tblPr>';

/** toggle-w1's styles, with the three table styles of this round. */
const STYLES = `${XML}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="24"/></w:rPr></w:rPrDefault>`
  + '<w:pPrDefault><w:pPr><w:spacing w:after="120"/></w:pPr></w:pPrDefault></w:docDefaults>'
  + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
  + '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/></w:style>'
  + '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>'
  + '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="PV"><w:name w:val="PV"/><w:rPr><w:vanish/></w:rPr></w:style>'
  + '<w:style w:type="character" w:styleId="CV"><w:name w:val="CV"/><w:rPr><w:vanish/></w:rPr></w:style>'
  // the table style's own run properties hide (toggle-w1's TV)
  + `<w:style w:type="table" w:styleId="TV"><w:name w:val="TV"/><w:rPr><w:vanish/></w:rPr>${BORDERS}</w:style>`
  // only its header row's conditional format hides
  + `<w:style w:type="table" w:styleId="TF"><w:name w:val="TF"/>${BORDERS}<w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>`
  // its header row's conditional format sets capitals, for the casing Office JS's text gives
  + `<w:style w:type="table" w:styleId="TK"><w:name w:val="TK"/>${BORDERS}<w:tblStylePr w:type="firstRow"><w:rPr><w:caps/></w:rPr></w:tblStylePr></w:style>`
  + '</w:styles>';

/** A case's paragraph: its label and "] END" shown directly, the token between them with `rPr`, the mark shown. */
const p = (token, rPr = '', pStyle = '') => `<w:p><w:pPr>${pStyle ? `<w:pStyle w:val="${pStyle}"/>` : ''}${SHOWN}</w:pPr>`
  + `<w:r>${SHOWN}<w:t xml:space="preserve">${token.slice(0, 4).replace(/_$/, '')} [</w:t></w:r>`
  + `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t>${token}</w:t></w:r>`
  + `<w:r>${SHOWN}<w:t xml:space="preserve">] END</w:t></w:r></w:p>`;
const gap = `<w:p><w:pPr>${SHOWN}</w:pPr></w:p>`;
const LOOK = {
  none: '<w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>',
  header: '<w:tblLook w:val="0020" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>',
  absent: '',
};
/** A one-column table: its style, its look, and one cell's content a row. */
const table = (style, look, rows) => `<w:tbl><w:tblPr>${style ? `<w:tblStyle w:val="${style}"/>` : ''}<w:tblW w:w="5000" w:type="dxa"/>${LOOK[look]}</w:tblPr>`
  + '<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>'
  + rows.map((content) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`).join('') + '</w:tbl>' + gap;

/** The cases, each with what it asks. */
const CASES = [
  // X01, X02: the controls, a plain token and one hidden directly (check 48b: Paragraph.text never holds hidden text, shown or not)
  p('X01_PLAIN'),
  p('X02_DIRECT_HIDDEN', '<w:vanish/>'),
  // X03: the table style's own w:vanish (toggle-w1's T10)
  table('TV', 'none', [p('X03_TBL_OWN')]),
  // X04: the header row's conditional format, the look's firstRow on: the header's token, then a body row's
  table('TF', 'header', [p('X04a_FIRSTROW_ON_HEADER'), p('X04b_FIRSTROW_ON_BODY')]),
  // X05: the same with the look's firstRow off
  table('TF', 'none', [p('X05a_FIRSTROW_OFF_HEADER'), p('X05b_FIRSTROW_OFF_BODY')]),
  // X06: the conditional format with a paragraph style that hides (17.3.7's toggle across the table and paragraph levels)
  table('TF', 'header', [p('X06a_COND_AND_P', '', 'PV'), p('X06b_P_ONLY_BODY', '', 'PV')]),
  // X07: the conditional format with a character style that hides
  table('TF', 'header', [p('X07a_COND_AND_C', '<w:rStyle w:val="CV"/>'), p('X07b_C_ONLY_BODY', '<w:rStyle w:val="CV"/>')]),
  // X08: the conditional format under the run's own w:vanish w:val="0"
  table('TF', 'header', [p('X08a_COND_DIRECT_OFF', '<w:vanish w:val="0"/>')]),
  // X09: a table with no style nested in a cell of TV's: the outer cell's text before and after it, and the inner's
  table('TV', 'none', [p('X09a_OUTER_BEFORE') + table('', 'none', [p('X09b_INNER_NO_STYLE')]).replace(gap, '') + p('X09c_OUTER_AFTER')]),
  // X10: a header row's conditional w:caps on lower-case tokens: the casing Office JS's text gives
  table('TK', 'header', [p('x10a_caps_header'), p('x10b_plain_body')]),
  // X11: the conditional format with no w:tblLook at all, where Word takes 04A0, firstRow on
  table('TF', 'absent', [p('X11a_NO_LOOK_HEADER'), p('X11b_NO_LOOK_BODY')]),
];

const DOCUMENT = `${XML}<w:document ${NS}><w:body>${CASES.join('')}`
  + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'
  + '</w:body></w:document>';

const PARTS = {
  '[Content_Types].xml': `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    + '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>',
  '_rels/.rels': `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  'word/_rels/document.xml.rels': `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>',
  'word/document.xml': DOCUMENT,
  'word/styles.xml': STYLES,
  'word/settings.xml': `${XML}<w:settings ${NS}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
};

// fflate writes the zip's local time fields, so the time is given in local fields (11:00, the UTC midnight it was first built at in Sydney's summer time) and the bytes are the same in any time zone
const MTIME = new Date(2026, 11, 1, 11);

/** The template's bytes, the same on every build. */
export function check82Template() {
  const files = {};
  for (const [name, xml] of Object.entries(PARTS)) files[name] = [strToU8(xml), { mtime: MTIME }];
  return zipSync(files);
}

/** The jobs: the check on each toggle-w1 probe and on the new file, and the new file saved as PDF and UTF-8 text. */
const check = (name, input) => [name, input, { verb: 'check', input, checkHtml: 'check.html', checkScript: 'check-script.js', timeoutSeconds: 120 }];
export const check82Jobs = [
  check('82a-toggle-styles', 'tg1-styles.docx'),
  check('82b-toggle-defaults', 'tg2-defaults.docx'),
  check('82c-table-vanish', TEMPLATE),
  ['82d-table-vanish-save', TEMPLATE, { verb: 'save', input: TEMPLATE, formats: ['pdf', 'txt-utf8'], timeoutSeconds: 120 }],
];

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const out = process.argv[2];
  if (!out || !existsSync(out) || readdirSync(out).length > 0) {
    console.error('usage: node test/check82/build.mjs <an empty directory>');
    process.exit(1);
  }
  const template = check82Template();
  writeFileSync(join(out, TEMPLATE), template);
  const inputs = {
    [TEMPLATE]: template,
    'tg1-styles.docx': readFileSync(join(here, '..', 'toggle-w1', 'tg1-styles.docx')),
    'tg2-defaults.docx': readFileSync(join(here, '..', 'toggle-w1', 'tg2-defaults.docx')),
  };
  const sums = [];
  const put = (rel, bytes) => {
    mkdirSync(dirname(join(out, SET, rel)), { recursive: true });
    writeFileSync(join(out, SET, rel), bytes);
    sums.push(`${createHash('sha256').update(bytes).digest('hex')}  ${SET}/${rel}`);
  };
  for (const [name, input, spec] of check82Jobs) {
    if (spec.verb === 'check') {
      put(`${name}/check.html`, readFileSync(join(here, 'check82.html')));
      put(`${name}/check-script.js`, readFileSync(join(here, 'check82-script.js')));
    }
    put(`${name}/${input}`, inputs[input]);
    put(`${name}/job.json`, strToU8(JSON.stringify(spec)));
  }
  writeFileSync(join(out, `${SET}.order.txt`), check82Jobs.map(([name]) => name).join('\n') + '\n');
  writeFileSync(join(out, `${SET}.sha256`), sums.join('\n') + '\n');
  console.log(`${TEMPLATE} ${createHash('sha256').update(template).digest('hex')}; ${check82Jobs.length} jobs in ${SET}`);
}
