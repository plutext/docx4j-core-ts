// CR-038 D14's round, core-ts-table-split: what Word writes when it splits a table in two (Layout, Split Table), which
// Office JS can't do, measured by a trusted script (`table-split`, the bridge's `script` verb) driving Word's object model.
// The spec the script is written to is split/README.md. Jason, 2026-12-22: "order the VBA job".
//
//   node test/touching-tables/build-split.mjs <an empty directory>
//
// writes the job's inputs by their fixed names (the templates the same bytes on every build; Word's saves from phase 0
// and docx4j's gold-w19 probe copied as they are) and the staging set: core-ts-table-split/ts01/ (job.json and the
// inputs), with the order and sha256 files.
import { readFileSync, writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { WordprocessingMLPackage } from '../../dist/index.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const SET = 'core-ts-table-split';
const JOB = 'ts01';
// fflate writes the zip's local time fields, so the time is given in local fields and the bytes are the same in any zone
const MTIME = new Date(2026, 11, 22, 11);

// ------------------------------------------------------------------ the templates

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const BORDERS = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((e) => `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join('') + '</w:tblBorders>';
const LOOK = '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>';
const run = (text, rPr = '') => `<w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (text) => (text ? `<w:p>${run(text)}</w:p>` : '<w:p/>');
/**
 * A cell's paragraph in the style CellText. Row 3's (`marked`) also has its own alignment, a bold mark and a blue run, so
 * a split before row 3 shows whether the paragraph Word puts between takes the row's first paragraph's properties.
 */
const cellPara = (text, marked) => marked
  ? `<w:p><w:pPr><w:pStyle w:val="CellText"/><w:jc w:val="center"/><w:rPr><w:b/></w:rPr></w:pPr>${run(text, '<w:rPr><w:color w:val="0070C0"/></w:rPr>')}</w:p>`
  : `<w:p><w:pPr><w:pStyle w:val="CellText"/></w:pPr>${run(text)}</w:p>`;
const tc = (content, w, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc>`;
/** Row r (1-based) of two 4513-twip cells, R<r>C1 and R<r>C2, with `trPr` and, in place of a cell, `cells`' own. */
const row = (r, trPr = '', cells = null) => `<w:tr>${trPr}${cells ?? [1, 2].map((c) => tc(cellPara(`R${r}C${c}`, r === 3), 4513)).join('')}</w:tr>`;
const GRID2 = '<w:tblGrid><w:gridCol w:w="4513"/><w:gridCol w:w="4513"/></w:tblGrid>';
/** The table style SplitGrid on, 9026 twips fixed, tblLook 04A0, two columns; `extra` goes after the style in w:tblPr. */
const tblPr = (extra = '') => `<w:tblPr><w:tblStyle w:val="SplitGrid"/>${extra}<w:tblW w:w="9026" w:type="dxa"/><w:tblLayout w:type="fixed"/>${LOOK}</w:tblPr>`;
const table = (rows, extra = '', grid = GRID2) => `<w:tbl>${tblPr(extra)}${grid}${rows.join('')}</w:tbl>`;
const four = (trPr = () => '') => [1, 2, 3, 4].map((r) => row(r, trPr(r)));

/** SplitGrid: single borders, its first row bold on grey (the look's firstRow); CellText: no space after, 10 pt. */
const STYLES = '<w:style w:type="table" w:styleId="SplitGrid"><w:name w:val="Split Grid"/><w:basedOn w:val="TableNormal"/>'
  + `<w:tblPr>${BORDERS}</w:tblPr>`
  + '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:bCs/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/></w:tcPr></w:tblStylePr>'
  + '</w:style>'
  + '<w:style w:type="paragraph" w:customStyle="1" w:styleId="CellText"><w:name w:val="Cell Text"/><w:basedOn w:val="Normal"/><w:qFormat/>'
  + '<w:pPr><w:spacing w:after="0"/></w:pPr><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>';

const PG = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>';
const documentOf = (blocks) => `${XML}<w:document xmlns:w="${W}"><w:body>${blocks}<w:sectPr>${PG}</w:sectPr></w:body></w:document>`;
const ABOVE = para('Above the table.');
const BELOW = para('Below the table.');

/** A table of three columns, 3000, 3000 and 3026 twips: rows 1 and 2 use all three, rows 3 and 4 the first two only. */
const GRID3 = '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3026"/></w:tblGrid>';
const gridTable = () => table([1, 2, 3, 4].map((r) => (r <= 2
  ? row(r, '', [1, 2, 3].map((c) => tc(cellPara(`R${r}C${c}`, false), c === 3 ? 3026 : 3000)).join(''))
  : row(r, '<w:trPr><w:gridAfter w:val="1"/><w:wAfter w:w="3026" w:type="dxa"/></w:trPr>',
    [1, 2].map((c) => tc(cellPara(`R${r}C${c}`, r === 3), 3000)).join('')))), '', GRID3);

/** Column 1 merged down rows 2 and 3 (its text M in row 2), so a split before row 3 falls inside the merge. */
const vmergeTable = () => table([1, 2, 3, 4].map((r) => (r === 2 || r === 3
  ? row(r, '', tc(r === 2 ? cellPara('M', false) : '<w:p/>', 4513, `<w:vMerge${r === 2 ? ' w:val="restart"' : ''}/>`)
    + tc(cellPara(`R${r}C2`, r === 3), 4513))
  : row(r))));

/** The table floating: w:tblpPr, anchored to the text, 200 twips down. */
const FLOAT = '<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:tblpY="200"/>';

/** A one-row outer table whose first cell holds the table being split (N), as the other templates' table. */
const nestedOuter = () => '<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/>' + BORDERS + '<w:tblLayout w:type="fixed"/>' + LOOK + '</w:tblPr>'
  + GRID2 + '<w:tr>'
  + tc(para('O1') + table(four()).replace(/w:w="9026"/, 'w:w="4300"').replace(/4513/g, '2150') + para(''), 4513)
  + tc(para('O2'), 4513) + '</w:tr></w:tbl>';

const sdt = (blocks) => `<w:sdt><w:sdtPr><w:id w:val="51"/><w:tag w:val="C51"/></w:sdtPr><w:sdtContent>${blocks}</w:sdtContent></w:sdt>`;

/** Each template: its fixed name, and its main part's blocks. */
const TEMPLATES = {
  'split-plain.docx': ABOVE + table(four()) + BELOW,
  'split-header.docx': ABOVE + table([1, 2, 3, 4, 5].map((r) => row(r, r === 1 ? '<w:trPr><w:tblHeader/></w:trPr>' : ''))) + BELOW,
  'split-grid.docx': ABOVE + gridTable() + BELOW,
  'split-vmerge.docx': ABOVE + vmergeTable() + BELOW,
  'split-float.docx': ABOVE + table(four(), FLOAT) + BELOW,
  'split-nested.docx': ABOVE + nestedOuter() + BELOW,
  'split-sdt.docx': ABOVE + sdt(table(four())) + BELOW,
};

/** The inputs copied as they are: Word's saves of phase 0's joined pairs, and docx4j's touching pair as it writes it. */
const COPIED = {
  'joined-borders.docx': 'results/tt-r-borders.touching-tables-borders.word.docx',
  'joined-look.docx': 'results/tt-r-look.touching-tables-look.word.docx',
  'joined-grid-shift.docx': 'results/tt-r-grid-shift.touching-tables-grid-shift.word.docx',
  'touching-same.docx': 'gold-w19/touching-tables-same.docx',
};

let base;
/** A template's bytes: createPackage()'s parts, its main part the blocks, its styles part with SplitGrid and CellText. */
export async function templateOf(name) {
  base ??= unzipSync(await (await WordprocessingMLPackage.createPackage()).save());
  const files = { ...base, 'word/document.xml': strToU8(documentOf(TEMPLATES[name])) };
  files['word/styles.xml'] = strToU8(strFromU8(base['word/styles.xml']).replace('</w:styles>', `${STYLES}</w:styles>`));
  return zipSync(files, { mtime: MTIME });
}

/** An input's bytes by its fixed name. */
export async function inputOf(name) {
  return TEMPLATES[name] ? templateOf(name) : new Uint8Array(readFileSync(join(here, COPIED[name])));
}

export const INPUTS = [...Object.keys(TEMPLATES), ...Object.keys(COPIED)];

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const out = process.argv[2];
  if (!out || !existsSync(out) || readdirSync(out).length > 0) {
    console.error('usage: node test/touching-tables/build-split.mjs <an empty directory>');
    process.exit(1);
  }
  const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
  const sums = [];
  const put = (rel, bytes) => {
    mkdirSync(dirname(join(out, SET, rel)), { recursive: true });
    writeFileSync(join(out, SET, rel), bytes);
    sums.push(`${sha256(bytes)}  ${SET}/${rel}`);
  };
  for (const name of INPUTS) {
    const bytes = await inputOf(name);
    put(`${JOB}/${name}`, bytes);
    console.log(`${name} ${sha256(bytes)}`);
  }
  put(`${JOB}/job.json`, strToU8(JSON.stringify({ verb: 'script', script: 'table-split', args: {}, timeoutSeconds: 900 })));
  writeFileSync(join(out, `${SET}.order.txt`), `${JOB}\n`);
  writeFileSync(join(out, `${SET}.sha256`), sums.join('\n') + '\n');
  console.log(`${INPUTS.length} inputs in ${SET}/${JOB}`);
}
