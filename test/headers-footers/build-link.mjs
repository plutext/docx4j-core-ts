// CR-002 section 71's round, core-ts-header-link: what Word 365 does when a header is unlinked from the previous section, or
// linked to it again (Link to Previous), which Office JS can't do or tell. Measured by a trusted script (`header-link`, the
// bridge's `script` verb) driving Word's object model. The spec the script is written to is link/README.md.
//
//   node test/headers-footers/build-link.mjs test/table-shading/base/shd1-style-forms-word365.docx <an empty directory>
//
// The base is build.mjs's (Word 365's own save, compatibility mode 15): its document.xml is replaced and headers and footers
// added, every other part kept as Word wrote it. Writes core-ts-header-link/hl01/ (job.json and the inputs), the order and the
// sha256 files, the same bytes in any time zone. Purpose-built throughout: no corpus document.
import { readFileSync, writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const [base, out] = process.argv.slice(2);
if (!base || !out || !existsSync(out) || readdirSync(out).length > 0) {
  console.error('usage: node test/headers-footers/build-link.mjs <base.docx> <an empty directory>');
  process.exit(1);
}
const SET = 'core-ts-header-link';
const JOB = 'hl01';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const baseParts = unzipSync(readFileSync(base));
const baseDocument = strFromU8(baseParts['word/document.xml']);
const ROOT = baseDocument.match(/^[\s\S]*?<w:document\b[^>]*>/)[0];
const PAGE = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/><w:cols w:space="708"/><w:docGrid w:linePitch="360"/>';
if (/<w:(?:header|footer)Reference\b/.test(baseDocument) || /evenAndOddHeaders/.test(strFromU8(baseParts['word/settings.xml']))) throw new Error('the base has headers of its own');

const para = (text, pPr = '', attrs = '') => `<w:p${attrs}>${pPr}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

// ------------------------------------------------------------------ the header with everything in it

// A 2 by 2 pixel PNG, red.
const PNG = Uint8Array.from(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEElEQVR4nGP4z8AARAwQCgAf7gP9i18U1AAAAABJRU5ErkJggg==', 'base64'));
const PICTURE = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">'
  + '<wp:extent cx="190500" cy="190500"/><wp:docPr id="7" name="Picture 7"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
  + '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
  + '<pic:nvPicPr><pic:cNvPr id="7" name="red.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
  + '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="190500" cy="190500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const CELL = (text) => `<w:tc><w:tcPr><w:tcW w:w="4513" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
/** What a copy has to carry or renumber: ids of every kind, relationships, a field, a table, direct formatting, a tracked insertion. */
const RICH = para('RICH one', '<w:pPr><w:jc w:val="center"/><w:rPr><w:b/></w:rPr></w:pPr>', ' w14:paraId="11AA0001" w14:textId="77777777"')
  + '<w:p w14:paraId="11AA0002" w14:textId="77777777"><w:bookmarkStart w:id="41" w:name="RichMark"/><w:r><w:t xml:space="preserve">marked </w:t></w:r><w:bookmarkEnd w:id="41"/>'
  + '<w:hyperlink r:id="rIdLink"><w:r><w:t xml:space="preserve">link </w:t></w:r></w:hyperlink>'
  + '<w:r><w:t xml:space="preserve">page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>' + PICTURE + '</w:p>'
  + '<w:sdt><w:sdtPr><w:tag w:val="RichControl"/><w:id w:val="515151"/></w:sdtPr><w:sdtContent>' + para('in a control') + '</w:sdtContent></w:sdt>'
  + `<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4513"/><w:gridCol w:w="4513"/></w:tblGrid><w:tr>${CELL('left')}${CELL('right')}</w:tr></w:tbl>`
  + '<w:p w14:paraId="11AA0003" w14:textId="77777777"><w:ins w:id="42" w:author="Author B" w:date="2026-12-01T09:00:00Z"><w:r><w:t>tracked</w:t></w:r></w:ins></w:p>';
const RICH_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + `<Relationship Id="rIdImage" Type="${R}/image" Target="media/red.png"/>`
  + `<Relationship Id="rIdLink" Type="${R}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`;

// ------------------------------------------------------------------ the templates

/**
 * `sections`, each { titlePg, refs }, refs a list of [kind, type, text], kind 'header' or 'footer', type 'default', 'first' or
 * 'even', text 'RICH' for the header above; `even` for w:evenAndOddHeaders. Each reference has a part of its own. Section n's two
 * paragraphs are "Sn first" and "Sn last", the second holding its break.
 */
function template(sections, { even = false } = {}) {
  const parts = { ...baseParts };
  let n = 0;
  let rels = '';
  let types = '';
  let body = '';
  sections.forEach(({ titlePg = false, refs = [] }, i) => {
    const references = refs.map(([kind, type, words]) => {
      const file = `${kind}${++n}.xml`;
      const local = kind === 'header' ? 'hdr' : 'ftr';
      const rich = words === 'RICH';
      parts[`word/${file}`] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:${local} xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="${W14}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14">${rich ? RICH : para(words)}</w:${local}>`);
      if (rich) {
        parts[`word/_rels/${file}.rels`] = strToU8(RICH_RELS);
        parts['word/media/red.png'] = PNG;
      }
      rels += `<Relationship Id="rIdHF${n}" Type="${R}/${kind}" Target="${file}"/>`;
      types += `<Override PartName="/word/${file}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
      return `<w:${kind}Reference w:type="${type}" r:id="rIdHF${n}"/>`;
    }).join('');
    const sectPr = `<w:sectPr>${references}${titlePg ? PAGE.replace('<w:docGrid', '<w:titlePg/><w:docGrid') : PAGE}</w:sectPr>`;
    const last = i === sections.length - 1;
    body += para(`S${i + 1} first`) + para(`S${i + 1} last`, last ? '' : `<w:pPr>${sectPr}</w:pPr>`) + (last ? sectPr : '');
  });
  const edit = (name, fn) => {
    const before = strFromU8(parts[name]);
    const after = fn(before);
    if (after === before) throw new Error(`${name} not changed`);
    parts[name] = strToU8(after);
  };
  parts['word/document.xml'] = strToU8(`${ROOT}<w:body>${body}</w:body></w:document>`);
  if (n > 0) edit('word/_rels/document.xml.rels', (s) => s.replace('</Relationships>', `${rels}</Relationships>`));
  if (n > 0) edit('[Content_Types].xml', (s) => s.replace('</Types>', `${types}</Types>`));
  if (parts['word/media/red.png'] && !/Extension="png"/.test(strFromU8(parts['[Content_Types].xml']))) {
    edit('[Content_Types].xml', (s) => s.replace(/(<Types\b[^>]*>)/, '$1<Default Extension="png" ContentType="image/png"/>'));
  }
  // CT_Settings' order: w:evenAndOddHeaders comes after w:defaultTabStop and before w:characterSpacingControl
  if (even) edit('word/settings.xml', (s) => s.replace('<w:characterSpacingControl', '<w:evenAndOddHeaders/><w:characterSpacingControl'));
  return zipSync(parts, { level: 6, mtime: new Date(2026, 11, 29) });
}

const six = (tag) => ['header', 'footer'].flatMap((kind) => ['default', 'first', 'even'].map((type) => [kind, type, `${tag} ${kind} ${type}`]));
const TEMPLATES = {
  // three sections, the first with a header and a footer, the others inheriting
  'link-three.docx': template([{ refs: [['header', 'default', 'S1 header'], ['footer', 'default', 'S1 footer']] }, {}, {}]),
  // two sections, none with a header or footer
  'link-none.docx': template([{}, {}]),
  // two sections, the first with all six and both switches on in both sections, the second inheriting
  'link-six.docx': template([{ titlePg: true, refs: six('S1') }, { titlePg: true }], { even: true }),
  // two sections, the first with the header that has everything in it, the second inheriting
  'link-rich.docx': template([{ refs: [['header', 'default', 'RICH']] }, {}]),
  // three sections, the second with a header of its own that the third shows
  'link-own.docx': template([{ refs: [['header', 'default', 'S1 header']] }, { refs: [['header', 'default', 'S2 header']] }, {}]),
};

// ------------------------------------------------------------------ the job

const sums = [];
const sha = (bytes) => createHash('sha256').update(bytes).digest('hex');
const put = (rel, bytes) => {
  const path = join(out, SET, rel);
  mkdirSync(join(path, '..'), { recursive: true });
  writeFileSync(path, bytes);
  sums.push(`${sha(bytes)}  ${SET}/${rel}`);
};
for (const [name, bytes] of Object.entries(TEMPLATES)) {
  put(`${JOB}/${name}`, bytes);
  console.log(`${name} ${sha(bytes)}`);
}
put(`${JOB}/job.json`, strToU8(JSON.stringify({ verb: 'script', script: 'header-link', args: {}, timeoutSeconds: 900 })));
writeFileSync(join(out, `${SET}.order.txt`), `${JOB}\n`);
writeFileSync(join(out, `${SET}.sha256`), sums.join('\n') + '\n');
console.log(`${Object.keys(TEMPLATES).length} inputs in ${SET}/${JOB}`);
