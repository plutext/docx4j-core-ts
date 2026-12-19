// Word check 83 (CR-037 section 3.1), the portfolio's Word bridge round core-ts-missing-parts: what Word 365 does with a
// relationship to a part the package doesn't hold, for the shapes docx4j-76's round dx17-mp-w1 didn't open, and Word's
// save of every shape, dx17-mp-w1's seven included (that round opened only). And Word check 84 (CR-037 section 3.3), the
// round core-ts-missing-xml-or-binary: D10's three shapes, where WD 0.109's REQ-209 and the part registry disagree on
// whether a missing part is XML or binary. Run from the repository root after `npm run build`:
//
//   node test/missing-parts/build.mjs <an empty directory> [83 | 84]
//
// writes each probe of that check (83 if none is named; the same bytes on every build) and its staging set:
// <set>/<job>/ (job.json and the input) for each of its jobs, with the order and sha256 files. Every job is a save, no
// code: Word opens the file (the open and any dialog are recorded), then saves it as docx, PDF and UTF-8 text.
//
// Every input is built for the purpose: this file's from createPackage()'s parts and one paragraph, dx17-mp-w1's from
// docx4j's createPackage (copied unedited into dx17-mp-w1/ with docx4j-76's leave, 2 December 2026).
import { readFileSync, writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { WordprocessingMLPackage } from '../../dist/index.mjs';

const here = dirname(fileURLToPath(import.meta.url));
// a fixed time makes each probe the same on every build; fflate writes the zip's local time fields, so the time is given in local fields (11:00, the UTC midnight these were first built at in Sydney's summer time) and the bytes are the same in any time zone
const MTIME = new Date(2026, 11, 2, 11);
const MTIME_84 = new Date(2026, 11, 13, 11);

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  + ` xmlns:r="${R}"`
  + ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
  + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
  + ' xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'
  + ' xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const PG = '<w:pgSz w:code="9" w:h="16839" w:w="11907"/><w:pgMar w:bottom="1440" w:footer="708" w:gutter="0" w:header="708" w:left="1440" w:right="1440" w:top="1440"/>';
const para = (text) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** The main part: the probe's paragraph, then `blocks`; `sect` goes first in the w:sectPr (a header reference). */
const documentXml = (blocks = '', sect = '') => `${XML}<w:document ${NS}><w:body>${para('Missing part probe.')}${blocks}<w:sectPr>${sect}${PG}</w:sectPr></w:body></w:document>`;

/** An inline picture whose a:blip embeds `rId`, in a paragraph of its own. */
const picture = (rId, id = 1) => `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="952500" cy="952500"/>`
  + `<wp:docPr id="${id}" name="Picture ${id}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">`
  + `<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="missing"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}"/>`
  + '<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm>'
  + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';

/** An embedded OLE object, shown by its preview `previewId` (present), its data `rId` (the missing binary). */
const oleObject = (rId, previewId) => '<w:p><w:r><w:object w:dxaOrig="1440" w:dyaOrig="1440">'
  + '<v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:72pt;height:72pt" o:ole="">'
  + `<v:imagedata r:id="${previewId}" o:title=""/></v:shape>`
  + `<o:OLEObject Type="Embed" ProgID="Package" ShapeID="_x0000_i1025" DrawAspect="Icon" ObjectID="_1000000001" r:id="${rId}"/>`
  + '</w:object></w:r></w:p>';

/** A 1 by 1 PNG, the OLE object's preview. */
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));

const TYPES = {
  ole: 'application/vnd.openxmlformats-officedocument.oleObject',
  footnotes: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
  endnotes: 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml',
  header: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
  octet: 'application/octet-stream',
  xhtml: 'application/xhtml+xml',
  rtf: 'application/rtf',
};
const rel = (id, type, target) => `<Relationship Id="${id}" Type="${type.includes(':') ? type : `${R}/${type}`}" Target="${target}"/>`;

/**
 * Each probe: `rels` added to the main part's relationships, `defaults` and `overrides` to the content types, `blocks`
 * and `sect` to the main part, `parts` added whole. Section 1's names where the shape is one of its seven.
 */
const PROBES = {
  // the control: nothing missing
  '83-00-control': {},
  // section 1's img-null: an image relationship to Target="NULL", no content type, nothing refers to it
  '83a-img-null': { rels: [rel('rIdX', 'image', 'NULL')] },
  // the same, a picture in the body naming it
  '83b-img-null-ref': { rels: [rel('rIdX', 'image', 'NULL')], blocks: picture('rIdX') },
  // section 1.1's shape in the wild: a header's picture names an image relationship to NULL in the header's relationships
  '83c-img-null-header': {
    rels: [rel('rIdH', 'header', 'header1.xml')],
    overrides: [['/word/header1.xml', TYPES.header]],
    sect: '<w:headerReference w:type="default" r:id="rIdH"/>',
    parts: {
      'word/header1.xml': `${XML}<w:hdr ${NS}>${para('Header.')}${picture('rIdX', 2)}</w:hdr>`,
      'word/_rels/header1.xml.rels': `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rIdX', 'image', 'NULL')}</Relationships>`,
    },
  },
  // section 1's ole-bin: an OLE relationship to a binary the zip lacks, Default bin, nothing refers to it
  '83d-ole-bin': { rels: [rel('rIdX', 'oleObject', 'embeddings/oleObject9.bin')], defaults: [['bin', TYPES.ole]] },
  // the same, a w:object naming it, its preview present
  '83e-ole-ref': {
    rels: [rel('rIdX', 'oleObject', 'embeddings/oleObject9.bin'), rel('rIdP', 'image', 'media/preview.png')],
    defaults: [['bin', TYPES.ole], ['png', 'image/png']],
    blocks: oleObject('rIdX', 'rIdP'),
    parts: { 'word/media/preview.png': PNG },
  },
  // section 1's custom-bin: a relationship of no known type to a target with no content type
  '83f-custom-bin': { rels: [rel('rIdX', 'http://example.com/rel/x', 'foo.bin')] },
  // section 1.1's six: footnotes and endnotes relationships and Overrides, neither part, nothing refers to them
  '83g-notes-pair': {
    rels: [rel('rIdF', 'footnotes', 'footnotes.xml'), rel('rIdE', 'endnotes', 'endnotes.xml')],
    overrides: [['/word/footnotes.xml', TYPES.footnotes], ['/word/endnotes.xml', TYPES.endnotes]],
  },
  // section 8's backslash-named entries: every entry, then the word/ entries only (the control's parts, renamed)
  '83h-backslash-all': { backslash: () => true },
  '83i-backslash-word': { backslash: (name) => name.startsWith('word/') },
};

/** Each probe of `probes` built over `base` (createPackage()'s entries), by file name. */
function build(probes, base, mtime) {
  const out = {};
  for (const [name, p] of Object.entries(probes)) {
    const files = { ...base, 'word/document.xml': strToU8(documentXml(p.blocks, p.sect)) };
    if (p.rels) files['word/_rels/document.xml.rels'] = strToU8(strFromU8(files['word/_rels/document.xml.rels']).replace('</Relationships>', `${p.rels.join('')}</Relationships>`));
    let types = strFromU8(files['[Content_Types].xml']);
    for (const ext of p.dropDefaults ?? []) types = types.replace(new RegExp(`<Default Extension="${ext}" ContentType="[^"]*"/>`), '');
    for (const [ext, type] of p.defaults ?? []) types = types.replace('</Types>', `<Default Extension="${ext}" ContentType="${type}"/></Types>`);
    for (const [part, type] of p.overrides ?? []) types = types.replace('</Types>', `<Override PartName="${part}" ContentType="${type}"/></Types>`);
    files['[Content_Types].xml'] = strToU8(types);
    for (const [part, content] of Object.entries(p.parts ?? {})) files[part] = typeof content === 'string' ? strToU8(content) : content;
    const named = p.backslash
      ? Object.fromEntries(Object.entries(files).map(([k, v]) => [p.backslash(k) ? k.replaceAll('/', '\\') : k, v]))
      : files;
    out[`${name}.docx`] = zipSync(named, { mtime });
  }
  return out;
}

const createdBase = async () => unzipSync(await (await WordprocessingMLPackage.createPackage()).save());

/** Every probe check 83 builds, by file name. */
export async function check83Probes() {
  return build(PROBES, await createdBase(), MTIME);
}

/** dx17-mp-w1's seven missing-part probes, opened in that round, saved in this one. */
export const DX17 = ['mp-01-footnotes-rel', 'mp-02-footnotes-ref', 'mp-03-header-rel', 'mp-04-header-ref', 'mp-05-image-rel', 'mp-06-image-ref', 'mp-07-thumb'];

const save = (name, input) => [name, input, { verb: 'save', input, formats: ['docx', 'pdf', 'txt-utf8'], timeoutSeconds: 120 }];
/** The jobs, in order: this file's probes, then dx17-mp-w1's seven as `83-mp-0N`. */
export const check83Jobs = [
  ...Object.keys(PROBES).map((name) => save(name, `${name}.docx`)),
  ...DX17.map((name) => save(`83-${name.slice(0, 5)}`, `${name}.docx`)),
];

// ------------------------------------------------------------------ check 84 (CR-037 section 3.3, D10)

/** A paragraph whose run ends with a footnote reference to note 1. */
const footnoteRef = '<w:p><w:r><w:t xml:space="preserve">Note.</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>';
/** A header part holding one paragraph. */
const HEADER = `${XML}<w:hdr ${NS}>${para('Header.')}</w:hdr>`;
const headerRef = '<w:headerReference w:type="default" r:id="rIdX"/>';

/**
 * D10's three shapes, each missing part's twin supplied in `supplied` (section 3.3: with it, each loads here with no
 * warning, so a repair Word offers is the missing part's). 84b is 84a with its part present.
 */
const PROBES_84 = {
  '84-00-control': {},
  // shape 1: a relationship type ISO gives to an XML part, its name's content type not XML (the registry: binary)
  '84a-header-bin-ref': { rels: [rel('rIdX', 'header', 'header1.bin')], defaults: [['bin', TYPES.octet]], sect: headerRef, supplied: { 'word/header1.bin': HEADER } },
  '84b-header-bin-present': { rels: [rel('rIdX', 'header', 'header1.bin')], defaults: [['bin', TYPES.octet]], sect: headerRef, parts: { 'word/header1.bin': HEADER } },
  // shape 1, the name with no content type at all
  '84c-header-none-ref': { rels: [rel('rIdX', 'header', 'header1')], sect: headerRef, supplied: { 'word/header1': HEADER } },
  '84d-footnotes-bin-ref': {
    rels: [rel('rIdX', 'footnotes', 'footnotes.bin')], defaults: [['bin', TYPES.octet]], blocks: footnoteRef,
    supplied: { 'word/footnotes.bin': `${XML}<w:footnotes ${NS}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>`
      + `<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1">${para('Footnote.')}</w:footnote></w:footnotes>` },
  },
  // shape 2: an altChunk relationship (the registry decides by its type: binary) whose content type is XML
  '84e-chunk-xhtml-ref': {
    rels: [rel('rIdX', 'aFChunk', 'chunk.xhtml')], overrides: [['/word/chunk.xhtml', TYPES.xhtml]], blocks: '<w:altChunk r:id="rIdX"/>',
    supplied: { 'word/chunk.xhtml': '<html xmlns="http://www.w3.org/1999/xhtml"><body><p>Chunk.</p></body></html>' },
  },
  '84f-chunk-xhtml': { rels: [rel('rIdX', 'aFChunk', 'chunk.xhtml')], overrides: [['/word/chunk.xhtml', TYPES.xhtml]] },
  // shape 2's binary twin: the same relationship, an RTF chunk
  '84g-chunk-rtf-ref': {
    rels: [rel('rIdX', 'aFChunk', 'chunk.rtf')], defaults: [['rtf', TYPES.rtf]], blocks: '<w:altChunk r:id="rIdX"/>',
    supplied: { 'word/chunk.rtf': '{\\rtf1\\ansi Chunk.\\par}' },
  },
  // shape 3: a relationship type ISO doesn't give to an XML part, a name ending .xml, no content type (the registry: XML)
  '84h-custom-xml-none': { rels: [rel('rIdX', 'http://example.com/rel/x', 'custom.xml')], dropDefaults: ['xml'] },
  // shape 3's XML twin: the same, under the Default xml application/xml (both rules: XML); 83f is its binary twin
  '84i-custom-xml-default': { rels: [rel('rIdX', 'http://example.com/rel/x', 'custom.xml')] },
};

/** Every probe check 84 builds, by file name; with `supplied`, each with its missing part given (section 3.3's check). */
export async function check84Probes({ supplied = false } = {}) {
  const probes = supplied
    ? Object.fromEntries(Object.entries(PROBES_84).map(([name, p]) => [name, { ...p, parts: { ...p.parts, ...p.supplied } }]))
    : PROBES_84;
  return build(probes, await createdBase(), MTIME_84);
}

/** Check 84's jobs, in order. */
export const check84Jobs = Object.keys(PROBES_84).map((name) => save(name, `${name}.docx`));

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const out = process.argv[2];
  const check = process.argv[3] ?? '83';
  if (!out || !existsSync(out) || readdirSync(out).length > 0 || !['83', '84'].includes(check)) {
    console.error('usage: node test/missing-parts/build.mjs <an empty directory> [83 | 84]');
    process.exit(1);
  }
  const set = check === '83' ? 'core-ts-missing-parts' : 'core-ts-missing-xml-or-binary';
  const jobs = check === '83' ? check83Jobs : check84Jobs;
  const probes = check === '83' ? await check83Probes() : await check84Probes();
  const inputs = { ...probes };
  if (check === '83') for (const name of DX17) inputs[`${name}.docx`] = readFileSync(join(here, 'dx17-mp-w1', `${name}.docx`));
  const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
  for (const [name, bytes] of Object.entries(probes)) writeFileSync(join(out, name), bytes);
  const sums = [];
  const put = (rel, bytes) => {
    mkdirSync(dirname(join(out, set, rel)), { recursive: true });
    writeFileSync(join(out, set, rel), bytes);
    sums.push(`${sha256(bytes)}  ${set}/${rel}`);
  };
  for (const [name, input, spec] of jobs) {
    put(`${name}/${input}`, inputs[input]);
    put(`${name}/job.json`, strToU8(JSON.stringify(spec)));
  }
  writeFileSync(join(out, `${set}.order.txt`), jobs.map(([name]) => name).join('\n') + '\n');
  writeFileSync(join(out, `${set}.sha256`), sums.join('\n') + '\n');
  for (const [name, bytes] of Object.entries(probes)) console.log(`${name} ${sha256(bytes)}`);
  console.log(`${jobs.length} jobs in ${set}`);
}
