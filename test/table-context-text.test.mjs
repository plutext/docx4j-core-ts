// CR-012 section 32: docx4j's TableContextTextTest (99112e16c, CR-050 phase 6) mirrored. The text model reads a table
// cell's run properties in the cell's table context (Jason, 2026-12-01: "pass the cell context"): the table style's own
// run properties and its conditional formats, toggles combined with the paragraph style's (ECMA-376-1 17.7.3), as the
// PropertyResolver resolves them for the content API. Before, the text model passed no table context, so a table style's
// run properties played no part in what it printed.
import test from 'node:test';
import assert from 'node:assert/strict';
import { zipSync, strToU8 } from 'fflate';
import { WordprocessingMLPackage, Texts, PlainText, TextOptions } from '../dist/index.mjs';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  + ' xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

/** A package of a main part and a styles part holding Normal and these styles (docx4j's MiniDocx). */
async function doc(styles, tblStyle, rows) {
  const body = '<w:p><w:r><w:t>BEFORE</w:t></w:r></w:p>'
    + `<w:tbl><w:tblPr><w:tblStyle w:val="${tblStyle}"/><w:tblW w:w="0" w:type="auto"/>`
    + '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>'
    + `<w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`
    + '<w:p><w:r><w:t>AFTER</w:t></w:r></w:p>';
  const zip = zipSync({
    '[Content_Types].xml': strToU8(`${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'),
    '_rels/.rels': strToU8(`${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'),
    'word/_rels/document.xml.rels': strToU8(`${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
      + '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'),
    'word/document.xml': strToU8(`${XML}<w:document ${NS}><w:body>${body}</w:body></w:document>`),
    'word/styles.xml': strToU8(`${XML}<w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>${styles}</w:styles>`),
  });
  return WordprocessingMLPackage.load(zip);
}

const row = (text) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr>`;
const text = async (pkg) => PlainText.of(await Texts.of(pkg, TextOptions.of({})));

test("a table style's header row format hides its text: the header row's text is not printed (docx4j TableContextTextTest)", async () => {
  const pkg = await doc('<w:style w:type="table" w:styleId="HideHead"><w:name w:val="HideHead"/>'
    + '<w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>', 'HideHead', row('HEADTEXT') + row('BODYTEXT'));
  const t = await text(pkg);
  assert.ok(t.includes('BODYTEXT'), t);
  assert.ok(!t.includes('HEADTEXT'), t);
  assert.ok(t.includes('BEFORE') && t.includes('AFTER'), t);
});

test("a table style's caps: the cell's text printed in capitals, as Word shows it, WD REQ-607 (docx4j TableContextTextTest)", async () => {
  const pkg = await doc('<w:style w:type="table" w:styleId="Caps"><w:name w:val="Caps"/><w:rPr><w:caps/></w:rPr></w:style>', 'Caps', row('lower'));
  const t = await text(pkg);
  assert.ok(t.includes('LOWER'), t);
  assert.ok(!t.includes('lower'), t);
});

test("w:vanish is a toggle: the table style's and the paragraph style's cancel, and the text shows (docx4j TableContextTextTest)", async () => {
  const pkg = await doc('<w:style w:type="table" w:styleId="Hid"><w:name w:val="Hid"/><w:rPr><w:vanish/></w:rPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="HidP"><w:name w:val="HidP"/><w:rPr><w:vanish/></w:rPr></w:style>',
  'Hid', '<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>'
    + '<w:p><w:pPr><w:pStyle w:val="HidP"/></w:pPr><w:r><w:t>BOTHSTYLES</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>TABLEONLY</w:t></w:r></w:p></w:tc></w:tr>');
  const t = await text(pkg);
  assert.ok(t.includes('BOTHSTYLES'), t);
  assert.ok(!t.includes('TABLEONLY'), t);
});

test("a text box in a cell is a story of its own: the table style doesn't reach its text (docx4j TableContextTextTest)", async () => {
  // its anchoring run is made visible directly, since a hidden anchor hides the box
  const pkg = await doc('<w:style w:type="table" w:styleId="Hid"><w:name w:val="Hid"/><w:rPr><w:vanish/></w:rPr></w:style>',
    'Hid', '<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>INCELL</w:t></w:r>'
    + '<w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:pict><v:shape style="width:100pt;height:50pt"><v:textbox><w:txbxContent>'
    + '<w:p><w:r><w:t>INBOX</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p></w:tc></w:tr>');
  const t = await text(pkg);
  assert.ok(!t.includes('INCELL'), t);
  assert.ok(t.includes('INBOX'), t);
});
