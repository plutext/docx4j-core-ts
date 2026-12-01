// CR-036 section 5.4: docx4j's InspectResolverTest (99112e16c, CR-050 phase 6) mirrored. The inspector reads a run's, a
// paragraph mark's and a paragraph's properties through the package's PropertyResolver, as the text model does: the
// toggle properties of ECMA-376-1 17.7.3 combine across the style levels, a table style's conditional formats reach the
// cell they apply to, and a theme colour is the colour Word draws. Each test fails on phase 2's layered reading.
import test from 'node:test';
import assert from 'node:assert/strict';
import { WordprocessingMLPackage, Inspect, Texts, TextOptions, unmarshalString } from '../dist/index.mjs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NS = ` xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
const encode = (s) => new TextEncoder().encode(s);

/** A package built in the test (docx4j InspectTest's Doc): the body, then styles added to the styles part. */
class Doc {
  body = '';

  p(content) {
    this.body += `<w:p>${content}</w:p>`;
    return this;
  }

  async done() {
    const pkg = await WordprocessingMLPackage.createPackage();
    pkg.getMainDocumentPart().setBytes(encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document${NS}><w:body>${this.body}<w:sectPr/></w:body></w:document>`));
    return pkg;
  }
}

const r = (rPr, text) => `<w:r>${rPr === '' ? '' : `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;

async function style(pkg, type, id, body) {
  const styles = await pkg.getMainDocumentPart().styleDefinitionsPart.getContents();
  const el = await unmarshalString(`<w:style${NS} w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/>${body}</w:style>`);
  styles.style.push(el.value ?? el);
  // a style added to the tree, not through pkg.styles: the resolver is built again over it
  await pkg.refresh();
}

const excerpts = (i, kind) => i.findings.filter((f) => f.kind === kind).map((f) => f.excerpt);

test("core-ts's probe: a paragraph style's and a character style's w:vanish cancel, the run shown and not reported hidden (docx4j InspectResolverTest)", async () => {
  const d = new Doc();
  d.p(`<w:pPr><w:pStyle w:val="HidP"/></w:pPr>${r('<w:rStyle w:val="HidC"/>', 'TOGGLED_BACK_ON')}`);
  d.p(r('', 'VISIBLE'));
  d.p(`<w:pPr><w:pStyle w:val="HidP"/></w:pPr>${r('', 'WHOLLY_HIDDEN')}`);
  d.p(`<w:pPr><w:pStyle w:val="HidP"/><w:rPr><w:rStyle w:val="HidC"/></w:rPr></w:pPr>${r('', 'MARK_SHOWN')}`);
  const pkg = await d.done();
  await style(pkg, 'paragraph', 'HidP', '<w:rPr><w:vanish/></w:rPr>');
  await style(pkg, 'character', 'HidC', '<w:rPr><w:vanish/></w:rPr>');

  const text = await Texts.plainText(pkg, TextOptions.of({}));
  assert.ok(text.includes('TOGGLED_BACK_ON'), text);
  assert.ok(text.includes('VISIBLE'), text);
  assert.ok(!text.includes('WHOLLY_HIDDEN'), text);
  assert.ok(!text.includes('MARK_SHOWN'), text);

  const i = await Inspect.of(pkg);
  assert.deepEqual(excerpts(i, 'text.hidden'), ['MARK_SHOWN']);
  assert.deepEqual(excerpts(i, 'paragraph.hidden'), ['WHOLLY_HIDDEN']);
  // what the inspector says is left out of the default plain text is not in it (REQ-905's membership)
  for (const f of i.findings) {
    if (f.isIn(TextOptions.of({}), 'plain')) continue;
    if (f.excerpt === '') continue;
    assert.ok(!text.includes(f.excerpt), `${f.kind} ${f.excerpt}`);
  }
});

test('w:strike toggles across the style levels, w:dstrike does not (docx4j InspectResolverTest)', async () => {
  const d = new Doc();
  d.p(`<w:pPr><w:pStyle w:val="StruckP"/></w:pPr>${r('<w:rStyle w:val="StruckC"/>', '1.316')}${r('', '1.335')}`);
  d.p(`<w:pPr><w:pStyle w:val="DStruckP"/></w:pPr>${r('<w:rStyle w:val="DStruckC"/>', '2.316')}${r('', '2.335')}`);
  const pkg = await d.done();
  await style(pkg, 'paragraph', 'StruckP', '<w:rPr><w:strike/></w:rPr>');
  await style(pkg, 'character', 'StruckC', '<w:rPr><w:strike/></w:rPr>');
  await style(pkg, 'paragraph', 'DStruckP', '<w:rPr><w:dstrike/></w:rPr>');
  await style(pkg, 'character', 'DStruckC', '<w:rPr><w:dstrike/></w:rPr>');
  assert.deepEqual(excerpts(await Inspect.of(pkg), 'text.formatting_join'), ['1.3161.335']);
});

test("a table style's conditional format is the cell's background, and its run colour the header's (docx4j InspectResolverTest)", async () => {
  const d = new Doc();
  const look = '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>';
  const table = (styleId, header, body) => `<w:tbl><w:tblPr><w:tblStyle w:val="${styleId}"/>${look}</w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>`
    + `<w:tr><w:tc><w:p>${header}</w:p></w:tc></w:tr><w:tr><w:tc><w:p>${body}</w:p></w:tc></w:tr></w:tbl>`;
  d.body += table('DarkHeader', r('<w:color w:val="000000"/>', 'HEADER_DARK'), r('<w:color w:val="000000"/>', 'BODY_PLAIN'));
  d.body += table('InkHeader', r('', 'HEADER_INK'), r('', 'BODY_INK'));
  d.p(r('', 'AFTER'));
  const pkg = await d.done();
  await style(pkg, 'table', 'DarkHeader', '<w:tblPr/><w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="000000"/></w:tcPr></w:tblStylePr>');
  // a dark grey fill for every cell, and the header's text in the same grey
  await style(pkg, 'table', 'InkHeader', '<w:tblPr/><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="202020"/></w:tcPr>'
    + '<w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="202020"/></w:rPr></w:tblStylePr>');
  assert.deepEqual(excerpts(await Inspect.of(pkg), 'text.near_background'), ['HEADER_DARK', 'HEADER_INK']);
});

test('a theme colour is the colour drawn, not the value written beside it (docx4j InspectResolverTest)', async () => {
  const d = new Doc();
  d.p(r('<w:color w:val="000000" w:themeColor="background1"/>', 'THEME_WHITE'));
  d.p(r('<w:color w:val="FFFFFF"/><w:shd w:val="clear" w:color="auto" w:fill="000000" w:themeFill="background1"/>', 'THEME_FILL'));
  d.p(r('<w:color w:val="FFFFFF" w:themeColor="text1"/>', 'THEME_BLACK'));
  assert.deepEqual(excerpts(await Inspect.of(await d.done()), 'text.near_background'), ['THEME_WHITE', 'THEME_FILL']);
});
