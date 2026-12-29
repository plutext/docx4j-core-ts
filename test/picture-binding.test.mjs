// CR-005 section 9: picture bindings. (a) Word's picture content control, w:sdtPr/w:picture with a
// w:dataBinding; (b) od:Handler=picture on a rich text control's tag, bound through its od:xpath
// entry, with and without a width parameter. The node holds base64 image data.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { WordprocessingMLPackage, addImage, addImagePart, base64Decode, base64Encode, find, imageInfoOf, pictureWidthOf, tagParamsOf } from '../dist/index.mjs';
import { pngOf, bytesEqual, fixture } from './helpers.mjs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const EMU_PER_POINT = 12700;
/** 4 x 3 px at 96 dpi: 38100 x 28575 EMU. */
const SMALL = pngOf(4, 3, [255, 0, 0]);
/** The bound image, 6 x 3 px: 57150 x 28575 EMU. */
const BLUE = pngOf(6, 3, [0, 0, 255]);
/** 400 x 3 px: 3810000 x 28575 EMU, 6000 twips wide. */
const WIDE = pngOf(400, 3, [0, 128, 0]);
/** An SVG document, which has no pixel size. */
const SVG = Buffer.from('<?xml version="1.0"?>\n<!-- a mark -->\n<svg xmlns="http://www.w3.org/2000/svg" width="40" height="30"><rect width="40" height="30" fill="blue"/></svg>').toString('base64');

/** A paragraph holding a floating picture (wp:anchor), as Word writes one, over an image relationship. */
function anchoredParagraphXml(relId, cx, cy, id) {
  return `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
    + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>914400</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>`
    + `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="${id}" name="Floating picture"/>`
    + `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>`
    + `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Floating picture"/><pic:cNvPicPr/></pic:nvPicPr>`
    + `<pic:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`
    + `</wp:anchor></w:drawing></w:r></w:p>`;
}

/** A new document with a data part holding the images and an XPaths part with entries x1 (blue), x2 (wide), x3 (empty), x4 (not an image). */
async function document() {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = await pkg.getBody();
  const data = pkg.customXmlParts.add(`<data><logo>${BLUE}</logo><wide>${WIDE}</wide><empty></empty><text>not an image</text><svg>${SVG}</svg></data>`);
  const entry = (id, xpath) => `<xpath id="${id}"><dataBinding storeItemID="${data.id}" xpath="${xpath}" prefixMappings=""/></xpath>`;
  pkg.customXmlParts.add(`<xpaths xmlns="http://opendope.org/xpaths">${entry('x1', '/data/logo')}${entry('x2', '/data/wide')}${entry('x3', '/data/empty')}${entry('x4', '/data/text')}${entry('x5', '/data/svg')}</xpaths>`);
  await pkg.customXmlParts.load();
  return { pkg, body, data };
}

const imageParts = (pkg) => [...pkg.parts.values()].filter((p) => p.partName.name.startsWith('/word/media/')).map((p) => p.partName.name).sort();

async function bytesOfBlip(pkg, control) {
  const xml = await control.getXml();
  const relId = /r:embed="(rId\d+)"/.exec(xml)[1];
  const part = pkg.getMainDocumentPart().relationshipsPart.getPart(relId);
  return part.getBytes();
}

test('the tag\'s width parameter is read: absent keeps the drawing, auto and N scale a new one', () => {
  assert.deepEqual(pictureWidthOf(tagParamsOf('od:xpath=x1&od:Handler=picture')), { kind: 'keep' });
  assert.deepEqual(pictureWidthOf(tagParamsOf('od:xpath=x1&od:Handler=picture&width=auto')), { kind: 'auto' });
  assert.deepEqual(pictureWidthOf(tagParamsOf('od:xpath=x1&od:Handler=picture&width=4500')), { kind: 'twips', twips: 4500 });
  assert.deepEqual(pictureWidthOf(tagParamsOf('od:xpath=x1&od:Handler=picture&width=wide')), { kind: 'auto' });
});

test("(a) a picture content control with a w:dataBinding: the blip points at a new image part, the drawing kept, the picture fitted inside its box as Word fits it (CR-005 section 10.2, E1); saved and reloaded", async () => {
  const { pkg, body, data } = await document();
  const p = body.insertParagraph('', 'End');
  const before = p.insertInlinePictureFromBase64(SMALL, 'End', { name: 'placeholder.png' });
  // the template's box, 4 x 3 pixels at 96 dpi (before is a view: it reads the drawing as it is now)
  assert.deepEqual([before.width * EMU_PER_POINT, before.height * EMU_PER_POINT], [38100, 28575]);
  const control = p.insertContentControl('Picture');
  control.title = 'Logo';
  assert.equal(control.type, 'Picture');
  // setMapping applies the binding as it writes it (CR-002 section 39)
  assert.equal(control.xmlMapping.setMapping('/data/logo', '', data), true);
  const picture = control.pictureContentControl.inlinePicture;
  assert.ok(bytesEqual(await picture.imagePart().getBytes(), base64Decode(BLUE)), 'the picture shows the node\'s image');
  // the 6 x 3 picture inside the template's 4 x 3 box: its width, and half its height
  assert.equal(picture.width * EMU_PER_POINT, 38100, 'the box\'s width');
  assert.equal(picture.height * EMU_PER_POINT, 19050, 'the height fitted to the picture\'s 2:1');
  assert.match(await control.getXml(), /<a:ext cx="38100" cy="19050"\/>/, 'a:ext alike');
  assert.equal(picture.element, before.element, 'the drawing itself is kept');
  assert.deepEqual(imageParts(pkg), ['/word/media/image1.png', '/word/media/image2.png'], 'the template image stays in the package');

  const result = await pkg.customXmlParts.applyBindings();
  assert.deepEqual(result, { bound: 1, updated: 1, skipped: 0 });
  const again = await WordprocessingMLPackage.load(await pkg.save());
  const reloaded = (await again.getBody()).contentControls[0];
  assert.equal(reloaded.type, 'Picture');
  assert.equal(reloaded.xmlMapping.xpath, '/data/logo', 'the XPath as given (CR-002 section 39)');
  assert.ok(bytesEqual(await reloaded.pictureContentControl.inlinePicture.imagePart().getBytes(), base64Decode(BLUE)));
  assert.match(await reloaded.getXml(), /<w:picture\/>/);
});

test('(a) the reverse direction writes the picture\'s bytes back to the node as base64, as Word 15 does; nothing when the node holds them already', async () => {
  const { pkg, body, data } = await document();
  const p = body.insertParagraph('', 'End');
  p.insertInlinePictureFromBase64(SMALL, 'End');
  const control = p.insertContentControl('Picture');
  control.xmlMapping.setMapping('/data/logo', '', data);
  const unchanged = await pkg.customXmlParts.updateFromContentControls();
  assert.deepEqual(unchanged, { bound: 1, updated: 0, skipped: 1 }, 'the control shows the node\'s image already');
  assert.equal(data.selectSingleNode('/data/logo').text, BLUE);
  // the picture changed: the blip points at another part, as Word's Change Picture leaves it
  const changed = addImagePart(pkg.getMainDocumentPart(), WIDE);
  for (const blip of find(control.sdt.sdtContent, 'org_docx4j_dml.CTBlip')) blip.embed = changed.relId;
  const written = await pkg.customXmlParts.updateFromContentControls();
  assert.deepEqual(written, { bound: 1, updated: 1, skipped: 0 });
  assert.ok(bytesEqual(base64Decode(data.selectSingleNode('/data/logo').text), base64Decode(WIDE)));
  assert.deepEqual(await pkg.customXmlParts.updateFromContentControls(), { bound: 1, updated: 0, skipped: 1 });
  const again = await WordprocessingMLPackage.load(await pkg.save());
  await again.customXmlParts.load();
  assert.ok(bytesEqual(base64Decode(again.customXmlParts.getItem(data.id).selectSingleNode('/data/logo').text), base64Decode(WIDE)));
});

test('Word check 38 (2026-10-08): both Words fill a mapped picture control from its node on open; Word 15 writes a changed picture back as base64', async () => {
  // the template showed a red 200 x 100 placeholder with the node holding a blue 300 x 150 image; each save holds the node's image alone
  for (const name of ['38a-picture-template-word2010.docx', '38a-picture-template-word15.docx']) {
    const pkg = await WordprocessingMLPackage.load(await fixture(`check38/${name}`));
    await pkg.customXmlParts.load();
    const control = (await pkg.getBody()).contentControls[0];
    assert.equal(control.type, 'Picture', name);
    const part = control.pictureContentControl.inlinePicture.imagePart();
    const bytes = await part.getBytes();
    assert.deepEqual([imageInfoOf(bytes).widthPx, imageInfoOf(bytes).heightPx], [300, 150], `${name}: the node's image, not the placeholder`);
    assert.ok(bytesEqual(bytes, base64Decode(control.xmlMapping.customXmlNode.text)), name);
    const media = [...pkg.parts.values()].filter((p) => p.partName.name.includes('/media/'));
    assert.equal(media.length, 1, `${name}: the placeholder part dropped`);
  }
  // the picture changed by hand in Word 15: the node holds the new media part's bytes, so the engine's write-back has nothing to do
  const pkg = await WordprocessingMLPackage.load(await fixture('check38/38a-picture-changed-word15.docx'));
  await pkg.customXmlParts.load();
  const control = (await pkg.getBody()).contentControls[0];
  const part = control.pictureContentControl.inlinePicture.imagePart();
  assert.equal(part.partName.name, '/word/media/image1.PNG');
  const bytes = await part.getBytes();
  assert.equal(bytes.length, 3415);
  assert.ok(bytesEqual(bytes, base64Decode(control.xmlMapping.customXmlNode.text)));
  assert.deepEqual(await pkg.customXmlParts.updateFromContentControls(), { bound: 1, updated: 0, skipped: 1 });
});

test('Word check 38 (2026-10-08): od:Handler pictures keep their images in both Words; an SVG part is kept and pointed at, drawn as a red cross by both', async () => {
  for (const name of ['38b-handler-bound-word2010.docx', '38b-handler-bound-word15.docx']) {
    const pkg = await WordprocessingMLPackage.load(await fixture(`check38/${name}`));
    const controls = (await pkg.getBody()).contentControls;
    assert.equal(controls.length, 5, name);
    const xml = await pkg.getMainDocumentPart().getXml();
    assert.match(xml, /<wp:anchor /, `${name}: the floating picture survived`);
    const formats = controls.map((c) => (c.form === 'Block' ? c.paragraphs.flatMap((p) => p.inlinePictures) : c.paragraphs[0].inlinePictures)[0]?.imageFormat);
    assert.deepEqual(formats.slice(1), ['Png', 'Png', 'Png', 'Svg'], name);
    assert.doesNotMatch(xml, /w:dataBinding/, name);
  }
  // Word 365 reads the bare SVG blip and, saving, writes its own form: a PNG it rasterised as the a:blip,
  // the SVG part kept under the asvg:svgBlip extension (CR-005 section 9 item 6)
  const pkg = await WordprocessingMLPackage.load(await fixture('check38/38b-handler-bound-word365.docx'));
  const main = pkg.getMainDocumentPart();
  const control = (await main.getBody()).contentControls[4];
  assert.equal(control.tag, 'od:xpath=x3&od:Handler=picture');
  const picture = control.paragraphs[0].inlinePictures[0];
  // an SVG picture in Word's form reports Svg and gives the SVG (CR-002 section 52; Office JS gives null, check 45)
  assert.equal(picture.imageFormat, 'Svg');
  assert.equal(picture.imagePart().contentType, 'image/png', "the a:blip is Word's PNG");
  const [, extension] = /<a:blip r:embed="rId\d+"><a:extLst><a:ext uri="\{96DAC541-7B7A-43D3-8B79-37D633B846F1\}"><asvg:svgBlip [^>]*r:embed="(rId\d+)"\/><\/a:ext><\/a:extLst><\/a:blip>/.exec(await control.getXml());
  const svg = main.relationshipsPart.getPart(extension);
  assert.equal(svg.contentType, 'image/svg+xml');
  assert.equal((await svg.getBytes()).length, 188, 'the engine\'s SVG, byte for byte');
  assert.equal(picture.svgImagePart(), svg);
  assert.equal(await picture.getBase64(), base64Encode(await svg.getBytes()));
});

test('(b) od:Handler=picture without width: a floating picture keeps its anchor, wrapping, position and extent; only r:embed changes', async () => {
  const { pkg, body } = await document();
  const main = pkg.getMainDocumentPart();
  const template = addImage(main, SMALL, body.container, undefined, { name: 'template.png' });
  const [p] = await body.insertXml(anchoredParagraphXml(template.relId, 38100, 28575, 7), 'End');
  const control = p.insertContentControl('RichText');
  control.tag = 'od:xpath=x1&od:Handler=picture';
  const before = await control.getXml();
  const result = await pkg.customXmlParts.applyBindings();
  assert.deepEqual(result, { bound: 1, updated: 1, skipped: 0 });
  const after = await control.getXml();
  assert.notEqual(after, before);
  assert.equal(after.replace(/r:embed="rId\d+"/, 'r:embed="X"'), before.replace(/r:embed="rId\d+"/, 'r:embed="X"'), 'everything but the embed is as it was');
  assert.match(after, /<wp:anchor [^>]*behindDoc="(0|false)"[^>]*>/);
  assert.match(after, /<wp:positionH relativeFrom="column"><wp:posOffset>914400<\/wp:posOffset><\/wp:positionH>/);
  assert.match(after, /<wp:wrapSquare wrapText="bothSides"\/>/);
  assert.match(after, /<wp:extent cx="38100" cy="28575"\/>/);
  assert.doesNotMatch(after, /w:dataBinding/);
  assert.ok(bytesEqual(await bytesOfBlip(pkg, control), base64Decode(BLUE)));
  const again = await WordprocessingMLPackage.load(await pkg.save());
  const reloaded = (await again.getBody()).contentControls[0];
  assert.equal(reloaded.tag, 'od:xpath=x1&od:Handler=picture');
  assert.ok(bytesEqual(await bytesOfBlip(again, reloaded), base64Decode(BLUE)));
});

test('(b) width=N: the content becomes an inline picture at its natural size, scaled down to N twips; width=auto the natural size', async () => {
  const { pkg, body } = await document();
  body.insertParagraph('scaled', 'End');
  const scaled = body.search('scaled')[0].insertContentControl('RichText');
  scaled.tag = 'od:xpath=x1&od:Handler=picture&width=20';
  body.insertParagraph('natural', 'End');
  const natural = body.search('natural')[0].insertContentControl('RichText');
  natural.tag = 'od:xpath=x1&od:Handler=picture&width=auto';
  const block = body.insertParagraph('block', 'End').insertContentControl('RichText');
  block.tag = 'od:xpath=x2&od:Handler=picture&width=4500';
  block.paragraphs[0].alignment = 'Centered';
  const result = await pkg.customXmlParts.applyBindings();
  assert.deepEqual(result, { bound: 3, updated: 3, skipped: 0 });
  // 20 twips = 12700 EMU: 57150 x 28575 scaled to 12700 x 6350
  const small = scaled.paragraphs[0].inlinePictures[0];
  assert.equal(small.width * EMU_PER_POINT, 12700);
  assert.equal(small.height * EMU_PER_POINT, 6350);
  assert.equal(scaled.text, '', 'the text the control held is gone');
  const whole = natural.paragraphs[0].inlinePictures[0];
  assert.equal(whole.width * EMU_PER_POINT, 57150);
  assert.equal(whole.height * EMU_PER_POINT, 28575);
  // 6000 twips wide into 4500: 2857500 EMU, the height following
  const fitted = block.paragraphs[0].inlinePictures[0];
  assert.equal(fitted.width * EMU_PER_POINT, 4500 * 635);
  assert.equal(fitted.height * EMU_PER_POINT, Math.round((28575 * 4500 * 635) / 3810000));
  assert.equal(block.paragraphs[0].alignment, 'Centered', 'a block-level control keeps its paragraph\'s properties');
  assert.ok(bytesEqual(await fitted.imagePart().getBytes(), base64Decode(WIDE)));
  const again = await WordprocessingMLPackage.load(await pkg.save());
  const controls = (await again.getBody()).contentControls;
  assert.equal(controls.length, 3);
  assert.equal(controls[2].paragraphs[0].inlinePictures[0].width * EMU_PER_POINT, 4500 * 635);
});

test('(b) in a table cell, width=N fits the cell\'s width less its margins when that is narrower: Word\'s 108-twip defaults, the table\'s w:tblCellMar, the cell\'s own w:tcMar', async () => {
  const { pkg, body } = await document();
  const cell = (tcPr, tblPr = '') => `<w:tbl><w:tblPr>${tblPr}<w:tblW w:w="1000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/>${tcPr}</w:tcPr><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
  await body.insertXml(cell(''), 'End');
  await body.insertXml(cell('', '<w:tblCellMar><w:left w:w="200" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>'), 'End');
  await body.insertXml(cell('<w:tcMar><w:left w:w="50" w:type="dxa"/><w:right w:w="50" w:type="dxa"/></w:tcMar>', '<w:tblCellMar><w:left w:w="200" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>'), 'End');
  for (const range of body.search('cell')) range.insertContentControl('RichText').tag = 'od:xpath=x2&od:Handler=picture&width=4500';
  const result = await pkg.customXmlParts.applyBindings();
  assert.deepEqual(result, { bound: 3, updated: 3, skipped: 0 });
  // the three touch, alike by R3, so Word reads them, and the content API lists them, as one table of three rows (CR-038 D1)
  const widths = body.tables.flatMap((t) => t.rows).map((r) => Math.round(r.cells[0].body.paragraphs[0].inlinePictures[0].width * EMU_PER_POINT));
  assert.deepEqual(widths, [(1000 - 216) * 635, (1000 - 300) * 635, (1000 - 100) * 635]);
});

test('(b) in a table cell, the margins neither the cell nor the table states are its style\'s, or 10 twips where the package has no Normal Table (CR-039 D3)', async () => {
  const { pkg, body } = await document();
  const styles = await pkg.getMainDocumentPart().styleDefinitionsPart.getContents();
  const margins = { TYPE_NAME: 'org_docx4j_wml.CTTblCellMar', left: { TYPE_NAME: 'org_docx4j_wml.TblWidth', w: 300, type: 'dxa' }, right: { TYPE_NAME: 'org_docx4j_wml.TblWidth', w: 40, type: 'dxa' } };
  styles.style = styles.style.filter((s) => s.type !== 'table');
  styles.style.push({ TYPE_NAME: 'org_docx4j_wml.Style', type: 'table', styleId: 'Wide', name: { TYPE_NAME: 'org_docx4j_wml.Style.Name', val: 'Wide' }, tblPr: { TYPE_NAME: 'org_docx4j_wml.CTTblPrBase', tblCellMar: margins } });
  pkg.refreshPropertyResolver();
  const cell = (tblStyle) => `<w:tbl><w:tblPr>${tblStyle}<w:tblW w:w="1000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
  await body.insertXml(cell(''), 'End');
  await body.insertXml(cell('<w:tblStyle w:val="Wide"/>'), 'End');
  for (const range of body.search('cell')) range.insertContentControl('RichText').tag = 'od:xpath=x2&od:Handler=picture&width=4500';
  await pkg.customXmlParts.applyBindings();
  const widths = body.tables.flatMap((t) => t.rows).map((r) => Math.round(r.cells[0].body.paragraphs[0].inlinePictures[0].width * EMU_PER_POINT));
  assert.deepEqual(widths, [(1000 - 20) * 635, (1000 - 340) * 635]);
});

test('an SVG value replaces a picture (the drawing kept, the part image/svg+xml) but cannot be placed as a new one', async () => {
  const { pkg, body, data } = await document();
  const p = body.insertParagraph('', 'End');
  p.insertInlinePictureFromBase64(SMALL, 'End');
  const control = p.insertContentControl('Picture');
  assert.equal(control.xmlMapping.setMapping('/data/svg', '', data), true);
  const picture = control.pictureContentControl.inlinePicture;
  assert.equal(picture.imageFormat, 'Svg');
  // an SVG has no pixel size to fit, so the box is kept (CR-005 section 10.2)
  assert.deepEqual([picture.width * EMU_PER_POINT, picture.height * EMU_PER_POINT], [38100, 28575]);
  // under the asvg:svgBlip, with no r:embed, as Word puts a bound SVG there (check 47; CR-002 section 52)
  assert.equal(picture.relId, undefined);
  assert.equal(picture.imagePart(), undefined);
  assert.equal(picture.svgImagePart().partName.name, '/word/media/image1.svg');
  assert.ok(bytesEqual(await picture.svgImagePart().getBytes(), base64Decode(SVG)));
  assert.equal(await picture.getBase64(), base64Encode(base64Decode(SVG)));
  body.insertParagraph('inline', 'End');
  const inline = body.search('inline')[0].insertContentControl('RichText');
  inline.tag = 'od:xpath=x5&od:Handler=picture&width=auto';
  const result = await pkg.customXmlParts.applyBindings();
  assert.deepEqual(result, { bound: 2, updated: 1, skipped: 1, notes: [result.notes[0]] });
  assert.match(result.notes[0], /od:xpath=x5: not an image this package reads \(A SVG image has no pixel size/);
  assert.equal(inline.text, 'inline');
  const again = await WordprocessingMLPackage.load(await pkg.save());
  assert.equal((await again.getBody()).contentControls[0].pictureContentControl.inlinePicture.imageFormat, 'Svg');
});

/** The first a:blip of each picture control, typed, with the bytes of the parts it points at. */
async function blipsOf(pkg) {
  const main = pkg.getMainDocumentPart();
  const out = [];
  for (const control of (await pkg.getBody()).contentControls) {
    const [blip] = find(control.sdt.sdtContent, 'org_docx4j_dml.CTBlip');
    const bytes = async (relId) => (relId ? [...await main.relationshipsPart.getPart(relId).getBytes()] : null);
    const svg = blip.extLst?.ext?.find((e) => e.uri === '{96DAC541-7B7A-43D3-8B79-37D633B846F1}')?.any?.value?.embed;
    out.push({
      embed: await bytes(blip.embed),
      svg: await bytes(svg),
      effects: (blip.alphaBiLevelOrAlphaCeilingOrAlphaFloor ?? []).map((e) => [e.TYPE_NAME, e.amt]),
      extensions: (blip.extLst?.ext ?? []).map((e) => e.uri),
    });
  }
  return out;
}

test("the binding changes a picture's blip as Word's does: a PNG takes the svgBlip away, an SVG goes under it, effects stay (checks 46 and 47)", async () => {
  // check 47: two picture controls Word bound on open (an SVG; a red PNG into a blip at 30% opacity)
  const ours = await WordprocessingMLPackage.load(await fixture('check47/47-bindings.docx'));
  await ours.customXmlParts.load();
  assert.deepEqual(await ours.customXmlParts.applyBindings(), { bound: 2, updated: 2, skipped: 0 });
  const word = await WordprocessingMLPackage.load(await fixture('check47/47-bindings-word365.docx'));
  const [svgOurs, redOurs] = await blipsOf(ours);
  const [svgWord, redWord] = await blipsOf(word);
  assert.deepEqual(redOurs, redWord, '47c: the red PNG in r:embed, the a:alphaModFix kept, as Word saved it');
  assert.deepEqual(redOurs.effects, [['org_docx4j_dml.CTAlphaModulateFixedEffect', 30000]]);
  assert.deepEqual(svgOurs.svg, svgWord.svg, '47a: the SVG under the svgBlip, byte for byte');
  assert.deepEqual(svgOurs.extensions, svgWord.extensions);
  assert.equal(svgOurs.embed, null, 'no r:embed: Word put a PNG it made there, which this package cannot make');
  assert.notEqual(svgWord.embed, null);
  // check 46: SVG pictures that a binding had pointed at a red PNG, its svgBlip left on the old icon
  const stale = await WordprocessingMLPackage.load(await fixture('check46/46-svg-binding.docx'));
  await stale.customXmlParts.load();
  const before = await blipsOf(stale);
  assert.ok(before.every((b) => b.svg !== null), 'before: the svgBlip on the old SVG');
  await stale.customXmlParts.applyBindings();
  const after = await blipsOf(stale);
  const [, word46c] = await blipsOf(await WordprocessingMLPackage.load(await fixture('check46/46-svg-binding-word365.docx')));
  for (const blip of after) assert.deepEqual(blip, word46c, "a bare a:blip on the red PNG, as Word saved 46c's");
  for (const picture of (await stale.getBody()).inlinePictures.slice(1)) assert.equal(picture.imageFormat, 'Png');
});

test("updateFromContentControls writes an SVG picture's SVG back, as getBase64 gives it", async () => {
  // Word's own form (47a, saved by Word 365): the a:blip on a PNG Word made, the svgBlip on the SVG
  const pkg = await WordprocessingMLPackage.load(await fixture('check47/47-bindings-word365.docx'));
  await pkg.customXmlParts.load();
  const [svgControl] = (await pkg.getBody()).contentControls;
  const node = svgControl.xmlMapping.customXmlNode;
  const svg = node.text;
  assert.equal(svg.length, 152);
  node.text = '';
  await pkg.customXmlParts.updateFromContentControls();
  assert.equal(node.text, svg, 'the SVG, not the PNG in r:embed');
  assert.equal(await svgControl.pictureContentControl.inlinePicture.getBase64(), svg);
  // and this package's form, the svgBlip alone
  const ours = await WordprocessingMLPackage.load(await fixture('check47/47-bindings.docx'));
  await ours.customXmlParts.load();
  await ours.customXmlParts.applyBindings();
  const [control] = (await ours.getBody()).contentControls;
  control.xmlMapping.customXmlNode.text = '';
  await ours.customXmlParts.updateFromContentControls();
  assert.equal(control.xmlMapping.customXmlNode.text, svg);
});

test('left and noted: an empty node, a node that is not an image, a missing entry, a tag-bound control with no picture to replace', async () => {
  const { pkg, body } = await document();
  const make = (text, tag) => { body.insertParagraph(text, 'End'); const c = body.search(text)[0].insertContentControl('RichText'); c.tag = tag; return c; };
  const empty = make('empty', 'od:xpath=x3&od:Handler=picture&width=auto');
  const text = make('text', 'od:xpath=x4&od:Handler=picture&width=auto');
  const missing = make('missing', 'od:xpath=x9&od:Handler=picture');
  const noBlip = make('noblip', 'od:xpath=x1&od:Handler=picture');
  const result = await pkg.customXmlParts.applyBindings();
  assert.equal(result.bound, 4);
  assert.equal(result.updated, 0);
  assert.equal(result.skipped, 4);
  assert.match(result.notes[0], /od:xpath=x3: the node is empty/);
  assert.match(result.notes[1], /od:xpath=x4: not an image this package reads \(Unsupported image format/);
  assert.match(result.notes[2], /od:xpath=x9: no such entry/);
  assert.match(result.notes[3], /od:xpath=x1: the control holds no a:blip/);
  for (const [control, label] of [[empty, 'empty'], [text, 'text'], [missing, 'missing'], [noBlip, 'noblip']]) assert.equal(control.text, label);
  assert.deepEqual(imageParts(pkg), [], 'no image part was added');
});

test('(a) a picture control whose node is not an image is left, with a note naming the control', async () => {
  const { pkg, body, data } = await document();
  const p = body.insertParagraph('', 'End');
  p.insertInlinePictureFromBase64(SMALL, 'End');
  const control = p.insertContentControl('Picture');
  control.title = 'Logo';
  assert.equal(control.xmlMapping.setMapping('/data/text', '', data), true, 'the node exists, so the binding is written');
  const result = await pkg.customXmlParts.applyBindings();
  assert.deepEqual(result, { bound: 1, updated: 0, skipped: 1, notes: [result.notes[0]] });
  assert.match(result.notes[0], /^Logo: not an image this package reads/);
  assert.ok(bytesEqual(await control.pictureContentControl.inlinePicture.imagePart().getBytes(), base64Decode(SMALL)));
});

// --- CR-005 section 10 (docx4j's check 71): a picture control whose node is empty shows Word's form, the flag and a
// placeholder picture 1270000 EMU square; this package's picture is docx4j's (D1 (a2), Jason's choice)

const sha1 = async (bytes) => (await import('node:crypto')).createHash('sha1').update(bytes).digest('hex');
const PLACEHOLDER_SHA1 = 'e9e4ee21363e5c8d0f3200fd920b03d5e66e4ab7';

test("CR-005 section 10, D1 (a2): a picture control whose node is empty shows Word's form with docx4j's placeholder picture, one part shared; a picture in the node replaces it, an emptied node brings it back", async () => {
  const { pkg, body, data } = await document();
  // one control holding a picture, as check 71's case 1; one holding nothing, as its case 2
  const p1 = body.insertParagraph('', 'End');
  p1.insertInlinePictureFromBase64(SMALL, 'End');
  const holding = p1.insertContentControl('Picture');
  const empty = body.insertParagraph('', 'End').insertContentControl('Picture');
  // mapped, each takes the node's value at once, as Word's XML Mapping Pane gives its form (check 71, case 5)
  for (const control of [holding, empty]) assert.equal(control.xmlMapping.setMapping('/data/empty', '', data), true);
  const before = imageParts(pkg);
  assert.equal(before.length, 2, "the held picture's part and the placeholder's");
  for (const control of [holding, empty]) {
    assert.equal(control.isShowingPlaceholder, true);
    const xml = await control.getXml();
    assert.match(xml, /<w:showingPlcHdr\/>/);
    assert.match(xml, /<wp:inline [^>]*><wp:extent cx="1270000" cy="1270000"\/>/);
    assert.equal(await sha1(await bytesOfBlip(pkg, control)), PLACEHOLDER_SHA1);
  }
  assert.equal(/r:embed="(rId\d+)"/.exec(await holding.getXml())[1], /r:embed="(rId\d+)"/.exec(await empty.getXml())[1], 'one placeholder part');
  // bound: left as they are, nothing written and no part added; written back: the node stays empty
  const result = await pkg.customXmlParts.applyBindings();
  assert.deepEqual([result.bound, result.updated, result.skipped, result.notes], [2, 0, 2, undefined]);
  assert.deepEqual(imageParts(pkg), before);
  await pkg.customXmlParts.updateFromContentControls();
  assert.equal(data.selectNodes('/data/empty')[0].text, '');
  // a picture in the node: shown in the placeholder's drawing, the flag cleared (check 71, case 6), the 2:1 picture
  // fitted inside the square as Word fits it (CR-005 section 10.2, E1)
  data.selectNodes('/data/empty')[0].text = BLUE;
  await pkg.customXmlParts.applyBindings();
  assert.equal(empty.isShowingPlaceholder, false);
  assert.ok(bytesEqual(await bytesOfBlip(pkg, empty), base64Decode(BLUE)));
  assert.match(await empty.getXml(), /<wp:extent cx="1270000" cy="635000"\/>/);
  // emptied again: the placeholder back, the flag on (case 7)
  data.selectNodes('/data/empty')[0].text = '';
  await pkg.customXmlParts.applyBindings();
  assert.equal(empty.isShowingPlaceholder, true);
  assert.equal(await sha1(await bytesOfBlip(pkg, empty)), PLACEHOLDER_SHA1);
  // saved and reloaded: Word's form kept
  const reloaded = await WordprocessingMLPackage.load(await pkg.save());
  const controls = (await reloaded.getBody()).contentControls;
  assert.deepEqual(controls.map((c) => [c.type, c.isShowingPlaceholder]), [['Picture', true], ['Picture', true]]);
});

test("CR-005 section 10, D2: insertContentControl('Picture') on an empty paragraph or at a point makes Word's form, the flag and the placeholder picture; around a picture it keeps the picture", async () => {
  const { pkg, body } = await document();
  const block = body.insertParagraph('', 'End').insertContentControl('Picture');
  const atPoint = body.insertParagraph('Logo: ', 'End').getRange('End').insertContentControl('Picture');
  for (const control of [block, atPoint]) {
    assert.equal(control.isShowingPlaceholder, true);
    assert.match(await control.getXml(), /<w:showingPlcHdr\/>[\s\S]*<wp:extent cx="1270000" cy="1270000"\/>/);
    assert.equal(await sha1(await bytesOfBlip(pkg, control)), PLACEHOLDER_SHA1);
  }
  assert.match(await block.getXml(), /<w:sdtContent><w:p><w:r><w:drawing>/, 'block-level, the run in a paragraph');
  assert.match(await atPoint.getXml(), /<w:sdtContent><w:r><w:drawing>/, 'run-level, the run itself');
  assert.equal(imageParts(pkg).length, 1, 'one placeholder part for both');
  // around a paragraph holding a picture: the picture kept, no flag
  const p = body.insertParagraph('', 'End');
  p.insertInlinePictureFromBase64(SMALL, 'End');
  const around = p.insertContentControl('Picture');
  assert.equal(around.isShowingPlaceholder, false);
  assert.ok(bytesEqual(await bytesOfBlip(pkg, around), base64Decode(SMALL)));
});

test("CR-005 section 10.2: showPicturePlaceholder and the two constants are exported from '.' and './model'; a caller building the control itself draws Word's form with them", async () => {
  const root = await import('../dist/index.mjs');
  const model = await import('../dist/model/index.mjs');
  for (const name of ['showPicturePlaceholder', 'PICTURE_PLACEHOLDER_BASE64', 'PICTURE_PLACEHOLDER_EMU']) {
    assert.ok(name in root, `${name} from '.'`);
    assert.equal(root[name], model[name], `${name} the same from './model'`);
  }
  assert.equal('picturePlaceholderRun' in root, false, 'the run builder stays internal');
  // docx4j's picture: 676 bytes, 200 by 200 pixels, its SHA-1; Word's extent, 100 points square
  const bytes = base64Decode(root.PICTURE_PLACEHOLDER_BASE64);
  assert.equal(bytes.length, 676);
  assert.equal(await sha1(bytes), PLACEHOLDER_SHA1);
  assert.deepEqual([imageInfoOf(bytes).widthPx, imageInfoOf(bytes).heightPx], [200, 200]);
  assert.equal(root.PICTURE_PLACEHOLDER_EMU, 1270000);

  // the editor's route: addImage at the extent gives the drawing at Word's 1270000 EMU square
  const { pkg, body } = await document();
  const main = pkg.getMainDocumentPart();
  const added = addImage(main, root.PICTURE_PLACEHOLDER_BASE64, body.container, root.PICTURE_PLACEHOLDER_EMU);
  const p = body.insertParagraph('', 'End');
  const control = p.insertContentControl('Picture');
  control.setBoundContent([added.run], true);
  assert.equal(control.isShowingPlaceholder, true);
  assert.match(await control.getXml(), /<w:showingPlcHdr\/>[\s\S]*<wp:extent cx="1270000" cy="1270000"\/>/);
  assert.equal(await sha1(await bytesOfBlip(pkg, control)), PLACEHOLDER_SHA1);

  // showPicturePlaceholder on an existing control: text and no flag (Word repairs such a file, the editor's pdu5) to Word's form
  const text = body.insertParagraph('Click or tap to insert a picture.', 'End').insertContentControl('Picture');
  assert.equal(text.isShowingPlaceholder, false);
  assert.equal(root.showPicturePlaceholder(text), true);
  const xml = await text.getXml();
  assert.equal(text.isShowingPlaceholder, true);
  assert.doesNotMatch(xml, /<w:t[ >]/, 'the text gone');
  assert.match(xml, /<w:showingPlcHdr\/>[\s\S]*<w:sdtContent><w:p><w:r><w:drawing>[\s\S]*<wp:extent cx="1270000" cy="1270000"\/>/);
  assert.equal(await sha1(await bytesOfBlip(pkg, text)), PLACEHOLDER_SHA1);
  // saved and reloaded, both read as Word's form
  const reloaded = await WordprocessingMLPackage.load(await pkg.save());
  const controls = (await reloaded.getBody()).contentControls;
  assert.deepEqual(controls.map((c) => [c.type, c.isShowingPlaceholder]), [['Picture', true], ['Picture', true]]);
});

/** The first `wp:extent` and `a:ext` in the XML, and whether it holds the flag. */
function drawingOf(xml) {
  return {
    extent: /<wp:extent cx="(\d+)" cy="(\d+)"\/>/.exec(xml).slice(1).map(Number),
    ext: /<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(xml).slice(1).map(Number),
    flag: /<w:showingPlcHdr\/>/.test(xml),
  };
}

test("CR-005 section 10.2, E1: a mapped picture control's node picture fitted inside the drawing's box as Word 365 fits it, flag or not (the bridge rounds core-ts-picture-fit and -2, test/picture-fit/)", async () => {
  const { readFileSync } = await import('node:fs');
  const dir = new URL('./picture-fit/', import.meta.url);
  const manifest = JSON.parse(readFileSync(new URL('manifest.json', dir), 'utf8'));
  for (const [name, hash] of Object.entries(manifest.files)) assert.equal(await sha1(readFileSync(new URL(name, dir))), hash, name);
  assert.equal(Object.keys(manifest.files).length, 25);
  // the box Word was given, and what its save holds
  const cases = {
    'ctpp-00-form-wide': [[1270000, 1270000], [1270000, 635000]],
    'ctpp-01-form-tall': [[1270000, 1270000], [635000, 1270000]],
    'ctpp-02-plain-wide': [[1270000, 1270000], [1270000, 635000]],
    'ctpp-03-plain-tall': [[1270000, 1270000], [635000, 1270000]],
    'ctpp-04-wide-box-tall': [[1270000, 635000], [317500, 635000]],
  };
  for (const [name, [box, fitted]] of Object.entries(cases)) {
    const result = JSON.parse(readFileSync(new URL(`${name}.result.json`, dir), 'utf8'));
    assert.deepEqual([result.word, result.opened, result.dialogs, result.complete], ['16.0.20326.20318', 'silent', [], true], name);
    const pkg = await WordprocessingMLPackage.load(readFileSync(new URL(`${name}.docx`, dir)));
    await pkg.customXmlParts.load();
    const [control] = (await pkg.getBody()).contentControls;
    const before = drawingOf(await control.getXml());
    assert.deepEqual([before.extent, before.ext], [box, box], `${name}: the box as built`);
    assert.equal(before.flag, name.includes('form'), `${name}: the flag as built`);
    const word = await WordprocessingMLPackage.load(readFileSync(new URL(`${name}.word.docx`, dir)));
    const [saved] = (await word.getBody()).contentControls;
    const words = drawingOf(await saved.getXml());
    assert.deepEqual(words, { extent: fitted, ext: fitted, flag: false }, `${name}: Word's save`);
    // bound here: Word's extent and a:ext, the flag cleared, Word's image
    assert.deepEqual(await pkg.customXmlParts.applyBindings(), { bound: 1, updated: 1, skipped: 0 }, name);
    assert.deepEqual(drawingOf(await control.getXml()), words, `${name}: bound as Word fills it`);
    assert.ok(bytesEqual(await bytesOfBlip(pkg, control), await bytesOfBlip(word, saved)), `${name}: Word's image, the node's`);
    // bound again: the picture fills its own box, so nothing moves
    await pkg.customXmlParts.applyBindings();
    assert.deepEqual(drawingOf(await control.getXml()), words, `${name}: a second bind changes nothing`);
    const reloaded = (await (await WordprocessingMLPackage.load(await pkg.save())).getBody()).contentControls[0];
    assert.deepEqual(drawingOf(await reloaded.getXml()), words, `${name}: saved and reloaded`);
  }
});

test('CR-005 section 10.2, E1: a floating picture in a mapped picture control fitted too, wp:extent and a:ext; a tag-bound one keeps its extent', async () => {
  const { pkg, body, data } = await document();
  const main = pkg.getMainDocumentPart();
  const template = addImage(main, SMALL, body.container, undefined, { name: 'template.png' });
  const [p] = await body.insertXml(anchoredParagraphXml(template.relId, 1270000, 1270000, 7), 'End');
  const control = p.insertContentControl('Picture');
  assert.equal(control.type, 'Picture');
  // the 6 x 3 picture into a square anchor: the width kept, the height halved; the anchor's position and wrapping kept
  assert.equal(control.xmlMapping.setMapping('/data/logo', '', data), true);
  const xml = await control.getXml();
  assert.deepEqual(drawingOf(xml), { extent: [1270000, 635000], ext: [1270000, 635000], flag: false });
  assert.match(xml, /<wp:positionH relativeFrom="column"><wp:posOffset>914400<\/wp:posOffset><\/wp:positionH>/);
  assert.match(xml, /<wp:wrapSquare wrapText="bothSides"\/>/);
  // the same drawing tag-bound (od:Handler=picture, no width): docx4j's extent kept (REQ-061), since Word never fills one
  const [q] = await body.insertXml(anchoredParagraphXml(template.relId, 1270000, 1270000, 8), 'End');
  const tagged = q.insertContentControl('RichText');
  tagged.tag = 'od:xpath=x1&od:Handler=picture';
  await pkg.customXmlParts.applyBindings();
  assert.deepEqual(drawingOf(await tagged.getXml()), { extent: [1270000, 1270000], ext: [1270000, 1270000], flag: false });
  assert.ok(bytesEqual(await bytesOfBlip(pkg, tagged), base64Decode(BLUE)));
});

test("CR-005 section 10.2, E2: the editor's rounds (test/picture-fit/pdu*): where the control holds a picture, Word's fill; where it holds text or nothing, Word leaves it and this package fills it, a recorded difference", async () => {
  const { readFileSync } = await import('node:fs');
  const dir = new URL('./picture-fit/', import.meta.url);
  const TEXT = 'Click or tap here to enter text.';
  // the node is a 120 x 60 pixel PNG: placed new, at its natural size, 1143000 x 571500 EMU
  const NATURAL = [1143000, 571500];
  const cases = {
    'pdu4-base64-filled': { word: { flag: false, extent: NATURAL, text: '' }, ours: NATURAL },
    'pdu6-base64-placeholder-flag': { word: { flag: false, extent: [1270000, 635000], text: '' }, ours: [1270000, 635000] },
    // E2: Word fills none of these, having no picture to swap (pdu5 it repairs, "Word found unreadable content")
    'pdu1-base64-empty': { word: { flag: true, extent: null, text: TEXT }, ours: NATURAL },
    'pdu5-base64-text-noflag': { word: { flag: false, extent: null, text: TEXT }, ours: NATURAL },
    'pdu7-base64-empty-content': { word: { flag: false, extent: null, text: '' }, ours: NATURAL },
  };
  const read = (xml) => ({
    flag: /<w:showingPlcHdr\/>/.test(xml),
    extent: /<wp:extent cx="(\d+)" cy="(\d+)"\/>/.exec(xml)?.slice(1).map(Number) ?? null,
    text: [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(''),
  });
  for (const [name, { word, ours }] of Object.entries(cases)) {
    const saved = (await (await WordprocessingMLPackage.load(readFileSync(new URL(`${name}-word365.docx`, dir)))).getBody()).contentControls[0];
    assert.deepEqual(read(await saved.getXml()), word, `${name}: Word's save`);
    const pkg = await WordprocessingMLPackage.load(readFileSync(new URL(`${name}.docx`, dir)));
    await pkg.customXmlParts.load();
    const [control] = (await pkg.getBody()).contentControls;
    assert.equal(control.type, 'Picture', name);
    assert.deepEqual(await pkg.customXmlParts.applyBindings(), { bound: 1, updated: 1, skipped: 0 }, name);
    assert.deepEqual(read(await control.getXml()), { flag: false, extent: ours, text: '' }, `${name}: bound here`);
    assert.ok(bytesEqual(await bytesOfBlip(pkg, control), base64Decode(control.xmlMapping.customXmlNode.text)), `${name}: the node's picture`);
    if (word.extent) assert.ok(bytesEqual(await bytesOfBlip(pkg, control), await bytesOfBlip(await saved.parentBody.part.package, saved)), `${name}: Word's image`);
  }
});
