// CR-039: Word's defaults where a package states none, the port of docx4j CR-085. Its `DocumentDefaultsTest` and
// `StyleFallbacksTest` mirrored on its 59 probes (word-defaults/docx4j/, with a SHA-1 manifest), its
// `ThemelessScriptFontsTest` on Word check 85's ten (word-defaults/build.mjs), each read through the resolver, the fonts
// and the content API, and held to what Word drew (docx4j's `WordDefaultsPdfTest` and `StyleFallbacksPdfTest`; CR-039
// section 4.1).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { strToU8, strFromU8, unzipSync, zipSync } from 'fflate';
import {
  WordprocessingMLPackage, DocumentDefaults, PropertyResolver, toEnglish, defaultEastAsiaLanguageSetting,
  WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS, WORD_DEFAULT_CELL_MARGIN_TWIPS, unmarshalNode, parseXml,
} from '../dist/index.mjs';
import { plain } from './helpers.mjs';
import { check85Probes, PROBES, SCRIPTS } from './word-defaults/build.mjs';

const dir = new URL('word-defaults/docx4j/', import.meta.url);
const read = async (name) => new Uint8Array(await readFile(new URL(name, dir)));
const load = async (file) => WordprocessingMLPackage.load(await read(`${file}.docx`));
const partNames = (pkg) => [...pkg.parts.values()].map((p) => String(p.partName)).sort();
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

test('the probes are docx4j\'s', async () => {
  const { files } = JSON.parse(await readFile(new URL('manifest.json', dir), 'utf8'));
  assert.equal(files.length, 59);
  for (const { name, sha1 } of files) assert.equal(createHash('sha1').update(await read(name)).digest('hex'), sha1, name);
});

// ---------------------------------------------------------------- the defaults

const TNR = 'Times New Roman';
/** file, the default text's face as Word drew it, w:sz, w:after, w:line, whether each of Word's defaults stands in. */
const form = (file, face, sz, after, line, runAbsent, paragraphAbsent) => ({ file, face, sz, after, line, runAbsent, paragraphAbsent });
const absent = (file, face) => form(file, face, 24, 160, 278, true, true);
const FORMS = [
  // no styles part: the 2023 theme, the 2013 theme, no theme; mode 12; no settings part; the document alone
  absent('wdd01-nostyles', 'Aptos'), absent('wdd02-nostyles-2013', 'Calibri'), absent('wdd03-nostyles-notheme', 'Aptos'),
  absent('wdd04-nostyles-mode12', 'Aptos'), absent('wdd05-nostyles-nosettings', 'Aptos'), absent('wdd06-document-only', 'Aptos'),
  // a styles part without w:docDefaults
  absent('wdd07-nodefaults', 'Aptos'), absent('wdd08-nodefaults-2013', 'Calibri'), absent('wdd09-nodefaults-notheme', 'Aptos'),
  absent('wdd10-nodefaults-mode12', 'Aptos'), absent('wdd11-empty-styles', 'Aptos'), absent('wdd12-empty-docdefaults', 'Aptos'),
  // present but empty: the standard's
  form('wdd13-empty-rpr-ppr', TNR, 20, undefined, undefined, false, false),
  absent('wdd14-bare-normal', 'Aptos'),
  // the controls: Word 365's defaults stated, the standard's stated
  form('wdd15-word365', 'Aptos', 24, 160, 278, false, false), form('wdd16-standard', TNR, 20, 0, 240, false, false),
  // no theme part at compatibility modes 11, 12, 14 and 15; the 2013 theme at mode 12
  absent('wdd17-nostyles-notheme-mode11', 'Aptos'), absent('wdd18-nostyles-notheme-mode12', 'Aptos'),
  absent('wdd19-nostyles-notheme-mode14', 'Aptos'), absent('wdd20-nostyles-2013-mode12', 'Calibri'), absent('wdd21-nostyles-notheme-mode15', 'Aptos'),
  // per element: one present, the other absent
  form('wdd22-rpr-only', TNR, 20, 160, 278, false, true), form('wdd23-ppr-only', 'Aptos', 24, undefined, undefined, true, false),
  // present means the element is there, whatever it holds
  form('wdd24-childless-both', TNR, 20, undefined, undefined, false, false), form('wdd25-childless-rpr', TNR, 20, undefined, undefined, false, false),
  form('wdd26-childless-ppr', TNR, 20, undefined, undefined, false, false), form('wdd27-lang-only', TNR, 20, 160, 278, false, true),
  // a Normal style over Word's defaults
  form('wdd28-normal-size', 'Aptos', 28, 160, 278, true, true), form('wdd29-normal-spacing', 'Aptos', 24, 0, 240, true, true),
  // theme references stated, with no theme part
  form('wdd30-theme-refs-notheme', 'Aptos', 24, 160, 278, false, false), form('wdd31-theme-refs-nosize-notheme', 'Aptos', 20, 160, 278, false, true),
  // with a header and a footer; a default table style named Normal Table
  absent('wdd32-nostyles-hf', 'Aptos'), absent('wdd33-nodefaults-hf', 'Aptos'),
  form('wdd34-word365-hf', 'Aptos', 24, 160, 278, false, false), form('wdd35-tablenormal-bare', 'Aptos', 24, 160, 278, false, false),
  form('wdd36-tablenormal-108', 'Aptos', 24, 160, 278, false, false),
];

test('the rule itself: per element, Word\'s where it is absent, as it stands where it is there', async () => {
  for (const f of FORMS) {
    const styles = await (await load(f.file)).getMainDocumentPart().styleDefinitionsPart?.readContents();
    for (const d of [DocumentDefaults.of(styles), DocumentDefaults.of(styles?.docDefaults)]) {
      assert.equal(d.statesRunDefaults, !f.runAbsent, f.file);
      assert.equal(d.statesParagraphDefaults, !f.paragraphAbsent, f.file);
      if (f.runAbsent) {
        assert.deepEqual(plain(d.rPr()), plain(DocumentDefaults.wordRunDefaults()), f.file);
        assert.equal(d.rPr().lang, undefined, `${f.file}: the language stays unstated (D4)`);
      }
      if (f.paragraphAbsent) assert.deepEqual(plain(d.pPr()), plain(DocumentDefaults.wordParagraphDefaults()), f.file);
      // copies: nothing a caller does reaches the next answer, or the styles part
      const mine = d.rPr();
      mine.b = {};
      (mine.sz ??= {}).val = 99;
      assert.equal(d.rPr().b, undefined);
      assert.notEqual(d.rPr().sz?.val, 99);
    }
  }
  const { rFonts, kern, sz, szCs } = DocumentDefaults.wordRunDefaults();
  assert.deepEqual([rFonts.asciiTheme, rFonts.hAnsiTheme, rFonts.eastAsiaTheme, rFonts.cstheme, kern.val, sz.val, szCs.val],
    ['minorHAnsi', 'minorHAnsi', 'minorEastAsia', 'minorBidi', 2, 24, 24]);
  const { spacing } = DocumentDefaults.wordParagraphDefaults();
  assert.deepEqual([spacing.before, spacing.after, spacing.line, spacing.lineRule], [undefined, 160, 278, 'auto']);
});

test('present but empty states nothing', async () => {
  for (const file of ['wdd13-empty-rpr-ppr', 'wdd24-childless-both', 'wdd25-childless-rpr', 'wdd26-childless-ppr']) {
    const d = DocumentDefaults.of(await (await load(file)).getMainDocumentPart().styleDefinitionsPart.readContents());
    assert.deepEqual([d.rPr().sz, d.rPr().rFonts, d.pPr().spacing], [undefined, undefined, undefined], file);
  }
});

test('through the resolver and the fonts, with nothing added to the package', async () => {
  for (const f of FORMS) {
    const pkg = await load(f.file);
    const before = partNames(pkg);
    const resolver = await pkg.getPropertyResolver();
    // a paragraph with no properties of its own, as every paragraph of the probes is
    assert.equal(resolver.getEffectiveRPr(undefined, undefined).sz.val, f.sz, `${f.file} w:sz`);
    const { spacing } = resolver.getEffectivePPr(undefined);
    assert.deepEqual([spacing?.after, spacing?.line], [f.after, f.line], `${f.file} w:spacing`);
    const main = pkg.getMainDocumentPart();
    assert.equal((await main.getRunFontSelector()).defaultFont, f.face, `${f.file} face`);
    assert.ok((await main.fontsInUse()).has(f.face), `${f.file}: ${f.face} among the fonts in use`);
    assert.deepEqual(partNames(pkg), before, f.file);
    assert.equal(main.styleDefinitionsPart?.isUnmarshalled ?? false, false, f.file);
  }
});

/** What Word drew: the face, the size (its 10 pt is drawn at 10.08), the line pitch, the space after past one pitch. */
const WORDS_DEFAULTS = ['Aptos', 12, 16.96, 8.02];
const STANDARD = [TNR, 10.08, 11.54, -0.26];
const DRAWN = {
  'wdd01-nostyles': WORDS_DEFAULTS, 'wdd03-nostyles-notheme': WORDS_DEFAULTS, 'wdd07-nodefaults': WORDS_DEFAULTS, 'wdd32-nostyles-hf': WORDS_DEFAULTS,
  'wdd22-rpr-only': [TNR, 10.08, 13.32, 7.8], 'wdd23-ppr-only': ['Aptos', 12, 14.65, -0.01],
  'wdd13-empty-rpr-ppr': STANDARD, 'wdd24-childless-both': STANDARD, 'wdd35-tablenormal-bare': WORDS_DEFAULTS,
  'wdd29-normal-spacing': ['Aptos', 12, 14.65, -0.01], 'wdd15-word365': ['Aptos', 12, 16.97, 7.99], 'wdd16-standard': STANDARD,
};

test('Font and Paragraph read what Word 365 drew', async () => {
  // the height of a line set single, which Word's line pitch is a multiple of
  const single = { Aptos: 14.65, [TNR]: 11.54 };
  for (const [file, [face, size, pitch, after]] of Object.entries(DRAWN)) {
    const pkg = await load(file);
    await pkg.getMainDocumentPart().getRunFontSelector();
    const p = (await pkg.getBody()).paragraphs.find((q) => q.text === 'A short paragraph.');
    assert.equal(p.font.name, face, file);
    assert.ok(Math.abs(p.font.size - size) < 0.1, `${file}: ${p.font.size} pt, Word ${size}`);
    assert.ok(Math.abs(p.spaceAfter - after) < 0.3, `${file}: ${p.spaceAfter} pt after, Word ${after}`);
    const line = p.lineSpacing || 12;   // 0 where nothing states it: single
    assert.ok(Math.abs((line / 12) * single[face] - pitch) < 0.3, `${file}: line spacing ${line}, Word's pitch ${pitch}`);
  }
});

const firstTable = async (pkg) => (await pkg.getBody()).tables[0]?.element.value;
const sideMargins = (resolver, tblPr) => {
  const { left, right, top, bottom } = resolver.getEffectiveTableStyle(tblPr).tblPr.tblCellMar;
  assert.deepEqual([top?.w ?? 0, bottom?.w ?? 0], [0, 0]);
  return [left.w, right.w];
};

test('a table\'s cell margins: 10 twips where there is no built-in Normal Table, else its 108', async () => {
  assert.deepEqual([WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS, WORD_DEFAULT_CELL_MARGIN_TWIPS], [10, 108]);
  let tables = 0;
  for (const f of FORMS) {
    const pkg = await load(f.file);
    const tbl = await firstTable(pkg);
    if (tbl === undefined) continue;
    tables++;
    const expected = /^wdd3[56]/.test(f.file) ? 108 : 10;
    assert.deepEqual(sideMargins(await pkg.getPropertyResolver(), tbl.tblPr), [expected, expected], f.file);
  }
  assert.ok(tables >= 30, `probes with a table: ${tables}`);
});

const style = async (xml) => (await unmarshalNode(parseXml(`<w:styles xmlns:w="${W}">${xml}</w:styles>`))).value.style[0];

test('a table style added later is seen', async () => {
  const pkg = await load('wdd07-nodefaults');
  const styles = await pkg.getMainDocumentPart().styleDefinitionsPart.getContents();
  const resolver = await pkg.getPropertyResolver();
  assert.deepEqual(sideMargins(resolver), [10, 10]);
  (styles.style ??= []).push(await style('<w:style w:type="table" w:styleId="Mine"><w:name w:val="Mine"/></w:style>'));
  assert.deepEqual(sideMargins(resolver), [10, 10], 'neither the default nor Normal Table (wps04)');
  styles.style.push(await style('<w:style w:type="table" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>'));
  assert.deepEqual(sideMargins(resolver), [108, 108]);
});

test('an edit still brings the styles part it needs, and the resolver is then over it', async () => {
  const pkg = await load('wdd01-nostyles');
  const reading = await pkg.getPropertyResolver();
  assert.equal(pkg.getMainDocumentPart().styleDefinitionsPart, undefined);
  assert.equal(reading.getEffectiveRPr(undefined, undefined).sz.val, 24);
  await pkg.styles.ensure('Heading1');
  const styles = await pkg.getMainDocumentPart().styleDefinitionsPart.getContents();
  assert.ok(styles.style.some((s) => s.styleId === 'Heading1'));
  const again = await WordprocessingMLPackage.load(await pkg.save());
  assert.ok((await again.getMainDocumentPart().styleDefinitionsPart.readContents()).style.some((s) => s.styleId === 'Heading1'));
});

// ---------------------------------------------------------------- the three style rules

/** probe, the default paragraph style's id (undefined: none), the face and size Word drew the unstyled text in. */
const DEFAULT_PARAGRAPH_STYLE = [
  ['wnd01-normal-unmarked', 'Normal', 'Arial', 28],                   // not marked: by its name
  ['wnd02-normal-unmarked-custom', undefined, TNR, 20],               // .. but not a custom style
  ['wnd03-normal-unmarked-nodefaults', 'Normal', 'Arial', 28],        // .. with no w:docDefaults
  ['wnd04-id-normal-name-other', undefined, TNR, 20],                 // the id Normal, another name: not it
  ['wnd05-name-normal-id-other', 'BodyCopy', 'Arial', 28],            // the name Normal, another id: it
  ['wnd06-other-marked', 'BodyCopy', 'Georgia', 24],                  // a marked default wins
  ['wnd07-other-first', 'Normal', 'Arial', 28],                       // the styles' order doesn't matter
  ['wnd08-normal-marked', 'Normal', 'Arial', 28],                     // the control
  ['wnd09-normal-marked-zero', 'Normal', 'Arial', 28],                // w:default="0" is not marked
  ['wnd10-normal-unmarked-mode12', 'Normal', 'Arial', 28],            // nor does the mode matter
];
/** The PDF's sizes for w:sz 20, 24, 28 and 32. */
const DRAWN_SIZE = { 20: 10.08, 24: 12, 28: 13.92, 32: 16.08 };

test('A: the default paragraph style is the marked one, else the one named Normal which isn\'t custom', async () => {
  for (const [file, id, face, sz] of DEFAULT_PARAGRAPH_STYLE) {
    const pkg = await load(file);
    const bytes = await read(`${file}.docx`);
    const resolver = await pkg.getPropertyResolver();
    assert.equal(resolver.getDefaultParagraphStyleId(), id, file);
    assert.equal(resolver.paragraphStyleIdFor(undefined), id, file);
    const main = pkg.getMainDocumentPart();
    await main.getRunFontSelector();
    const p = (await pkg.getBody()).paragraphs[1];
    assert.equal(p.text, 'A short paragraph.', file);
    assert.equal(p.p.pPr, undefined, file);
    assert.deepEqual([p.font.name, p.font.size], [face, sz / 2], file);
    assert.ok(Math.abs(p.font.size - DRAWN_SIZE[sz]) < 0.1, file);
    if (id !== undefined) assert.ok((await main.getStylesInUse()).has(id), `${file}: in use`);
    assert.ok((await main.fontsInUse()).has(face), `${file}: its face is among the fonts in use`);
    // a read: nothing is marked in the package
    assert.deepEqual(unzipSync(await pkg.save())['word/styles.xml'], unzipSync(bytes)['word/styles.xml'], file);
  }
});

/** probe, the side margins in twips that Word's text position shows. */
const CELL_MARGINS = [
  ['wcs01-normaltable-builtin-0', 108],     // the default, named Normal Table, stating 0: the built-in
  ['wcs02-normaltable-custom-0', 0],        // .. custom: as written
  ['wcs03-normaltable-custom-300', 300],
  ['wcs04-normaltable-custom0-0', 108],     // w:customStyle="0" is not custom
  ['wcs05-named-custom-0', 0],              // the table names a custom style named Normal Table: as written
  ['wcs06-named-builtin-0', 108],           // the table names the built-in, another style being the default
  ['wcs07-alias-custom-0', 0],              // "Table Normal", custom: as written
  ['wcs08-no-table-style', 10],             // no table style at all
  ['wps01-pstyle-char', 10], ['wps02-pstyle-char-linked', 10], ['wps03-pstyle-missing', 10],
  ['wps04-pstyle-table', 10],               // a table style which is neither the default nor Normal Table; the table names none
  ['wps05-pstyle-linked', 10], ['wnd01-normal-unmarked', 10], ['wnd06-other-marked', 10],
];

test('B: Word\'s built-in Normal Table is the one of that name which isn\'t custom', async () => {
  for (const [file, margin] of CELL_MARGINS) {
    const pkg = await load(file);
    const tbl = await firstTable(pkg);
    assert.equal(tbl.TYPE_NAME, 'org_docx4j_wml.Tbl', file);
    assert.deepEqual(sideMargins(await pkg.getPropertyResolver(), tbl.tblPr), [margin, margin], file);
  }
  const is = async (attributes, name = '<w:name w:val="Normal Table"/>') =>
    PropertyResolver.isBuiltInNormalTable(await style(`<w:style w:type="table" ${attributes} w:styleId="TableNormal">${name}</w:style>`));
  assert.deepEqual([await is(''), await is('w:customStyle="0"'), await is('w:customStyle="1"'), await is('', '<w:name w:val="Table Normal"/>'), await is('', '')],
    [true, true, false, false, false]);
  assert.equal(PropertyResolver.isBuiltInNormalTable(undefined), false);
});

/** probe, the paragraph style its paragraphs resolve to, and the face, w:sz and italic Word drew. */
const PSTYLE = [
  ['wps01-pstyle-char', 'Normal', 'Arial', 28, false],            // a character style
  ['wps02-pstyle-char-linked', 'Normal', 'Arial', 28, false],     // .. linked to a paragraph style
  ['wps03-pstyle-missing', 'Normal', 'Arial', 28, false],         // no such style
  ['wps04-pstyle-table', 'Normal', 'Arial', 28, false],           // a table style
  ['wps05-pstyle-linked', 'Big', 'Courier New', 32, true],        // the paragraph style itself
];

test('C: a w:pStyle naming no paragraph style is the default paragraph style', async () => {
  for (const [file, id, face, sz, italic] of PSTYLE) {
    const pkg = await load(file);
    const resolver = await pkg.getPropertyResolver();
    const main = pkg.getMainDocumentPart();
    await main.getRunFontSelector();
    const p = (await pkg.getBody()).paragraphs[1];
    assert.equal(resolver.paragraphStyleIdFor(p.p.pPr.pStyle.val), id, file);
    assert.deepEqual([p.font.name, p.font.size, p.font.bold, p.font.italic], [face, sz / 2, false, italic], file);
    assert.ok(Math.abs(p.font.size - DRAWN_SIZE[sz]) < 0.1, file);
    assert.equal(p.spaceAfter, 0, `${file}: the default style's paragraph properties too`);
    // the default style is in use, so its face is offered to the mapper (docx4j 7fec31c53)
    assert.ok((await main.getStylesInUse()).has(id), file);
    assert.ok((await main.fontsInUse()).has(face), file);
  }
  const resolver = await (await load('wps05-pstyle-linked')).getPropertyResolver();
  assert.deepEqual([undefined, '', 'Big', 'BigChar', 'NoSuchStyle'].map((id) => resolver.paragraphStyleIdFor(id)), ['Normal', 'Normal', 'Big', 'Normal', 'Normal']);
  assert.equal((await (await load('wnd04-id-normal-name-other')).getPropertyResolver()).paragraphStyleIdFor(undefined), undefined);
  // a style with no w:type is a paragraph style
  const styles = { style: [await style('<w:style w:styleId="Untyped"><w:name w:val="Untyped"/></w:style>')] };
  assert.equal(PropertyResolver.fromSource({ styles }).paragraphStyleIdFor('Untyped'), 'Untyped');
});

test('a paragraph with no style at all, under a table style\'s size exception, is sized as the defaults are (docx4j 77d96dad5)', async () => {
  const table = '<w:tbl><w:tblPr><w:tblStyle w:val="T"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>';
  const tbl = (await unmarshalNode(parseXml(`<w:body xmlns:w="${W}">${table}</w:body>`))).value.content[0].value;
  const at = async (tableSize, docDefaults) => {
    const t = `<w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:rPr>${tableSize}<w:b/></w:rPr></w:style>`;
    const styles = (await unmarshalNode(parseXml(`<w:styles xmlns:w="${W}">${docDefaults}${t}</w:styles>`))).value;
    const resolver = PropertyResolver.fromSource({ styles });   // no settings part: mode 12, where the exception applies
    const [tr] = tbl.content;
    const context = resolver.tableContext(tbl).forParagraph(tr.value ?? tr, (tr.value ?? tr).content[0].value, undefined);
    return resolver.getEffectiveRPr(undefined, undefined, context).sz.val;
  };
  assert.equal(await at('<w:sz w:val="16"/>', ''), 16);
  assert.equal(await at('', ''), 24, 'Word\'s 12 pt');
  assert.equal(await at('', '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>'), 22);
});

// ---------------------------------------------------------------- the script fonts (D2, Word check 85)

/** Word's East Asian and right-to-left faces under each w:themeFontLang, the same with a theme part and without. */
const FACES = {
  none: ['Yu Mincho', TNR], 'ja-ar': ['Yu Mincho', 'Arial'], 'zhcn-he': ['DengXian', 'Arial'], ko: ['Malgun Gothic', TNR], zhtw: ['PMingLiU', TNR],
};
const SCRIPT_INDEX = Object.fromEntries(SCRIPTS.map(([label], i) => [label, i]));

/** The document font of each paragraph's first character, by its English name. */
async function facesOf(bytes, configure) {
  const pkg = await WordprocessingMLPackage.load(bytes);
  configure?.(pkg);
  await pkg.getPropertyResolver();
  const selector = await pkg.getMainDocumentPart().getRunFontSelector();
  const { body } = await pkg.getMainDocumentPart().readContents();
  return body.content.map((el) => {
    const p = el.value ?? el;
    const run = p.content[0].value ?? p.content[0];
    const spans = selector.spans(p.pPr, run.rPr, (run.content[0].value ?? run.content[0]).value);
    return toEnglish(spans[0].documentFont) ?? spans[0].documentFont;
  });
}

test('East Asian and right-to-left text takes the 2023 theme\'s faces by w:themeFontLang, with a theme part or without', async () => {
  const probes = check85Probes();
  assert.equal(Object.keys(PROBES).length, 10);
  for (const name of Object.keys(PROBES)) {
    const [eastAsian, bidi] = FACES[name.replace(/^85.-(no)?theme-/, '')];
    const faces = await facesOf(probes[`${name}.docx`]);
    assert.equal(faces[SCRIPT_INDEX.Latin], 'Aptos', name);
    // Hangul under another language's face is drawn in Batang, a glyph fallback: the document font is the face all the same
    for (const script of ['Japanese', 'Simplified Chinese', 'Traditional Chinese', 'Korean']) assert.equal(faces[SCRIPT_INDEX[script]], eastAsian, `${name} ${script}`);
    for (const script of ['Arabic', 'Hebrew']) assert.equal(faces[SCRIPT_INDEX[script]], bidi, `${name} ${script}`);
  }
});

test('the East Asian language where w:themeFontLang names none is the package\'s to choose', async () => {
  const probes = check85Probes();
  const korean = SCRIPT_INDEX.Korean;
  const of = (language) => (pkg) => { pkg.fonts.defaultEastAsiaLanguage = language; };
  for (const name of ['85a-notheme-none', '85f-theme-none']) {
    assert.equal((await facesOf(probes[`${name}.docx`], of('ko-KR')))[korean], 'Malgun Gothic', name);
    assert.equal((await facesOf(probes[`${name}.docx`], of('')))[korean], 'Aptos', `${name}: none, so the theme's own empty a:ea answers`);
    assert.equal((await facesOf(probes[`${name}.docx`], of(undefined)))[korean], 'Yu Mincho', `${name}: the process-wide setting`);
  }
  assert.equal((await facesOf(probes['85e-notheme-zhtw.docx'], of('ko-KR')))[korean], 'PMingLiU', 'a language the document states stands');

  assert.equal(defaultEastAsiaLanguageSetting(), 'ja-JP');
  try {
    defaultEastAsiaLanguageSetting('zh-CN');
    assert.equal((await facesOf(probes['85a-notheme-none.docx']))[korean], 'DengXian');
  } finally {
    defaultEastAsiaLanguageSetting('ja-JP');
  }
  const pkg = await WordprocessingMLPackage.load(probes['85a-notheme-none.docx']);
  pkg.fonts.defaultEastAsiaLanguage = 'ko-KR';
  assert.equal((await pkg.clone()).fonts.defaultEastAsiaLanguage, 'ko-KR', 'clone() carries it');
});

test('a themeless package\'s Latin faces don\'t depend on its languages, and a stated w:cs stands under an empty theme slot', async () => {
  const probe = check85Probes()['85a-notheme-none.docx'];
  const entries = unzipSync(probe);
  const edit = (name, from, to) => { entries[name] = strToU8(strFromU8(entries[name]).replace(from, to)); };
  edit('word/settings.xml', '</w:settings>', '<w:themeFontLang w:val="ja-JP" w:eastAsia="ja-JP"/></w:settings>');
  edit('word/document.xml', '<w:rtl/>', '<w:rFonts w:cs="David"/><w:rtl/>');
  const faces = await facesOf(zipSync(entries));
  assert.equal(faces[SCRIPT_INDEX.Latin], 'Aptos');
  assert.equal(faces[SCRIPT_INDEX.Arabic], 'David');
});
