// CR-037 phase 1: a relationship to a binary part the package doesn't hold, read and saved as docx4j does. A binary part a
// relationship names and the container lacks is read as absent at every value of `repair` (D1, D6), said once on pkg.warnings and
// in the text model as package.missing_part (D3), its bytes a PartContentMissingException (D4), and a save leaves it out, its
// relationship written as the package had it (D9) and any Override the source had kept (D5). Whether a missing part is XML or
// binary is its relationship's type alone (D10 (c), section 4.1.1's list), and a missing XML part is still refused at the load
// until D2's own section. The rounds are in test/missing-parts/: docx4j-76's dx17-mp-w1 (opens), check 83 and check 84 (Word's
// opens and saves), each with a SHA-1 manifest; build.mjs writes check 83's and 84's probes byte for byte.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync, mkdtempSync, existsSync, rmSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { dirname, join } from 'node:path';
import { tmpdir } from 'node:os';
import { fileURLToPath } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  OpcPackage, WordprocessingMLPackage, Texts, PlainText, MarkdownExporter, Inspect, TextWarning, TextResult, REPAIR_MODES,
  BinaryPart, ImagePart, OleObjectBinaryPart, AlternativeFormatInputPart, PartContentMissingException, Docx4JException,
  XML_PART_RELATIONSHIP_TYPES, isXmlPartRelationship, addImagePart, find, base64Decode, base64Encode,
} from '../dist/index.mjs';
import { DirectoryPartStore, DirectoryPartSink } from '../dist/node/index.mjs';
import { check83Probes, check84Probes, check83Jobs, check84Jobs, DX17 } from './missing-parts/build.mjs';
import { pngOf, bytesEqual } from './helpers.mjs';

// A part is compared by identity (assert.ok(a === b)), never by assert.equal: a failing assertion would print the part, and so its
// whole package graph, which took 21 GB on 2026-12-23.

const here = dirname(fileURLToPath(import.meta.url));
const dir = join(here, 'missing-parts');
const sha1 = (bytes) => createHash('sha1').update(bytes).digest('hex');
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const P83 = await check83Probes();
const P84 = await check84Probes();
const dx17 = (name) => new Uint8Array(readFileSync(join(dir, 'dx17-mp-w1', `${name}.docx`)));
const word = (check, job) => new Uint8Array(readFileSync(join(dir, check, `${job}.word.docx`)));
const wordText = (check, job) => readFileSync(join(dir, check, `${job}.utf8.txt`), 'utf8').replace(/^﻿/, '').replace(/\s+/g, ' ').trim();
const textOf = async (pkg, options) => PlainText.of(await Texts.of(pkg, options)).replace(/\s+/g, ' ').trim();
const entries = (zip) => unzipSync(zip);
const entry = (zip, name) => {
  const e = entries(zip)[name];
  return e === undefined ? undefined : strFromU8(e);
};

/**
 * Every probe that holds a binary part the container lacks: its part's name, the class this package reads it as, its content
 * type, and the relationships naming it as `package.missing_part`'s detail gives them (section 4.1).
 */
const ABSENT = {
  '83a-img-null': ['/word/NULL', ImagePart, 'application/octet-stream', `/word/document.xml rIdX ${R}image NULL`],
  '83b-img-null-ref': ['/word/NULL', ImagePart, 'application/octet-stream', `/word/document.xml rIdX ${R}image NULL`],
  '83c-img-null-header': ['/word/NULL', ImagePart, 'application/octet-stream', `/word/header1.xml rIdX ${R}image NULL`],
  '83d-ole-bin': ['/word/embeddings/oleObject9.bin', OleObjectBinaryPart, 'application/vnd.openxmlformats-officedocument.oleObject', `/word/document.xml rIdX ${R}oleObject embeddings/oleObject9.bin`],
  '83e-ole-ref': ['/word/embeddings/oleObject9.bin', OleObjectBinaryPart, 'application/vnd.openxmlformats-officedocument.oleObject', `/word/document.xml rIdX ${R}oleObject embeddings/oleObject9.bin`],
  // D7: no content type under a relationship of no known type, binary, where docx4j refuses it
  '83f-custom-bin': ['/word/foo.bin', BinaryPart, 'application/octet-stream', '/word/document.xml rIdX http://example.com/rel/x foo.bin'],
  // D10's shape 2: an altChunk is binary whatever its content type; the registry's class, by the relationship
  '84e-chunk-xhtml-ref': ['/word/chunk.xhtml', AlternativeFormatInputPart, 'application/xhtml+xml', `/word/document.xml rIdX ${R}aFChunk chunk.xhtml`],
  '84f-chunk-xhtml': ['/word/chunk.xhtml', AlternativeFormatInputPart, 'application/xhtml+xml', `/word/document.xml rIdX ${R}aFChunk chunk.xhtml`],
  '84g-chunk-rtf-ref': ['/word/chunk.rtf', AlternativeFormatInputPart, 'application/rtf', `/word/document.xml rIdX ${R}aFChunk chunk.rtf`],
  // D10's shape 3: an unknown relationship type is binary whatever the name or content type; the registry's XML part made a BinaryPart
  '84h-custom-xml-none': ['/word/custom.xml', BinaryPart, 'application/octet-stream', '/word/document.xml rIdX http://example.com/rel/x custom.xml'],
  '84i-custom-xml-default': ['/word/custom.xml', BinaryPart, 'application/xml', '/word/document.xml rIdX http://example.com/rel/x custom.xml'],
  'mp-05-image-rel': ['/word/media/missing.png', ImagePart, 'image/png', `/word/document.xml rIdI ${R}image media/missing.png`],
  'mp-06-image-ref': ['/word/media/missing.png', ImagePart, 'image/png', `/word/document.xml rIdI ${R}image media/missing.png`],
  'mp-07-thumb': ['/docProps/thumbnail.jpeg', ImagePart, 'image/jpeg', '/ rIdT http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail docProps/thumbnail.jpeg'],
};

/** Every probe whose missing part is XML by its relationship type, refused at the load until D2's section: the part named. */
const REFUSED = {
  '83g-notes-pair': '/word/footnotes.xml',
  // D10's shape 1: a header or notes relationship is XML whatever its target's content type or name
  '84a-header-bin-ref': '/word/header1.bin',
  '84c-header-none-ref': '/word/header1',
  '84d-footnotes-bin-ref': '/word/footnotes.bin',
  'mp-01-footnotes-rel': '/word/footnotes.xml',
  'mp-02-footnotes-ref': '/word/footnotes.xml',
  'mp-03-header-rel': '/word/header9.xml',
  'mp-04-header-ref': '/word/header9.xml',
};

const CONTROLS = ['83-00-control', '84-00-control', '84b-header-bin-present', 'mp-00-control'];

/** A probe's bytes by its name. */
function probe(name) {
  return P83[`${name}.docx`] ?? P84[`${name}.docx`] ?? dx17(name);
}

test('CR-037: the rounds are as their manifests have them, and build.mjs writes the probes Word was given, byte for byte', () => {
  for (const d of ['check83', 'check84', 'dx17-mp-w1']) {
    const manifest = JSON.parse(readFileSync(join(dir, d, 'manifest.json'), 'utf8'));
    for (const f of manifest.files) assert.equal(sha1(readFileSync(join(dir, d, f.name))), f.sha1, `${d}/${f.name}`);
    assert.deepEqual(readdirSync(join(dir, d)).filter((n) => n !== 'manifest.json').sort(), manifest.files.map((f) => f.name).sort(), d);
  }
  for (const [check, probes, jobs] of [['check83', P83, check83Jobs], ['check84', P84, check84Jobs]]) {
    const manifest = JSON.parse(readFileSync(join(dir, check, 'manifest.json'), 'utf8'));
    assert.deepEqual(manifest.inputFiles.map((f) => f.job), jobs.map(([name]) => name), check);
    for (const f of manifest.inputFiles) {
      const bytes = probes[f.input] ?? readFileSync(join(dir, 'dx17-mp-w1', f.input));
      assert.equal(sha1(bytes), f.sha1, `${check} ${f.job}`);
    }
  }
  assert.deepEqual(DX17.map((n) => n.slice(0, 5)), ['mp-01', 'mp-02', 'mp-03', 'mp-04', 'mp-05', 'mp-06', 'mp-07']);
});

test('CR-037 section 4.1.1 (D10 (c)): the XML relationship types are REQ-209\'s list, and only they', () => {
  assert.equal(XML_PART_RELATIONSHIP_TYPES.size, 58, '56 of Part 1 (12, 20, 11, 9 and 4 by section, each once) and 2 of Part 2');
  for (const t of ['header', 'footer', 'footnotes', 'endnotes', 'styles', 'numbering', 'settings', 'customXml', 'customXmlProps', 'theme', 'chart', 'worksheet', 'slide', 'officeDocument', 'extended-properties', 'custom-properties']) {
    assert.ok(isXmlPartRelationship(R + t), t);
  }
  assert.ok(isXmlPartRelationship('http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties'));
  assert.ok(isXmlPartRelationship('http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature'));
  for (const t of ['aFChunk', 'control', 'customProperty', 'oleObject', 'package', 'image', 'audio', 'video', 'font', 'printerSettings', 'vmlDrawing', 'mailMergeRecipientData', 'recipientData', 'hyperlink']) {
    assert.ok(!isXmlPartRelationship(R + t), t);
  }
  assert.ok(!isXmlPartRelationship('http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail'));
  assert.ok(!isXmlPartRelationship('http://schemas.microsoft.com/office/2011/relationships/commentsExtended'));
  assert.ok(!isXmlPartRelationship('http://schemas.microsoft.com/office/2011/relationships/people'));
  assert.ok(!isXmlPartRelationship('http://example.com/rel/x'));
});

test('CR-037 D1, D6: each binary part the container lacks is read as absent at every value of repair, said once, repaired none', async () => {
  for (const [name, [partName, cls, contentType, detail]] of Object.entries(ABSENT)) {
    for (const repair of [undefined, ...REPAIR_MODES]) {
      const pkg = await WordprocessingMLPackage.load(probe(name), { repair });
      const part = pkg.getPart(partName);
      assert.ok(part instanceof cls && part.constructor === cls, `${name} ${repair}: ${part?.constructor.name}`);
      assert.equal(part.absent, true, name);
      assert.equal(part.isLoaded, false, name);
      assert.equal(part.contentType, contentType, name);
      assert.ok(part.relationshipsPart === undefined, `${name}: a part that isn't there has no relationships part`);
      assert.deepEqual(pkg.missingParts.map((m) => [m.code, m.partName, m.detail]), [['package.missing_part', partName, detail]], `${name} ${repair}`);
      assert.deepEqual(pkg.warnings.filter((w) => w.code === 'package.missing_part'), pkg.missingParts, name);
      assert.match(pkg.missingParts[0].message, /not in the package, so read as absent \(REQ-209\)$/);
      assert.equal(pkg.repaired, 'none', `${name}: Word's reading, not a repair (REQ-207)`);
      for (const other of pkg.parts) if (other !== part) assert.ok(!(other instanceof BinaryPart && other.absent), `${name}: ${other.partName}`);
    }
  }
});

test('CR-037 D2, D10: a missing XML part, a header or notes relationship whatever its target\'s type, is refused at every value until D2\'s section', async () => {
  for (const [name, partName] of Object.entries(REFUSED)) {
    for (const repair of [undefined, ...REPAIR_MODES]) {
      await assert.rejects(WordprocessingMLPackage.load(probe(name), { repair }),
        (e) => e instanceof Docx4JException && e.message.includes(`cannot find part ${partName} from rel`), `${name} ${repair}`);
    }
  }
  // the main part too, whatever names it (REQ-321)
  const control = entries(probe('83-00-control'));
  delete control['word/document.xml'];
  await assert.rejects(OpcPackage.load(zipSync(control)), /cannot find part \/word\/document\.xml/);
});

test('CR-037: the controls, 84b\'s present header served as octet-stream among them, read with no missing part', async () => {
  for (const name of CONTROLS) {
    const pkg = await WordprocessingMLPackage.load(probe(name));
    assert.deepEqual(pkg.missingParts, [], name);
    assert.ok(![...pkg.parts].some((p) => p instanceof BinaryPart && p.absent), name);
  }
  // 84b's header, present, is a BinaryPart here (section 3.4's finding outside D10), read with no warning
  const pkg = await WordprocessingMLPackage.load(probe('84b-header-bin-present'));
  assert.ok(pkg.getPart('/word/header1.bin') instanceof BinaryPart);
});

test('CR-037 section 8: entry names written with backslashes stay refused (out of scope; Word reads them, check 83\'s 83h and 83i)', async () => {
  await assert.rejects(WordprocessingMLPackage.load(probe('83h-backslash-all')), /_rels\/\.rels appears to be missing/);
  await assert.rejects(WordprocessingMLPackage.load(probe('83i-backslash-word')), /cannot find part \/word\/document\.xml/);
});

test('CR-037 D4: an absent part\'s bytes are a PartContentMissingException in docx4j\'s words, naming the relationship; setBytes makes it present', async () => {
  const pkg = await WordprocessingMLPackage.load(probe('mp-07-thumb'));
  const thumb = pkg.getPart('/docProps/thumbnail.jpeg');
  await assert.rejects(thumb.getBytes(), (e) => e instanceof PartContentMissingException && e instanceof Docx4JException
    && e.partName === '/docProps/thumbnail.jpeg'
    && e.message.startsWith('/docProps/thumbnail.jpeg has no content') && e.message.includes('no entry docProps/thumbnail.jpeg')
    && e.message.includes('rIdT in /_rels/.rels names it'));
  const header = await WordprocessingMLPackage.load(probe('83c-img-null-header'));
  await assert.rejects(header.getPart('/word/NULL').getBytes(), /rIdX in \/word\/_rels\/header1\.xml\.rels names it, but the package's source has no entry word\/NULL/);

  const jpeg = Uint8Array.of(0xff, 0xd8, 0xff, 0xd9);
  thumb.setBytes(jpeg);
  assert.equal(thumb.absent, false);
  assert.deepEqual(await thumb.getBytes(), jpeg);
});

// ------------------------------------------------------------------ docx4j's MissingPartSaveTest, mirrored

/** docx4j's `withMissingParts()`: a new package of one paragraph, a thumbnail relationship whose part the zip lacks, the jpeg Default. */
async function withMissingThumbnail() {
  const pkg = await WordprocessingMLPackage.createPackage();
  (await pkg.getBody()).insertParagraph('One paragraph.', 'End');
  const files = entries(await pkg.save());
  files['_rels/.rels'] = strToU8(strFromU8(files['_rels/.rels']).replace('</Relationships>',
    '<Relationship Id="rIdThumb" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail" Target="docProps/thumbnail.jpeg"/></Relationships>'));
  const types = strFromU8(files['[Content_Types].xml']);
  files['[Content_Types].xml'] = strToU8(types.includes('Extension="jpeg"') ? types : types.replace('</Types>', '<Default Extension="jpeg" ContentType="image/jpeg"/></Types>'));
  return zipSync(files);
}

test('docx4j MissingPartSaveTest.partsTheZipLacksAreNotWrittenTheirRelationshipsKept', async () => {
  for (const docx of [await withMissingThumbnail(), probe('mp-07-thumb')]) {
    const pkg = await WordprocessingMLPackage.load(docx);
    const saved = await pkg.save();
    assert.equal(entry(saved, 'docProps/thumbnail.jpeg'), undefined);
    assert.ok(entry(saved, '_rels/.rels').includes('docProps/thumbnail.jpeg'));
    assert.deepEqual(pkg.lastSave.absent, ['/docProps/thumbnail.jpeg']);
    const again = await WordprocessingMLPackage.load(saved);
    assert.ok((await again.getMainDocumentPart().getContents()) !== undefined);
    assert.equal(again.getPart('/docProps/thumbnail.jpeg').absent, true);
  }
});

test('docx4j MissingPartSaveTest.aMissingPartsBytesAreANamedException', async () => {
  const pkg = await WordprocessingMLPackage.load(await withMissingThumbnail());
  const thumbnail = pkg.getPart('/docProps/thumbnail.jpeg');
  assert.ok(thumbnail instanceof BinaryPart);
  await assert.rejects(thumbnail.getBytes(), (e) => e instanceof PartContentMissingException
    && e.message.startsWith('/docProps/thumbnail.jpeg has no content') && e.message.includes('no entry docProps/thumbnail.jpeg'));
});

test('docx4j MissingPartSaveTest\'s XML cases (a missing footnotes part or header, a custom XML store\'s properties): refused here, D2 (b) until its section, where docx4j reads them since 6e937442f', async () => {
  for (const name of ['mp-01-footnotes-rel', 'mp-02-footnotes-ref', 'mp-03-header-rel', 'mp-04-header-ref']) {
    await assert.rejects(WordprocessingMLPackage.load(probe(name)), /cannot find part/, name);
  }
  // aStoreWhosePropertiesPartIsMissingLoads: customXmlProps is on section 4.1.1's list
  const files = entries(probe('83-00-control'));
  files['word/_rels/document.xml.rels'] = strToU8(strFromU8(files['word/_rels/document.xml.rels']).replace('</Relationships>',
    `<Relationship Id="rIdStore" Type="${R}customXml" Target="../customXml/item1.xml"/></Relationships>`));
  files['customXml/item1.xml'] = strToU8('<data xmlns="urn:example">x</data>');
  files['customXml/_rels/item1.xml.rels'] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}customXmlProps" Target="itemProps1.xml"/></Relationships>`);
  await assert.rejects(WordprocessingMLPackage.load(zipSync(files)), /cannot find part \/customXml\/itemProps1\.xml/);
});

test('docx4j MissingPartSaveTest.aMissingPartGivenContentIsSaved, for a binary part: written, and read again as present', async () => {
  const pkg = await WordprocessingMLPackage.load(await withMissingThumbnail());
  const thumb = pkg.getPart('/docProps/thumbnail.jpeg');
  thumb.setBytes(Uint8Array.of(0xff, 0xd8, 0xff, 0xd9));
  const saved = await pkg.save();
  assert.ok(entries(saved)['docProps/thumbnail.jpeg'] !== undefined);
  assert.deepEqual(pkg.lastSave.absent, []);
  const again = await WordprocessingMLPackage.load(saved);
  assert.equal(again.getPart('/docProps/thumbnail.jpeg').absent, false);
  assert.deepEqual(again.missingParts, []);
  assert.deepEqual(await again.getPart('/docProps/thumbnail.jpeg').getBytes(), Uint8Array.of(0xff, 0xd8, 0xff, 0xd9));
});

test('docx4j MissingPartSaveTest.toADirectoryMissingPartsAreNotWrittenEither', async () => {
  for (const docx of [await withMissingThumbnail(), probe('83b-img-null-ref'), probe('83e-ole-ref')]) {
    const pkg = await WordprocessingMLPackage.load(docx);
    const out = mkdtempSync(join(tmpdir(), 'core-ts-missing-'));
    try {
      await pkg.saveTo(new DirectoryPartSink(out));
      assert.ok(existsSync(join(out, 'word', 'document.xml')));
      for (const name of pkg.missingParts.map((m) => m.partName)) assert.ok(!existsSync(join(out, ...name.slice(1).split('/'))), name);
      const again = await WordprocessingMLPackage.load(await DirectoryPartStore.open(out));
      assert.deepEqual(again.missingParts.map((m) => m.partName), pkg.missingParts.map((m) => m.partName));
    } finally {
      rmSync(out, { recursive: true, force: true });
    }
  }
});

test('docx4j MissingPartSaveTest.asFlatOpcMissingPartsAreNotWrittenEither; and a flat OPC package read so (CR-037 section 6)', async () => {
  for (const docx of [await withMissingThumbnail(), probe('83b-img-null-ref'), probe('84e-chunk-xhtml-ref')]) {
    const pkg = await WordprocessingMLPackage.load(docx);
    const flat = await pkg.saveFlatOpc();
    assert.ok(flat.includes('pkg:name="/word/document.xml"'));
    for (const m of pkg.missingParts) assert.ok(!flat.includes(`pkg:name="${m.partName}"`), m.partName);
    // read back: the flat OPC package names the part and holds no pkg:part for it, so it is absent again, and said
    const again = await WordprocessingMLPackage.load(flat);
    assert.deepEqual(again.missingParts.map((m) => [m.partName, m.detail]), pkg.missingParts.map((m) => [m.partName, m.detail]));
    assert.equal(again.getPart(pkg.missingParts[0].partName).absent, true);
  }
});

// ------------------------------------------------------------------ the save (section 4.3)

/** A relationships part's relationships, as [Id, Type, Target, TargetMode], in order. */
const relationshipsOf = (bytes) => [...strFromU8(bytes).matchAll(/<Relationship\b([^>]*?)\/?>/g)].map(([, attrs]) => ['Id', 'Type', 'Target', 'TargetMode']
  .map((a) => new RegExp(`\\b${a}="([^"]*)"`).exec(attrs)?.[1]));

test('CR-037 D9, D5: a save leaves the part out, writes every relationship as the package had it, keeps the source\'s Override and adds none', async () => {
  for (const name of Object.keys(ABSENT)) {
    const source = probe(name);
    const pkg = await WordprocessingMLPackage.load(source);
    const [partName] = ABSENT[name];
    const saved = await pkg.save();
    const before = entries(source);
    const after = entries(saved);
    assert.equal(after[partName.slice(1)], undefined, name);
    assert.deepEqual(pkg.lastSave.absent, [partName], name);
    // a relationships part is marshalled on every save (its attributes in this package's order), so its relationships are compared
    for (const [n, bytes] of Object.entries(before)) {
      if (n.includes('_rels/')) assert.deepEqual(relationshipsOf(after[n]), relationshipsOf(bytes), `${name}: ${n}`);
    }
    const override = (zip) => strFromU8(zip['[Content_Types].xml']).includes(`PartName="${partName}"`);
    assert.equal(override(after), override(before), `${name}: the Override as the source had it`);
    // the saved package reads the same part, the same way
    const again = await WordprocessingMLPackage.load(saved);
    assert.equal(again.getPart(partName).constructor, ABSENT[name][1], name);
    assert.deepEqual(again.missingParts.map((m) => m.detail), pkg.missingParts.map((m) => m.detail), name);
  }
  // 84e's Override, the only probe with one for its missing part, is kept
  assert.ok(entry(await (await WordprocessingMLPackage.load(probe('84e-chunk-xhtml-ref'))).save(), '[Content_Types].xml').includes('PartName="/word/chunk.xhtml"'));
});

test('CR-037: an edited save leaves it out too, and an untouched save rewrites no part that holds a DOCTYPE (CR-033 D4)', async () => {
  const pkg = await WordprocessingMLPackage.load(probe('83b-img-null-ref'));
  (await pkg.getBody()).insertParagraph('Edited.', 'End');
  const saved = await pkg.save();
  assert.equal(entries(saved)['word/NULL'], undefined);
  assert.ok(entry(saved, 'word/_rels/document.xml.rels').includes('Target="NULL"'));
  assert.match(await textOf(await WordprocessingMLPackage.load(saved)), /Missing part probe\. Edited\.$/);

  // a DOCTYPE in the settings part, which Word opens (xml.doctype): an untouched save copies it, the absent part no edit
  const files = entries(probe('83a-img-null'));
  const settings = strFromU8(files['word/settings.xml']);
  files['word/settings.xml'] = strToU8(settings.replace(/(<\?xml[^>]*\?>)/, '$1<!DOCTYPE w:settings>'));
  const withDoctype = zipSync(files);
  const untouched = await WordprocessingMLPackage.load(withDoctype);
  const out = await untouched.save();
  assert.deepEqual(untouched.lastSave.doctypes, []);
  assert.ok(bytesEqual(entries(out)['word/settings.xml'], files['word/settings.xml']));
});

test('CR-037 section 4.3: clone() goes through a save, so the clone has the same absent part, said', async () => {
  const pkg = await WordprocessingMLPackage.load(probe('83c-img-null-header'));
  const copy = await pkg.clone();
  assert.equal(copy.getPart('/word/NULL').absent, true);
  assert.deepEqual(copy.missingParts, pkg.missingParts);
});

test('CR-037: a second relationship to the same absent part finds it, and is in the one warning\'s detail', async () => {
  const files = entries(probe('83b-img-null-ref'));
  files['word/_rels/document.xml.rels'] = strToU8(strFromU8(files['word/_rels/document.xml.rels']).replace('</Relationships>',
    `<Relationship Id="rIdY" Type="${R}image" Target="NULL"/></Relationships>`));
  const pkg = await WordprocessingMLPackage.load(zipSync(files));
  assert.equal(pkg.missingParts.length, 1);
  assert.equal(pkg.missingParts[0].detail, `/word/document.xml rIdX ${R}image NULL\n/word/document.xml rIdY ${R}image NULL`);
  assert.deepEqual(pkg.getPart('/word/NULL').sourceRelationships.map((r) => r.id), ['rIdX', 'rIdY']);
  assert.match(pkg.missingParts[0].message, /named by 2 relationships/);
});

test('CR-037 section 4.1.1: an absent part is no part to a shortcut typed as an XML part (a missing commentsExtended part)', async () => {
  const files = entries(probe('83-00-control'));
  files['word/_rels/document.xml.rels'] = strToU8(strFromU8(files['word/_rels/document.xml.rels']).replace('</Relationships>',
    '<Relationship Id="rIdCx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/></Relationships>'));
  files['[Content_Types].xml'] = strToU8(strFromU8(files['[Content_Types].xml']).replace('</Types>',
    '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/></Types>'));
  const pkg = await WordprocessingMLPackage.load(zipSync(files));
  const part = pkg.getPart('/word/commentsExtended.xml');
  assert.ok(part instanceof BinaryPart && part.constructor === BinaryPart && part.absent);
  assert.ok(pkg.getMainDocumentPart().commentsExtendedPart === undefined);
  const saved = await pkg.save();
  assert.equal(entries(saved)['word/commentsExtended.xml'], undefined);
  assert.ok(entry(saved, '[Content_Types].xml').includes('PartName="/word/commentsExtended.xml"'), 'the Override as the source had it');
});

// ------------------------------------------------------------------ the readers (section 4.2)

test('CR-037 section 4.2: the text model reads a missing picture as a picture with no image, and says package.missing_part (REQ-209, REQ-801)', async () => {
  for (const name of Object.keys(ABSENT)) {
    const pkg = await WordprocessingMLPackage.load(probe(name));
    const result = await Texts.of(pkg, { include: ['headers'] });
    const [partName, , , detail] = ABSENT[name];
    assert.deepEqual(result.warnings.filter((w) => w.kind === TextWarning.PACKAGE_MISSING_PART).map((w) => w.toJSON()),
      [{ kind: 'package.missing_part', address: undefined, selector: partName, detail }], name);
    assert.equal(result.metadata[TextResult.REPAIRED], 'none', name);
  }
  const pkg = await WordprocessingMLPackage.load(probe('mp-06-image-ref'));
  const runs = (await Texts.of(pkg)).blocks.flatMap((b) => b.runs);
  const image = runs.find((r) => r.kind === 'IMAGE');
  assert.ok(image.image.part === pkg.getPart('/word/media/missing.png'), 'the part, as docx4j\'s model gives it');
  assert.equal(await MarkdownExporter.export(pkg), 'Missing part probe.![Picture 1]()\n', "REQ-703's ![alt]()");
  assert.equal(await MarkdownExporter.export(await WordprocessingMLPackage.load(probe('83b-img-null-ref'))), 'Missing part probe.\n\n![Picture 1]()\n');
});

test("CR-037 section 4.2: InlinePicture takes an absent image as none, getBase64 refusing as for a linked image", async () => {
  for (const name of ['83b-img-null-ref', 'mp-06-image-ref']) {
    const pkg = await WordprocessingMLPackage.load(probe(name));
    const [picture] = (await pkg.getBody()).inlinePictures;
    assert.ok(picture.imagePart() === undefined, name);
    assert.equal(picture.imageFormat, 'Unsupported', name);
    await assert.rejects(picture.getBase64(), /This picture has no image part \(a linked or missing image\)/, name);
  }
});

test('CR-037 section 4.2: insertOoxml of a package whose picture names a missing image copies it as absent, its relationship kept, no Override', async () => {
  const source = await WordprocessingMLPackage.load(probe('83b-img-null-ref'));
  const flat = await source.saveFlatOpc();
  const target = await WordprocessingMLPackage.createPackage();
  const body = await target.getBody();
  await body.insertOoxml(flat, 'End');
  const saved = await target.save();
  const rels = entry(saved, 'word/_rels/document.xml.rels');
  const absent = [...target.parts].filter((p) => p instanceof BinaryPart && p.absent);
  assert.equal(absent.length, 1);
  const copy = absent[0];
  // the flat OPC package gives the missing part no content type, so the copy is a plain binary part, under the image relationship
  assert.ok(copy instanceof BinaryPart);
  const rel = copy.sourceRelationship;
  assert.equal(rel.type, `${R}image`);
  assert.ok(rels.includes(`Id="${rel.id}" Target="NULL"`));
  assert.equal(entries(saved)[copy.partName.name.slice(1)], undefined);
  assert.ok(!entry(saved, '[Content_Types].xml').includes(`PartName="${copy.partName.name}"`));
  assert.ok(entry(saved, 'word/document.xml').includes(`r:embed="${rel.id}"`));
  assert.deepEqual(target.lastSave.absent, [copy.partName.name]);
});

test('CR-037 section 4.2: the picture pass leaves a mapped picture control whose image is missing, as for no image', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = await pkg.getBody();
  const blue = pngOf(6, 3, [0, 0, 255]);
  const data = pkg.customXmlParts.add(`<data><logo>${blue}</logo></data>`);
  await pkg.customXmlParts.load();
  const p = body.insertParagraph('', 'End');
  p.insertInlinePictureFromBase64(pngOf(4, 3, [255, 0, 0]), 'End');
  const control = p.insertContentControl('Picture');
  control.xmlMapping.setMapping('/data/logo', '', data);
  const changed = addImagePart(pkg.getMainDocumentPart(), pngOf(400, 3, [0, 128, 0]));
  for (const blip of find(control.sdt.sdtContent, 'org_docx4j_dml.CTBlip')) blip.embed = changed.relId;
  const files = entries(await pkg.save());
  const imageName = changed.imagePart.partName.name.slice(1);
  assert.ok(files[imageName] !== undefined);
  delete files[imageName];
  const again = await WordprocessingMLPackage.load(zipSync(files));
  await again.customXmlParts.load();
  assert.equal(again.getPart(changed.imagePart.partName.name).absent, true);
  assert.deepEqual(await again.customXmlParts.updateFromContentControls(), { bound: 1, updated: 0, skipped: 1 });
  assert.equal(again.customXmlParts.getItem(data.id).selectSingleNode('/data/logo').text, blue);
});

test('CR-037 section 4.2: the inspector reads around an absent part, its findings docx4j 17.3.10\'s on every probe both read', async () => {
  // docx4j VERSION_17_3_10 at 8697542b6, Inspect.of on each probe (CR-037 section 10): the kinds and their parts, in order
  const DOCX4J = {
    '83a-img-null': ['part.unknown@/word/NULL'],
    '83b-img-null-ref': ['alt_text.name@/word/document.xml', 'part.unknown@/word/NULL'],
    '83c-img-null-header': ['header_footer@/word/header1.xml', 'alt_text.name@/word/header1.xml', 'part.unknown@/word/NULL'],
    '83d-ole-bin': [],
    '84i-custom-xml-default': [],
    'mp-05-image-rel': [],
    'mp-06-image-ref': ['alt_text.name@/word/document.xml'],
    'mp-07-thumb': [],
  };
  const kinds = (inspection) => inspection.findings.map((f) => f.kind + (f.location?.part ? `@${f.location.part}` : ''));
  for (const [name, expected] of Object.entries(DOCX4J)) {
    const inspection = await Inspect.of(await WordprocessingMLPackage.load(probe(name)));
    assert.equal(inspection.status, 'COMPLETE', name);
    assert.deepEqual(kinds(inspection), expected, name);
  }
  // docx4j throws PartContentMissingException on these (a w:object's binary, an altChunk's chunk); here the inspection goes on, a
  // missing chunk an unreadable one (CR-037 section 10, reported to docx4j)
  const ole = await Inspect.of(await WordprocessingMLPackage.load(probe('83e-ole-ref')));
  assert.deepEqual([ole.status, kinds(ole)], ['COMPLETE', ['object.embedded@/word/embeddings/oleObject9.bin']]);
  for (const name of ['84e-chunk-xhtml-ref', '84f-chunk-xhtml', '84g-chunk-rtf-ref']) {
    const chunk = await Inspect.of(await WordprocessingMLPackage.load(probe(name)));
    const part = ABSENT[name][0];
    assert.deepEqual([chunk.status, kinds(chunk), JSON.parse(JSON.stringify(chunk.skipped))], ['PARTIAL', [`altchunk@${part}`], [{ reason: 'unreadable', location: `|${part}|` }]], name);
  }
});

// ------------------------------------------------------------------ Word's saves (sections 3.2 and 3.4)

test("CR-037 sections 3.2, 3.4: Word's saves read as Word's text; those keeping a relationship to Target=\"NULL\" read it as absent", async () => {
  const NULL_KEPT = ['83b-img-null-ref', '83c-img-null-header', '83f-custom-bin', '84h-custom-xml-none', '84i-custom-xml-default'];
  // the jobs whose Word save holds notes Word's repair made (D2's ground) are read elsewhere
  const NOTES = ['83-mp-02', '84d-footnotes-bin-ref'];
  for (const [check, jobs] of [['check83', check83Jobs], ['check84', check84Jobs]]) {
    for (const [job] of jobs) {
      const pkg = await WordprocessingMLPackage.load(word(check, job));
      assert.deepEqual(pkg.missingParts.map((m) => m.partName), NULL_KEPT.includes(job) ? ['/word/NULL'] : [], job);
      if (NOTES.includes(job)) continue;
      const expected = wordText(check, job);
      // 83c's header follows the body in Word's text file
      const text = job === '83c-img-null-header' ? `${await textOf(pkg)} Header.` : await textOf(pkg);
      assert.equal(text, expected, job);
      // and saved here as Word saved it: nothing written for the absent part, the relationship as Word wrote it
      const saved = await pkg.save();
      if (NULL_KEPT.includes(job)) assert.equal(entries(saved)['word/NULL'], undefined, job);
    }
  }
});

test("CR-037: the probes Word opened silently read with the probe's text, as Word's text has it", async () => {
  for (const name of Object.keys(ABSENT)) {
    const job = name.startsWith('mp-') ? `83-${name.slice(0, 5)}` : name;
    const check = job.startsWith('84') ? 'check84' : 'check83';
    const pkg = await WordprocessingMLPackage.load(probe(name));
    const text = name === '83c-img-null-header' ? `${await textOf(pkg)} Header.` : await textOf(pkg);
    assert.equal(text, wordText(check, job), name);
  }
});
