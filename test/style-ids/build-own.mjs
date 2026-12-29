// The Word round core-ts-own-styles (CR-002 section 72.8): this package's own output for documents whose built-in
// styles have German ids, for Word to open, save and draw. docx4j's output by the same rule went through Word in the
// rounds styleids-w2 and styleids-w3. Run by hand after a build:
//
//   node test/style-ids/build-own.mjs <directory>
//
// The files hold the time of the run and random paragraph ids, so what Word was given is what is committed, not what
// a second run writes.
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { WordprocessingMLPackage } from '../../dist/index.mjs';

const read = async (name) => new Uint8Array(await readFile(new URL(name, import.meta.url)));

/** Everything that adds a style: `styles.ensure`, and the writers that ensure their own on save. */
async function edited(name) {
  const pkg = await WordprocessingMLPackage.load(await read(name));
  await pkg.styles.ensure(['Heading2', 'Heading3', 'Quote', 'ListBullet', 'ListNumber']);
  const body = await pkg.getBody();
  const say = (text, styleId) => {
    const paragraph = body.insertParagraph(text, 'End');
    if (styleId !== undefined) paragraph.styleId = styleId;
    return paragraph;
  };
  say('Added: no style named.');
  say('Added: Heading2, by its English id.', 'Heading2');
  say('Added: Heading3.', 'Heading3');
  say('Added: Quote.', 'Quote');
  say('Added: ListBullet, one.', 'ListBullet');
  say('Added: ListBullet, two.', 'ListBullet');
  say('Added: ListNumber, one.', 'ListNumber');
  say('Added: ListNumber, two.', 'ListNumber');
  say('Added: a link.').getRange().hyperlink = 'https://example.com/';
  body.insertTable(2, 2, 'End', [['Added: a cell', 'another'], ['a third', 'a fourth']]);
  await say('Added: a comment on this.').getRange().insertComment('Added: the comment.');
  say('').getRange('End').insertContentControl('PlainText').placeholderText = 'Added: a placeholder';
  const [section] = await pkg.getSections();
  section.getHeader('Primary').insertParagraph('Added: the header.', 'End');
  return pkg.save();
}

/** b0-german.docx with a List Bullet of its own, `Aufzhlungszeichen`, whose list level names it, and a copy of it. */
async function ownList() {
  const pkg = await WordprocessingMLPackage.load(await read('b0-german.docx'));
  await pkg.styles.ensure('ListBullet');
  const { style } = await pkg.getMainDocumentPart().styleDefinitionsPart.getContents();
  style.find((s) => s.styleId === 'ListBullet').styleId = 'Aufzhlungszeichen';
  (await pkg.numberingDefinitionsPart.getContents()).abstractNum[0].lvl[0].pStyle.val = 'Aufzhlungszeichen';
  const again = await WordprocessingMLPackage.load(await pkg.save());
  await again.styles.ensure('ListBullet');
  const body = await again.getBody();
  for (const id of ['Aufzhlungszeichen', 'ListBullet', 'Aufzhlungszeichen']) body.insertParagraph(`Added: ${id}.`, 'End').styleId = id;
  return again.save();
}

const out = process.argv[2];
if (out === undefined) throw new Error('usage: node test/style-ids/build-own.mjs <directory>');
await mkdir(out, { recursive: true });
for (const [name, bytes] of [
  ['o1-b0-before', await read('b0-german.docx')],
  ['o2-b0-edited', await edited('b0-german.docx')],
  ['o3-b0-own-list', await ownList()],
  ['o4-word-before', await read('german-word2019.docx')],
  ['o5-word-edited', await edited('german-word2019.docx')],
]) {
  await writeFile(join(out, `${name}.docx`), bytes);
  console.log(name, bytes.length);
}
