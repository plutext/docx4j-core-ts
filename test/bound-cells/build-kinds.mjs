// The Word round core-ts-bound-kinds (CR-002 section 73): a bound control of each kind no round had, round two paragraphs and round
// a cell of two. docx4j-python's rounds cr049-w0 to -w2 had `w:text`, `w:richText` and untyped controls bound by
// w:dataBinding; these are a drop-down list, a combo box, a date, a check box, and Word's own rich-text binding,
// w15:dataBinding, to a node holding plain text. Run by hand:
//
//   node test/bound-cells/build-kinds.mjs <directory>
//
// which writes <directory>/<name>.docx, the same bytes each time. Each is w0/tc-one.docx with another body and node.
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const ATTRIBUTES = `w:prefixMappings="xmlns:ns0='urn:check56'" w:xpath="/ns0:check56[1]/ns0:value1[1]" w:storeItemID="{56565656-5656-4565-8565-565656565656}"`;
const ITEMS = '<w:listItem w:displayText="Shown" w:value="v1"/><w:listItem w:displayText="Other" w:value="v2"/>';
/** Each kind: its w:sdtPr elements, its node's text, and what a control showing that value holds. */
const KINDS = {
  text: { binding: 'w', type: '<w:text/>', value: 'NEWVALUE', shown: 'NEWVALUE' },   // measured: repaired (cr049-w0, block-two), the round's known answer
  list: { binding: 'w', type: `<w:dropDownList>${ITEMS}</w:dropDownList>`, value: 'v1', shown: 'Shown' },
  combo: { binding: 'w', type: `<w:comboBox>${ITEMS}</w:comboBox>`, value: 'v1', shown: 'Shown' },
  date: { binding: 'w', type: '<w:date><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="en-US"/><w:storeMappedDataAs w:val="date"/><w:calendar w:val="gregorian"/></w:date>', value: '2026-12-29', shown: '29 December 2026' },
  check: { binding: 'w', type: '<w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>', value: 'true', shown: '\u2612' },
  w15: { binding: 'w15', type: '', value: 'NEWVALUE', shown: 'NEWVALUE' },
};

const p = (text, jc) => `<w:p><w:pPr><w:jc w:val="${jc}"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const sdt = (kind, content) => `<w:sdt><w:sdtPr><w:alias w:val="Bound"/><w:tag w:val="bound"/><w:id w:val="49001"/><${kind.binding}:dataBinding ${ATTRIBUTES}/>${kind.type}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
/** One paragraph, two, or two where the first shows the node's value: what a fill that writes the first alone leaves. */
const PARAGRAPHS = {
  one: () => p('OLD1', 'center'),
  two: () => p('OLD1', 'center') + p('OLD2', 'right'),
  same: (kind) => p(kind.shown, 'center') + p('KEEP2', 'right'),
};

/** The files, by name: the control's place, how many paragraphs, and its kind. */
export const FILES = Object.fromEntries([
  ...['list', 'combo', 'date', 'check', 'w15'].flatMap((kind) => [['block', 'one', kind], ['block', 'two', kind], ['tc', 'two', kind]]),
  ['tc', 'one', 'w15'],
  ...['list', 'w15'].flatMap((kind) => [['block', 'same', kind], ['tc', 'same', kind]]),
  ['block', 'two', 'text'],
].map(([place, count, kind]) => [`${place}-${count}-${kind}`, { place, count, kind }]));

const base = async () => unzipSync(new Uint8Array(await readFile(new URL('w0/tc-one.docx', import.meta.url))));

export async function buildFile(name) {
  const { place, count, kind: kindName } = FILES[name];
  const kind = KINDS[kindName];
  const entries = await base();
  const xml = strFromU8(entries['word/document.xml']);
  const cell = xml.match(/<w:sdtContent><w:tc>(<w:tcPr>.*?<\/w:tcPr>)/)[1];
  const content = PARAGRAPHS[count](kind);
  let out = place === 'tc'
    ? xml.replace(/<w:sdt>.*<\/w:sdt>/s, () => sdt(kind, `<w:tc>${cell}${content}</w:tc>`))
    : xml.replace(/<w:tbl>.*<\/w:tbl>/s, () => sdt(kind, content));
  out = out.replace('Before tc-one.', `Before ${name}.`).replace('<w:document ', '<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    + 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15" ');
  entries['word/document.xml'] = strToU8(out);
  entries['customXml/item1.xml'] = strToU8(strFromU8(entries['customXml/item1.xml']).replace('NEWVALUE', kind.value));
  return zipSync(entries, { mtime: new Date(2026, 11, 30) });
}

if (process.argv[1]?.endsWith('build-kinds.mjs')) {
  const out = process.argv[2];
  if (out === undefined) throw new Error('usage: node test/bound-cells/build-kinds.mjs <directory>');
  await mkdir(out, { recursive: true });
  for (const name of Object.keys(FILES)) await writeFile(join(out, `${name}.docx`), await buildFile(name));
  console.log(`${Object.keys(FILES).length} files in ${out}`);
}
