#!/usr/bin/env node
// @docx4j/core-ts's adapter for open-agreements/docx-platform-tests, adapter protocol version 1 (CR-023): one operation on one
// document, as the suite's runner calls it. README.md says what is this package's API and what is glue.
//
//   node run-adapter.mjs --protocol-version 1 --operation op.json --input in.docx --output out.docx
//
// Exit 0: the output is written. 1: an error, on stderr. 2: declined, the reason as one line on stdout, nothing written.
// 3: another protocol version.
import { readFile, writeFile } from 'node:fs/promises';
import { pathToFileURL } from 'node:url';
import { WordprocessingMLPackage } from '@docx4j/core-ts';

const PROTOCOL = '1';

/** An operation, or an input to one, that this package has no operation for: exit code 2. */
export class Declined extends Error {}

/** Office JS's `Word.ListNumbering` for the `w:numFmt` values it has. */
const LIST_NUMBERING = { decimal: 'Arabic', upperRoman: 'UpperRoman', lowerRoman: 'LowerRoman', upperLetter: 'UpperLetter', lowerLetter: 'LowerLetter', none: 'None' };

/** The compatibility modes Word has: Word 2003, 2007, 2010, and 2013 and later. */
const COMPATIBILITY_MODES = new Set([11, 12, 14, 15]);

/** The first occurrence of a text, in document order. A caret starts one of Word's Find codes, so one meant literally is doubled. */
function firstOf(body, text) {
  const [hit] = body.search(text.replaceAll('^', '^^'), { matchCase: true });
  if (!hit) throw new Error(`no paragraph contains ${JSON.stringify(text)}`);
  return hit;
}

function tableAt(body, index) {
  const table = body.tables[index];
  if (!table) throw new Error(`the body has ${body.tables.length} table(s), so none at index ${index}`);
  return table;
}

/** A row the table has: the content API's calls take fewer rows than asked for without a word. */
function rowAt(table, index) {
  const row = table.rows[index];
  if (!row) throw new Error(`the table has ${table.rows.length} row(s), so none at index ${index}`);
  return row;
}

/** `runFormatting` on a paragraph's or a range's font; the content API's size is in points. */
function format(font, { bold, italic, fontSizeHalfPoints } = {}) {
  if (bold !== undefined) font.bold = bold;
  if (italic !== undefined) font.italic = italic;
  if (fontSizeHalfPoints !== undefined) font.size = fontSizeHalfPoints / 2;
}

/** Operations on a new document: the input is not read. */
const COMPOSE = {
  async composeDocumentWithParagraphs({ paragraphDescriptorList }) {
    const pkg = await WordprocessingMLPackage.createPackage();
    const body = await pkg.getBody();
    for (const { paragraphText, runFormatting } of paragraphDescriptorList) format(body.insertParagraph(paragraphText, 'End').font, runFormatting);
    return pkg;
  },
  async composeDocumentWithTable({ tableCellTextRows: rows }) {
    if (rows.length === 0 || rows.some((row) => row.length === 0 || row.length !== rows[0].length)) throw new Declined('a table is made with the same number of cells in every row');
    const pkg = await WordprocessingMLPackage.createPackage();
    (await pkg.getBody()).insertTable(rows.length, rows[0].length, 'End', rows);
    return pkg;
  },
  async composeDocumentWithHyperlink({ hyperlinkDisplayText, hyperlinkTargetUrl }) {
    const pkg = await WordprocessingMLPackage.createPackage();
    (await pkg.getBody()).insertParagraph(hyperlinkDisplayText, 'End').getRange('Content').hyperlink = hyperlinkTargetUrl;
    return pkg;
  },
  async composeDocumentWithHeaderText({ headerText, bodyText }) {
    const pkg = await WordprocessingMLPackage.createPackage();
    (await pkg.getBody()).insertParagraph(bodyText, 'End');
    const [section] = await pkg.getSections();
    section.getHeader('Primary').insertText(headerText, 'Replace');
    return pkg;
  },
  async composeDocumentWithNumberedList({ listItemTexts, numberFormat, itemLevels = [] }) {
    const numbering = LIST_NUMBERING[numberFormat];
    if (!numbering && numberFormat !== 'bullet') throw new Declined(`no list numbering for w:numFmt ${numberFormat}`);
    const pkg = await WordprocessingMLPackage.createPackage();
    const body = await pkg.getBody();
    let list;
    for (const [i, text] of listItemTexts.entries()) {
      const paragraph = body.insertParagraph(text, 'End');
      const level = itemLevels[i] ?? 0;
      list ??= await paragraph.startNewList();
      if (numbering) list.setLevelNumbering(level, numbering); else list.setLevelBullet(level, 'Solid');
      paragraph.attachToList(list.id, level);
    }
    return pkg;
  },
  async composeDocumentWithCompatibilityMode({ compatibilityMode, bodyText }) {
    if (!COMPATIBILITY_MODES.has(compatibilityMode)) throw new Declined(`Word has no compatibility mode ${compatibilityMode}`);
    const pkg = await WordprocessingMLPackage.createPackage({ compatibilityMode: String(compatibilityMode) });
    (await pkg.getBody()).insertParagraph(bodyText, 'End');
    return pkg;
  },
};

/** Operations on the input document. */
const EDIT = {
  acceptAllTrackedChanges: (pkg) => pkg.acceptAllRevisions(),
  rejectAllTrackedChanges: (pkg) => pkg.rejectAllRevisions(),
  replaceFirstTextOccurrence: (_, body, { findText, replaceText }) => { firstOf(body, findText).insertText(replaceText, 'Replace'); },
  formatFirstTextOccurrence: (_, body, { findText, runFormatting }) => { format(firstOf(body, findText).font, runFormatting); },
  appendParagraphWithText: (_, body, { paragraphText, runFormatting }) => { format(body.insertParagraph(paragraphText, 'End').font, runFormatting); },
  insertParagraphAfterAnchorText: (_, body, { anchorText, paragraphText }) => { firstOf(body, anchorText).paragraph.insertParagraph(paragraphText, 'After'); },
  appendTableRow: (_, body, { tableIndex, cellTexts }) => {
    const table = tableAt(body, tableIndex);
    const columns = table.element.value.tblGrid?.gridCol?.length ?? 0;
    if (cellTexts.length > columns) throw new Declined(`${cellTexts.length} cell texts for a table of ${columns} column(s)`);
    table.addRows('End', 1, [cellTexts]);
  },
  deleteTableRowAtIndex: (_, body, { tableIndex, rowIndex }) => { rowAt(tableAt(body, tableIndex), rowIndex).delete(); },
  setTableCellText: (_, body, { tableIndex, rowIndex, columnIndex, replacementCellText }) => {
    const cell = rowAt(tableAt(body, tableIndex), rowIndex).cells[columnIndex];
    if (!cell) throw new Error(`the row has no cell at index ${columnIndex}`);
    cell.value = replacementCellText;
  },
  mergeTableCellsInRow: () => { throw new Declined('no operation here merges table cells'); },
  addCommentOnFirstTextOccurrence: async (pkg, body, { anchorText, commentText, commentAuthorName, commentAuthorInitials }) => {
    pkg.author = { name: commentAuthorName, ...(commentAuthorInitials ? { initials: commentAuthorInitials } : {}) };
    await firstOf(body, anchorText).insertComment(commentText);
  },
  removeAllComments: async (pkg, body) => {
    for (const comment of await body.getComments()) await comment.delete();
    const left = (await pkg.mainDocumentPart.commentsPart?.getContents())?.comment?.length ?? 0;
    if (left > 0) throw new Declined(`${left} comment(s) not anchored in the main document's body: only a body's comments are listed here`);
  },
  applyParagraphStyleToAnchor: async (pkg, body, { anchorText, paragraphStyleId }) => {
    const paragraph = firstOf(body, anchorText).paragraph;
    const styles = await pkg.mainDocumentPart.styleDefinitionsPart?.getContents();
    let id = paragraphStyleId;
    if (!styles?.style?.some((style) => style.styleId === id && (style.type ?? 'paragraph') === 'paragraph')) {
      id = (await pkg.styles.idFor(id)) ?? id;
      await pkg.styles.ensure(id);   // one of Word's built-in styles; any other the document lacks is an error
    }
    paragraph.styleId = id;
  },
  applyNumberingToAnchorParagraph: (_, body, { anchorText, numberingInstanceId, indentationLevel }) => { firstOf(body, anchorText).paragraph.attachToList(numberingInstanceId, indentationLevel); },
  setDefaultFooterText: async (pkg, _, { footerText }) => {
    const [section] = await pkg.getSections();
    section.getFooter('Primary').insertText(footerText, 'Replace');
  },
};

/** Runs one operation: the output package's bytes. `Declined` where this package has no operation for it. */
export async function run(operation, input) {
  const name = operation.operationName;
  if (Object.hasOwn(COMPOSE, name)) return (await COMPOSE[name](operation)).save();
  if (!Object.hasOwn(EDIT, name)) throw new Declined(`unknown operation ${name}`);
  const pkg = await WordprocessingMLPackage.load(input);
  await EDIT[name](pkg, await pkg.getBody(), operation);
  return pkg.save();
}

async function main(args) {
  const option = (name) => { const at = args.indexOf(`--${name}`); return at < 0 ? undefined : args[at + 1]; };
  if (option('protocol-version') !== PROTOCOL) {
    console.error(`this adapter speaks protocol version ${PROTOCOL}, not ${option('protocol-version')}`);
    return 3;
  }
  try {
    const [operation, input, output] = ['operation', 'input', 'output'].map((name) => option(name) ?? (() => { throw new Error(`--${name} is missing`); })());
    const bytes = await run(JSON.parse(await readFile(operation, 'utf8')), new Uint8Array(await readFile(input)));
    await writeFile(output, bytes);
    return 0;
  } catch (e) {
    if (e instanceof Declined) { console.log(e.message.replaceAll('\n', ' ')); return 2; }
    console.error(e?.stack ?? String(e));
    return 1;
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) process.exitCode = await main(process.argv.slice(2));
