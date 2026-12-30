// CR-023: the docx-platform-tests adapter (platform-tests-adapter/), each of its operations on documents made here, its exit codes, and
// the evaluator's assertions on scenarios made here. The suite's own scenarios aren't in this repository.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync, strFromU8 } from 'fflate';
import { WordprocessingMLPackage } from '../dist/index.mjs';
import { run, Declined } from '../platform-tests-adapter/run-adapter.mjs';
import { measureAll } from '../platform-tests-adapter/measure.mjs';

const CLI = fileURLToPath(new URL('../platform-tests-adapter/run-adapter.mjs', import.meta.url));

/** A document to edit: two paragraphs, one in two runs, and a table of two by two. */
async function input(edit) {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = await pkg.getBody();
  body.insertParagraph('First of a^b text', 'End');
  const p = body.insertParagraph('The target is here', 'End');
  p.search('tar')[0].font.bold = true;
  body.insertTable(2, 2, 'End', [['A1', 'A2'], ['B1', 'B2']]);
  await edit?.(pkg, body);
  return pkg.save();
}

/** What an operation leaves: the package, its body and its main part's XML. */
async function after(operationName, parameters = {}, edit) {
  const bytes = await run({ operationName, ...parameters }, await input(edit));
  const pkg = await WordprocessingMLPackage.load(bytes);
  return { pkg, body: await pkg.getBody(), xml: strFromU8(unzipSync(bytes)['word/document.xml']) };
}
const texts = (body) => body.paragraphs.map((p) => p.text);

test('the operations on a document do what they say', async () => {
  let r = await after('replaceFirstTextOccurrence', { findText: 'target', replaceText: 'clause' });
  assert.equal(r.body.paragraphs[1].text, 'The clause is here');
  r = await after('replaceFirstTextOccurrence', { findText: 'a^b', replaceText: 'c' });
  assert.equal(r.body.paragraphs[0].text, 'First of c text', 'a caret is a caret');
  r = await after('formatFirstTextOccurrence', { findText: 'here', runFormatting: { italic: true, fontSizeHalfPoints: 28 } });
  const { font } = r.body.search('here')[0];
  assert.deepEqual([font.italic, font.size, r.body.search('The')[0].font.italic], [true, 14, false]);
  r = await after('appendParagraphWithText', { paragraphText: 'Last', runFormatting: { bold: true } });
  assert.deepEqual([texts(r.body).at(-1), r.body.paragraphs.at(-1).font.bold], ['Last', true]);
  r = await after('insertParagraphAfterAnchorText', { anchorText: 'First', paragraphText: 'Between' });
  assert.deepEqual(texts(r.body).slice(0, 3), ['First of a^b text', 'Between', 'The target is here']);

  r = await after('appendTableRow', { tableIndex: 0, cellTexts: ['C1', 'C2'] });
  assert.deepEqual(r.body.tables[0].values, [['A1', 'A2'], ['B1', 'B2'], ['C1', 'C2']]);
  r = await after('deleteTableRowAtIndex', { tableIndex: 0, rowIndex: 0 });
  assert.deepEqual(r.body.tables[0].values, [['B1', 'B2']]);
  r = await after('setTableCellText', { tableIndex: 0, rowIndex: 1, columnIndex: 0, replacementCellText: 'New' });
  assert.deepEqual(r.body.tables[0].values, [['A1', 'A2'], ['New', 'B2']]);

  r = await after('applyParagraphStyleToAnchor', { anchorText: 'First', paragraphStyleId: 'Heading3' });
  assert.match(r.xml, /<w:pStyle w:val="Heading3"\/>/);
  assert.match(strFromU8(unzipSync(await r.pkg.save())['word/styles.xml']), /w:styleId="Heading3"/);
  const startList = async (_, body) => { await body.paragraphs[0].startNewList(); };
  const [, numId] = strFromU8(unzipSync(await input(startList))['word/document.xml']).match(/<w:numId w:val="(\d+)"/);
  r = await after('applyNumberingToAnchorParagraph', { anchorText: 'target', numberingInstanceId: numId, indentationLevel: 1 }, startList);
  assert.match(r.xml, new RegExp(`<w:numPr><w:ilvl w:val="1"/><w:numId w:val="${numId}"/></w:numPr>`));
  r = await after('setDefaultFooterText', { footerText: 'Foot' });
  assert.equal((await r.pkg.getSections())[0].getFooter('Primary').text, 'Foot');
});

test('comments and tracked changes', async () => {
  const comment = { anchorText: 'target', commentText: 'Why?', commentAuthorName: 'Ada Lovelace', commentAuthorInitials: 'AL' };
  let r = await after('addCommentOnFirstTextOccurrence', comment);
  const [made] = await r.body.getComments();
  assert.deepEqual([made.content, made.authorName, made.getRange().text], ['Why?', 'Ada Lovelace', 'target']);
  r = await after('removeAllComments', {}, async (_, body) => { await body.search('here')[0].insertComment('one'); await body.paragraphs[0].getRange().insertComment('two'); });
  assert.doesNotMatch(r.xml, /comment/);
  assert.deepEqual((await r.pkg.mainDocumentPart.commentsPart.getContents()).comment ?? [], []);

  const track = (pkg, body) => { pkg.changeTrackingMode = 'TrackAll'; body.search('target')[0].insertText('clause', 'Replace'); };
  r = await after('acceptAllTrackedChanges', {}, track);
  assert.deepEqual([r.body.paragraphs[1].text, /<w:(ins|del) /.test(r.xml)], ['The clause is here', false]);
  r = await after('rejectAllTrackedChanges', {}, track);
  assert.deepEqual([r.body.paragraphs[1].text, /<w:(ins|del) /.test(r.xml)], ['The target is here', false]);
});

test('the operations that make a document', async () => {
  let r = await after('composeDocumentWithParagraphs', { paragraphDescriptorList: [{ paragraphText: 'One' }, { paragraphText: 'Two', runFormatting: { bold: true, italic: true, fontSizeHalfPoints: 28 } }] });
  assert.deepEqual(texts(r.body), ['One', 'Two']);
  assert.deepEqual([r.body.paragraphs[1].font.bold, r.body.paragraphs[1].font.size, r.body.paragraphs[0].font.bold], [true, 14, false]);
  r = await after('composeDocumentWithTable', { tableCellTextRows: [['a', 'b', 'c'], ['d', 'e', 'f']] });
  assert.deepEqual(r.body.tables[0].values, [['a', 'b', 'c'], ['d', 'e', 'f']]);
  r = await after('composeDocumentWithHyperlink', { hyperlinkDisplayText: 'ECMA', hyperlinkTargetUrl: 'https://example.com/' });
  assert.equal(r.body.search('ECMA')[0].hyperlink, 'https://example.com/');
  r = await after('composeDocumentWithHeaderText', { headerText: 'Head', bodyText: 'Text' });
  assert.deepEqual([(await r.pkg.getSections())[0].getHeader('Primary').text, texts(r.body)[0]], ['Head', 'Text']);
  r = await after('composeDocumentWithCompatibilityMode', { compatibilityMode: 14, bodyText: 'Text' });
  assert.match(strFromU8(unzipSync(await r.pkg.save())['word/settings.xml']), /w:name="compatibilityMode"[^>]*w:val="14"|w:val="14"[^>]*w:name="compatibilityMode"/);
  for (const [numberFormat, itemLevels, labels] of [['decimal', undefined, ['1.', '2.', '3.']], ['upperRoman', [0, 1, 0]], ['bullet']]) {
    r = await after('composeDocumentWithNumberedList', { listItemTexts: ['x', 'y', 'z'], numberFormat, itemLevels });
    const items = r.body.paragraphs.slice(0, 3).map((p) => p.listItem);
    assert.deepEqual(items.map((item) => item.level), itemLevels ?? [0, 0, 0], numberFormat);
    if (labels) assert.deepEqual(items.map((item) => item.listString), labels);
    assert.match(strFromU8(unzipSync(await r.pkg.save())['word/numbering.xml']), new RegExp(`<w:numFmt w:val="${numberFormat}"/>`));
  }
});

test('what has no operation here is declined, and a target that is not there is an error', async () => {
  const declines = [
    ['mergeTableCellsInRow', { tableIndex: 0, rowIndex: 0, startColumnIndex: 0, endColumnIndex: 1 }], ['splitTheDocument', {}], ['toString', {}],
    ['composeDocumentWithTable', { tableCellTextRows: [['a'], ['b', 'c']] }], ['composeDocumentWithNumberedList', { listItemTexts: ['x'], numberFormat: 'chicago' }],
    ['composeDocumentWithCompatibilityMode', { compatibilityMode: 13, bodyText: 'x' }], ['appendTableRow', { tableIndex: 0, cellTexts: ['1', '2', '3'] }],
  ];
  for (const [name, parameters] of declines) await assert.rejects(after(name, parameters), (e) => e instanceof Declined, name);
  const errors = [
    ['replaceFirstTextOccurrence', { findText: 'absent', replaceText: 'x' }], ['replaceFirstTextOccurrence', { findText: 'TARGET', replaceText: 'x' }],
    ['appendTableRow', { tableIndex: 1, cellTexts: ['1'] }], ['deleteTableRowAtIndex', { tableIndex: 0, rowIndex: 2 }],
    ['setTableCellText', { tableIndex: 0, rowIndex: 0, columnIndex: 2, replacementCellText: 'x' }], ['applyParagraphStyleToAnchor', { anchorText: 'First', paragraphStyleId: 'NoSuchStyle' }],
  ];
  for (const [name, parameters] of errors) await assert.rejects(after(name, parameters), (e) => !(e instanceof Declined), name);
});

test('the command line: exit 0 with the output, 1 with an error, 2 with a reason, 3 for another protocol; and the evaluator', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'adapter-test-'));
  try {
    await writeFile(join(dir, 'in.docx'), await input());
    const call = async (operation, version = '1') => {
      await rm(join(dir, 'out.docx'), { force: true });
      await writeFile(join(dir, 'op.json'), JSON.stringify(operation));
      const { status, stdout, stderr } = spawnSync(process.execPath, [CLI, '--protocol-version', version, '--operation', join(dir, 'op.json'), '--input', join(dir, 'in.docx'), '--output', join(dir, 'out.docx')], { encoding: 'utf8' });
      return { status, stdout, stderr, written: existsSync(join(dir, 'out.docx')) };
    };
    const good = { operationName: 'replaceFirstTextOccurrence', findText: 'target', replaceText: 'clause' };
    let ran = await call(good);
    assert.deepEqual([ran.status, ran.stdout, ran.written], [0, '', true], ran.stderr);
    ran = await call({ ...good, findText: 'absent' });
    assert.deepEqual([ran.status, ran.stdout, ran.written], [1, '', false]);
    assert.match(ran.stderr, /no paragraph contains "absent"/);
    ran = await call({ operationName: 'mergeTableCellsInRow' });
    assert.deepEqual([ran.status, ran.stdout, ran.written], [2, 'no operation here merges table cells\n', false]);
    assert.equal((await call(good, '2')).status, 3);

    // a suite of our own, each scenario with what its assertions should come to
    const EXPECTED = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>';
    const X = (xpathExpression, expectedCount) => (expectedCount === undefined ? { assertionKind: 'xpathQueryExists', xpathExpression } : { assertionKind: 'xpathQueryCount', xpathExpression, expectedCount });
    const at = (partResolution, more) => ({ assertedPart: { partResolution, ...more } });
    const COMMENTS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
    const scenarios = {
      replaced: ['pass', good, [X('//w:tbl', 1), X('//w:tc'), { assertionKind: 'documentTextContainsAtOffset', expectedSubstring: 'The clause', expectedOffset: 18 },
        { assertionKind: 'xpathElementTextEquals', xpathExpression: '//w:body/w:p[2]', expectedText: 'The clause is here' }]],
      counted: ['fail', good, [X('//w:tbl', 2)]], absent: ['fail', good, [X('//w:drawing')]],
      offset: ['fail', good, [{ assertionKind: 'documentTextContainsAtOffset', expectedSubstring: 'The clause', expectedOffset: 17 }]],
      canonical: ['pass-divergent', good, [X('//w:tbl', 1), { assertionKind: 'canonicalXmlEquals', expectedDocumentPath: 'expected.xml' }]],
      kept: ['invariant-pass', good, [X('//w:tbl', 1)]], lost: ['invariant-fail', good, [X('//w:tbl', 2)]],
      declined: ['unsupported', { operationName: 'mergeTableCellsInRow' }, []], missing: ['error', { ...good, findText: 'absent' }, []],
      unknown: ['fail', good, [{ assertionKind: 'schemaValidAgainstWml' }]],
      link: ['pass', { operationName: 'composeDocumentWithHyperlink', hyperlinkDisplayText: 'A', hyperlinkTargetUrl: 'https://example.com/' }, [{ assertionKind: 'hyperlinkResolvesToExternalUrl', hyperlinkDisplayText: 'A', expectedTargetUrl: 'https://example.com/' }]],
      otherLink: ['fail', { operationName: 'composeDocumentWithHyperlink', hyperlinkDisplayText: 'A', hyperlinkTargetUrl: 'https://example.com/' }, [{ assertionKind: 'hyperlinkResolvesToExternalUrl', hyperlinkDisplayText: 'A', expectedTargetUrl: 'https://example.org/' }]],
      comment: ['pass', { operationName: 'addCommentOnFirstTextOccurrence', anchorText: 'target', commentText: 'Why?', commentAuthorName: 'Ada' }, [{ assertionKind: 'commentExistsWithTextAndAnchor', expectedCommentText: 'Why?', expectedAuthorName: 'Ada', expectedAnchorText: 'target' },
        { ...X('//w:comment', 1), ...at('relationshipFromMainPart', { relationshipTypeUri: COMMENTS }) }]],
      noComment: ['fail', good, [{ ...X('//w:comment'), ...at('relationshipFromMainPart', { relationshipTypeUri: COMMENTS }) }]],
      list: ['pass', { operationName: 'composeDocumentWithNumberedList', listItemTexts: ['x', 'y'], numberFormat: 'lowerLetter' }, [{ assertionKind: 'paragraphNumberingResolvesToFormat', anchorText: 'y', expectedNumberFormat: 'lowerLetter' }]],
      otherList: ['fail', { operationName: 'composeDocumentWithNumberedList', listItemTexts: ['x'], numberFormat: 'lowerLetter' }, [{ assertionKind: 'paragraphNumberingResolvesToFormat', anchorText: 'x', expectedNumberFormat: 'decimal' }]],
      header: ['pass', { operationName: 'composeDocumentWithHeaderText', headerText: 'Head', bodyText: 'Text' }, [{ ...X("//w:t[.='Head']", 1), ...at('headerReference', { headerReferenceType: 'default', expectedContentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml' }) }]],
      otherType: ['fail', { operationName: 'composeDocumentWithHeaderText', headerText: 'Head', bodyText: 'Text' }, [{ ...X('//w:t'), ...at('headerReference', { headerReferenceType: 'default', expectedContentType: 'text/plain' }) }]],
    };
    const suite = join(dir, 'suite');
    for (const [id, [, operationDescriptor, assertionList]] of Object.entries(scenarios)) {
      await mkdir(join(suite, 'scenarios/ours', id), { recursive: true });
      await writeFile(join(suite, 'scenarios/ours', id, 'scenario.json'), JSON.stringify({ inputDocumentPath: 'input.docx', operationDescriptor, assertionList }));
      await writeFile(join(suite, 'scenarios/ours', id, 'input.docx'), await readFile(join(dir, 'in.docx')));
      await writeFile(join(suite, 'scenarios/ours', id, 'expected.xml'), EXPECTED);
    }
    await mkdir(join(suite, 'registry'));
    await writeFile(join(suite, 'registry/scenario-capabilities.json'), JSON.stringify({ mappings: ['kept', 'lost'].map((scenarioId) => ({ scenarioId, oracleClasses: ['metamorphic-invariant'] })) }));
    const rows = await measureAll(suite);
    assert.deepEqual(Object.fromEntries(rows.map(({ id, status }) => [id, status])), Object.fromEntries(Object.entries(scenarios).map(([id, [status]]) => [id, status]).sort(([a], [b]) => (a < b ? -1 : 1))));
  } finally {
    await rm(dir, { recursive: true });
  }
});
