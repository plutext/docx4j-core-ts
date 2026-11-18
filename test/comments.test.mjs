// CR-002 phase G: comments. The four comment parts, the Comment views, threads and round trips.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { WordprocessingMLPackage, Comment, Range, Paragraph } from '../dist/index.mjs';
import { CommentsExtensiblePart } from '../dist/parts/index.mjs';
import { fixture, bytesEqual } from './helpers.mjs';

const CEX = 'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible';

/** The bytes of a part of a saved package, by part name. */
async function partBytes(bytes, name) {
  const pkg = await WordprocessingMLPackage.load(bytes);
  return pkg.getPart(name).getBytes();
}

test('reads a comment, its author, date and range from a document Word wrote', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('loadAndSave.docx'));
  const body = await pkg.getBody();
  const comments = await body.getComments();
  assert.equal(comments.length, 1);
  const [comment] = comments;
  assert.ok(comment instanceof Comment);
  assert.equal(comment.id, 4);
  assert.equal(comment.authorName, 'Example Author');
  assert.equal(comment.initials, 'EA');
  assert.equal(comment.authorEmail, 'example.author@example.com', 'from w:people, unwrapped from the AD form');
  assert.equal(comment.content, 'Comment');
  assert.equal(comment.paraId, '36593EBD');
  // w:date="2026-05-18T18:21:00Z" is the author's wall clock (UTC-5); w16cex:dateUtc has the true
  // time, which is what creationDate reads (CR-002 section 29)
  assert.equal(comment.creationDate.toISOString(), '2026-05-18T23:21:00.000Z');
  assert.equal(comment.resolved, false);
  assert.deepEqual(comment.replies, []);
  const ranges = comment.getRanges();
  assert.equal(ranges.length, 1);
  assert.ok(ranges[0] instanceof Range);
  assert.equal(ranges[0].text, 'Lorem ipsum…');
  // the same comment through the paragraph and the range it marks
  const paragraph = ranges[0].paragraph;
  assert.deepEqual((await paragraph.getComments()).map((c) => c.id), [4]);
  assert.deepEqual((await ranges[0].getComments()).map((c) => c.id), [4]);
  assert.deepEqual((await paragraph.getRange('Start').getComments()).map((c) => c.id), [4]);
  // a paragraph with no markers has none
  const other = body.paragraphs.find((p) => p.element !== paragraph.element);
  assert.deepEqual(await other.getComments(), []);
  // reading comments does not unmarshal the bookkeeping parts
  const main = pkg.getMainDocumentPart();
  assert.equal(main.commentsIdsPart.isUnmarshalled, false, 'w16cid is only needed when comments change');
});

test('reads the two comments of a document with no w15 parts', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('comments-two.docx'));
  const body = await pkg.getBody();
  const comments = await body.getComments();
  assert.deepEqual(comments.map((c) => [c.id, c.authorName, c.content]), [[0, 'jharrop2', 'One comment'], [1, 'jharrop2', 'blagh']]);
  assert.equal(comments[0].authorEmail, '', 'no people part');
  assert.equal(comments[0].resolved, false, 'no commentsExtended part');
  assert.equal(comments[0].paragraphs.length, 1);
  assert.equal(comments[0].paragraphs[0].styleId, 'CommentText');
  assert.equal(comments[0].paragraphs[0].style, 'Comment Text');
});

test('a document whose comments are not touched round-trips its comment parts byte for byte', async () => {
  const source = await fixture('loadAndSave.docx');
  const pkg = await WordprocessingMLPackage.load(source);
  await pkg.getBody();                       // the main part is re-marshalled, the comment parts are not
  const saved = await pkg.save();
  for (const name of ['/word/comments.xml', '/word/commentsExtended.xml', '/word/commentsIds.xml', '/word/people.xml', '/word/commentsExtensible.xml']) {
    const before = await (await WordprocessingMLPackage.load(source)).getPart(name).getBytes();
    const after = await partBytes(saved, name);
    assert.ok(bytesEqual(before, after), `${name} changed`);
  }
});

test('insertComment into a new package: markers, the comment, the side parts and the styles', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.author = { name: 'Ada Lovelace', initials: 'AL', email: 'ada@example.com' };
  const body = pkg.body;
  const paragraph = body.insertParagraph('Hello comment world', 'End');
  const [range] = paragraph.search('comment');
  const comment = await range.insertComment('Is this right?');
  assert.equal(comment.id, 0);
  assert.equal(comment.authorName, 'Ada Lovelace');
  assert.equal(comment.initials, 'AL');
  assert.equal(comment.authorEmail, 'ada@example.com');
  assert.equal(comment.content, 'Is this right?');
  assert.equal(comment.resolved, false);
  assert.ok(comment.paraId, 'a w14:paraId keys the side entries');
  assert.deepEqual(comment.getRanges().map((r) => r.text), ['comment']);

  const main = pkg.getMainDocumentPart();
  // the four parts, with their relationships and content types
  assert.ok(main.commentsPart && main.commentsExtendedPart && main.commentsIdsPart && main.peoplePart);
  assert.equal(main.commentsPart.partName.name, '/word/comments.xml');
  assert.ok(main.relationshipsPart.getRelationshipByType('http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'));
  // the comment: CommentText style, opened by the annotation reference run
  const [written] = main.commentsPart.contents.comment;
  assert.equal(written.content[0].value.pPr.pStyle.val, 'CommentText');
  assert.equal(written.content[0].value.content[0].value.content[0].name.localPart, 'annotationRef');
  assert.equal(written.content[0].value.content[0].value.rPr.rStyle.val, 'CommentReference');
  // the markers in the body, around the commented run
  const names = paragraph.p.content.map((e) => e.name.localPart);
  assert.deepEqual(names, ['r', 'commentRangeStart', 'r', 'commentRangeEnd', 'r', 'r'], 'the run was split at the boundaries');
  assert.equal(paragraph.p.content[1].value.id, 0);
  assert.equal(paragraph.p.content[3].value.id, 0);
  assert.equal(paragraph.p.content[4].value.content[0].name.localPart, 'commentReference');
  assert.equal(paragraph.p.content[4].value.rPr.rStyle.val, 'CommentReference');
  assert.equal(paragraph.text, 'Hello comment world', 'the text is unchanged');
  // the side-part entries, keyed by the paraId
  assert.deepEqual(main.commentsExtendedPart.contents.commentEx.map((e) => [e.paraId, e.done]), [[comment.paraId, '0']]);
  assert.equal(main.commentsIdsPart.contents.commentId[0].paraId, comment.paraId);
  assert.match(main.commentsIdsPart.contents.commentId[0].durableId, /^[0-9A-F]{8}$/);
  assert.deepEqual(main.peoplePart.contents.person.map((p) => [p.author, p.presenceInfo.userId]), [['Ada Lovelace', 'ada@example.com']]);
  // the styles Word needs
  const styles = await main.styleDefinitionsPart.getContents();
  assert.ok(styles.style.some((s) => s.styleId === 'CommentText' && s.type === 'paragraph'));
  assert.ok(styles.style.some((s) => s.styleId === 'CommentReference' && s.type === 'character'));

  // saved, reloaded and found again
  const back = await WordprocessingMLPackage.load(await pkg.save());
  const [reloaded] = await (await back.getBody()).getComments();
  assert.equal(reloaded.content, 'Is this right?');
  assert.equal(reloaded.authorName, 'Ada Lovelace');
  assert.deepEqual(reloaded.getRanges().map((r) => r.text), ['comment']);
});

test('reply, resolve and delete: the thread, w15:done and everything removed', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.author = { name: 'Grace Hopper' };
  const body = pkg.body;
  const paragraph = body.insertParagraph('A first draft', 'End');
  const comment = await paragraph.insertComment('Needs work');
  assert.equal(comment.initials, 'GH', 'initials default to the name');
  const reply = await comment.reply('Agreed');
  assert.equal(reply.parent.id, comment.id);
  assert.deepEqual(comment.replies.map((r) => r.content), ['Agreed']);
  const main = pkg.getMainDocumentPart();
  const entries = main.commentsExtendedPart.contents.commentEx;
  assert.equal(entries.length, 2);
  assert.equal(entries[1].paraIdParent, comment.paraId, 'the reply is linked to its parent');
  // the reply's markers sit next to its parent's, as Word nests them
  assert.deepEqual(paragraph.p.content.map((e) => e.name.localPart), ['commentRangeStart', 'commentRangeStart', 'r', 'commentRangeEnd', 'commentRangeEnd', 'r', 'r']);

  comment.resolved = true;
  assert.equal(comment.resolved, true);
  assert.equal(entries[0].done, '1');
  comment.resolved = false;
  assert.equal(entries[0].done, '0');
  comment.resolved = true;

  // through a save: the thread is rebuilt from w15:paraIdParent
  const back = await WordprocessingMLPackage.load(await pkg.save());
  const backBody = await back.getBody();
  const top = await backBody.getComments();
  assert.equal(top.length, 1, 'a reply is not a top-level comment');
  assert.equal(top[0].resolved, true);
  assert.deepEqual(top[0].replies.map((r) => r.content), ['Agreed']);

  // content can be replaced
  top[0].content = 'Needs more work\nsecond paragraph';
  assert.equal(top[0].content, 'Needs more work\rsecond paragraph', "Office JS's comment.content: a mark \\r between paragraphs (check 51)");
  assert.equal(top[0].paragraphs.length, 2);
  assert.equal(top[0].paraId, top[0].paragraphs[0].paraId, 'the paraId is kept, so the side entries still match');
  assert.equal(top[0].resolved, true);

  // delete takes the replies, the markers and the side entries with it
  await top[0].delete();
  assert.deepEqual(await backBody.getComments(), []);
  const backMain = back.getMainDocumentPart();
  assert.deepEqual(backMain.commentsPart.contents.comment, []);
  assert.deepEqual(backMain.commentsExtendedPart.contents.commentEx, []);
  assert.deepEqual(backMain.commentsIdsPart.contents.commentId, []);
  assert.deepEqual(backBody.paragraphs[0].p.content.map((e) => e.name.localPart), ['r'], 'the markers and the reference runs are gone');
  assert.equal(backBody.paragraphs[0].text, 'A first draft');
});

test('insertComment into a loaded document that has no comment parts', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('HelloWordOnline.docx'));
  const body = await pkg.getBody();
  assert.deepEqual(await body.getComments(), []);
  const paragraph = body.paragraphs[0];
  const comment = await paragraph.insertComment('First comment');
  assert.equal(comment.id, 0);
  assert.equal(comment.authorName, 'docx4j', 'the default author');
  const main = pkg.getMainDocumentPart();
  assert.ok(main.commentsPart && main.commentsExtendedPart && main.commentsIdsPart && main.peoplePart);

  const bytes = await pkg.save();
  const back = await WordprocessingMLPackage.load(bytes);
  const comments = await (await back.getBody()).getComments();
  assert.deepEqual(comments.map((c) => c.content), ['First comment']);
  // the new parts came back through [Content_Types].xml and the relationships (they loaded as their classes)
  assert.equal(back.getMainDocumentPart().commentsIdsPart.contentType, 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml');
  assert.equal(back.getMainDocumentPart().peoplePart.partName.name, '/word/people.xml');
});

test('a comment in a document that has a w16cex part keeps it in step', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('loadAndSave.docx'));
  const body = await pkg.getBody();
  const paragraph = body.paragraphs[0];
  const comment = await paragraph.insertComment('Added');
  const main = pkg.getMainDocumentPart();
  const rel = main.relationshipsPart.getRelationshipByType(CEX);
  const cex = await main.relationshipsPart.getPart(rel).getXml();
  const durableId = main.commentsIdsPart.contents.commentId.find((e) => e.paraId === comment.paraId).durableId;
  assert.ok(cex.includes(`w16cex:durableId="${durableId}"`), 'a w16cex entry was added');
  assert.match(cex, new RegExp(`<w16cex:commentExtensible w16cex:dateUtc="\\d{4}-\\d{2}-\\d{2}T\\d{2}:\\d{2}:\\d{2}Z" w16cex:durableId="${durableId}"/>`), 'typed part: attributes in the model\'s order');
  assert.ok(cex.includes('mc:Ignorable="w14 w15'), 'the root keeps its mc:Ignorable (objects 0.1.3)');
  assert.ok(main.commentsExtensiblePart instanceof CommentsExtensiblePart);
  await comment.delete();
  const after = await main.relationshipsPart.getPart(rel).getXml();
  assert.ok(!after.includes(`w16cex:durableId="${durableId}"`), 'and removed with the comment');
  assert.ok(after.includes('w16cex:durableId="05546856"'), "Word's own entry is untouched");
});

test('comments are returned in document order with replies nested; a range sees only what it touches', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = pkg.body;
  const first = body.insertParagraph('alpha beta', 'End');
  const second = body.insertParagraph('gamma', 'End');
  const onBeta = await first.search('beta')[0].insertComment('about beta');
  const onAlpha = await first.search('alpha')[0].insertComment('about alpha');
  const onGamma = await second.insertComment('about gamma');
  await onAlpha.reply('a reply to alpha');
  const all = await body.getComments();
  assert.deepEqual(all.map((c) => c.content), ['about alpha', 'about beta', 'about gamma'], 'document order, by the first marker');
  assert.deepEqual(all[0].replies.map((c) => c.content), ['a reply to alpha']);
  assert.deepEqual((await second.getComments()).map((c) => c.id), [onGamma.id]);
  assert.deepEqual((await first.search('beta')[0].getComments()).map((c) => c.content), ['about beta']);
  assert.deepEqual((await first.getRange().getComments()).map((c) => c.content), ['about alpha', 'about beta']);
  assert.ok(onBeta instanceof Comment);
  assert.ok(first instanceof Paragraph);
});

test('anchors: an empty range gets its markers and a reference run, as Word writes them; cells and hyperlinks work too', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = pkg.body;
  const paragraph = body.insertParagraph('alpha beta', 'End');
  const caret = paragraph.getRange();
  caret.start = 5;
  caret.end = 5;
  const atCaret = await caret.insertComment('at the caret');
  // both markers with nothing between them, then the reference run (CR-002 section 36)
  assert.deepEqual(paragraph.p.content.map((e) => e.name.localPart), ['r', 'commentRangeStart', 'commentRangeEnd', 'r', 'r'], 'the run split at the offset');
  assert.equal(paragraph.p.content[3].value.content[0].name.localPart, 'commentReference');
  assert.deepEqual(atCaret.getRanges().map((r) => [r.start, r.end]), [[5, 5]]);
  assert.equal(paragraph.text, 'alpha beta');

  // in a table cell
  await body.insertXml('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4513"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>', 'End');
  const cell = body.paragraphs.find((p) => p.text === 'cell text');
  const inCell = await cell.insertComment('on a cell');
  assert.deepEqual(inCell.getRanges().map((r) => r.text), ['cell text']);

  // inside a hyperlink: the markers go in the hyperlink's own run list
  const [link] = await body.insertXml('<w:p><w:hyperlink r:id="rIdX"><w:r><w:t>linked text</w:t></w:r></w:hyperlink></w:p>', 'End');
  const inLink = await link.search('linked')[0].insertComment('on a hyperlink');
  assert.deepEqual(link.p.content[0].value.content.map((e) => e.name.localPart), ['commentRangeStart', 'r', 'commentRangeEnd', 'r', 'r']);
  assert.deepEqual(inLink.getRanges().map((r) => r.text), ['linked']);
  assert.deepEqual((await body.getComments()).map((c) => c.content), ['at the caret', 'on a cell', 'on a hyperlink']);
  await inLink.delete();
  assert.deepEqual(link.p.content[0].value.content.map((e) => e.name.localPart), ['r', 'r']);
  assert.equal(link.text, 'linked text');
});

// CR-002 section 28.3: in a co-editing room the author of a comment is the peer who made it and the
// date is when they made it, neither being a property of whoever saves; and a comment edited rich is
// paragraphs rather than a string.
test('insertComment and reply take the author, initials, date and id', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.author = { name: 'Ada Lovelace' };
  pkg.body.insertParagraph('Some text to comment on', 'End');
  const range = pkg.body.paragraphs[0].getRange();

  const made = new Date(Date.UTC(2026, 8, 20, 14, 5, 0));
  const comment = await range.insertComment('from the peer', {
    author: { name: 'Grace Hopper', email: 'grace@example.com' }, initials: 'GBH', date: made, id: 77,
  });
  assert.equal(comment.id, 77);
  assert.equal(comment.authorName, 'Grace Hopper');
  assert.equal(comment.element.initials, 'GBH');
  assert.equal(comment.creationDate.toISOString(), made.toISOString());

  const reply = await comment.reply('and the answer', { author: { name: 'Alan Turing' }, id: 78 });
  assert.equal(reply.id, 78);
  assert.equal(reply.authorName, 'Alan Turing');
  assert.equal(reply.parent, comment);

  // the package author is untouched by either
  assert.equal(pkg.author.name, 'Ada Lovelace');

  // a chosen id is checked unused, against the comments part and the story's markers
  await assert.rejects(() => range.insertComment('again', { id: 77 }), /77 is already in use/);
  await assert.rejects(() => range.insertComment('again', { id: -2 }), /non-negative integer/);

  // and it all survives a round trip
  const back = await WordprocessingMLPackage.load(await pkg.save());
  await back.getMainDocumentPart().getContents();
  const comments = await back.body.getComments();
  assert.equal(comments.length, 1);
  assert.equal(comments[0].id, 77);
  assert.equal(comments[0].authorName, 'Grace Hopper');
  assert.equal(comments[0].replies[0].authorName, 'Alan Turing');
});

test('a comment can be given paragraphs rather than a string', async () => {
  const { p: wp, r: wr } = await import('@docx4j/generated-objects-ts/builders/wml');
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.body.insertParagraph('anchor', 'End');
  const paragraphs = [wp([wr('first line')]), wp([wr('second line')])];
  const comment = await pkg.body.paragraphs[0].getRange().insertComment(paragraphs);
  assert.equal(comment.content, 'first line\rsecond line', 'check 51: \\r between paragraphs');
  const back = await WordprocessingMLPackage.load(await pkg.save());
  await back.getMainDocumentPart().getContents();
  assert.equal((await back.body.getComments())[0].content, 'first line\rsecond line');
  // Refused before anything is written: the markers used to be placed first, and were left naming a
  // w:comment that was never made (CR-002 section 31). The same for a reply.
  const markers = async () => {
    const xml = await pkg.getMainDocumentPart().getXml();
    return ['commentRangeStart', 'commentRangeEnd', 'commentReference'].map((name) => xml.split(`<w:${name} `).length - 1);
  };
  const before = await markers();
  assert.deepEqual(before, [1, 1, 1]);
  await assert.rejects(() => pkg.body.paragraphs[0].getRange().insertComment([]), /at least one paragraph/);
  await assert.rejects(() => comment.reply([]), /at least one paragraph/);
  assert.deepEqual(await markers(), before, 'no marker was left behind');
  assert.equal((await pkg.body.getComments()).length, 1);
});

// CR-002 section 29: Jason's decision on revision dates, extended to comments. Word writes w:date on
// the author's local wall clock and the true UTC in w16cex:dateUtc (loadAndSave.docx: 18:21 and 23:21).
test('a comment date as Word means it: w16cex:dateUtc when there, else w:date as local time; written both ways', async () => {
  const local = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
    + `T${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}:${String(d.getSeconds()).padStart(2, '0')}Z`;
  const made = new Date(Date.UTC(2026, 8, 28, 3, 45, 0));

  // Word's document, which has the w16cex part: w:date local, the dateUtc entry the date given (it was
  // stamped with the time of the call before), and read back as given, before and after a save
  const word = await WordprocessingMLPackage.load(await fixture('loadAndSave.docx'));
  const body = await word.getBody();
  const comment = await body.paragraphs[0].getRange().insertComment('dated', { date: made });
  assert.equal(comment.creationDate.toISOString(), made.toISOString());
  const saved = await word.save();
  const comments = await partBytes(saved, 'word/comments.xml');
  const extensible = await partBytes(saved, 'word/commentsExtensible.xml');
  assert.match(new TextDecoder().decode(comments), new RegExp(`<w:comment w:id="${comment.id}"[^>]* w:date="${local(made)}"`));
  assert.match(new TextDecoder().decode(extensible), /w16cex:dateUtc="2026-09-28T03:45:00Z"/);
  const again = await WordprocessingMLPackage.load(saved);
  const reread = (await (await again.getBody()).getComments()).find((c) => c.id === comment.id);
  assert.equal(reread.creationDate.toISOString(), made.toISOString(), 'from w16cex:dateUtc after a save');

  // a created document has no w16cex part: w:date alone, read as local time, the same instant
  const created = await WordprocessingMLPackage.createPackage();
  created.body.insertParagraph('text', 'End');
  const plain = await created.body.paragraphs[0].getRange().insertComment('dated', { date: made });
  assert.equal(plain.element.date.hour, made.getHours(), 'w:date on the local wall clock');
  const back = await WordprocessingMLPackage.load(await created.save());
  const plainBack = (await (await back.getBody()).getComments())[0];
  assert.equal(plainBack.creationDate.toISOString(), made.toISOString());
});

// CR-002 section 36, measured by Jason in Word 2026-09-29 (relayed by the editor): a second comment
// made at the same caret nests inside the first, and each reference run carries the text's w:sz.
test('comments at the same caret nest as Word writes them, the reference runs in the text\'s properties', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const [paragraph] = await pkg.body.insertXml('<w:p><w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:t>alpha beta</w:t></w:r></w:p>', 'End');
  const first = await paragraph.getRange('Start').insertComment('first');
  const second = await paragraph.getRange('Start').insertComment('second');
  const shape = paragraph.p.content.map((e) => {
    const name = e.name.localPart;
    if (name === 'r') {
      const inner = e.value.content[0].name.localPart;
      return inner === 'commentReference' ? `ref ${e.value.content[0].value.id} ${e.value.rPr.rStyle.val} sz ${e.value.rPr.sz?.val}` : 'text';
    }
    return `${name} ${e.value.id}`;
  });
  assert.deepEqual(shape, [
    `commentRangeStart ${first.id}`, `commentRangeStart ${second.id}`, `commentRangeEnd ${second.id}`,
    `ref ${second.id} CommentReference sz 28`, `commentRangeEnd ${first.id}`, `ref ${first.id} CommentReference sz 28`, 'text',
  ]);
  assert.equal(paragraph.text, 'alpha beta');
  assert.deepEqual((await pkg.body.getComments()).map((c) => c.content), ['first', 'second']);
  assert.deepEqual(second.getRanges().map((r) => [r.start, r.end]), [[0, 0]]);
});

// CR-002 section 36: the entry for markers the caller placed, as the editor's export does for a
// selection over several paragraphs.
test('addCommentEntry writes a comment for markers the caller placed', async () => {
  const { addCommentEntry } = await import('../dist/index.mjs');
  const pkg = await WordprocessingMLPackage.createPackage();
  await pkg.body.insertXml('<w:p><w:commentRangeStart w:id="7"/><w:r><w:t>first</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>second</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="7"/></w:r></w:p>', 'End');
  const made = new Date(Date.UTC(2026, 8, 29, 3, 0, 0));
  const comment = await addCommentEntry(pkg.body, { id: 7, content: 'across two paragraphs', author: { name: 'Grace Hopper' }, date: made });
  assert.equal(comment.id, 7);
  assert.equal(comment.authorName, 'Grace Hopper');
  assert.equal(comment.creationDate.toISOString(), made.toISOString());
  assert.deepEqual(comment.getRanges().map((r) => r.text), ['first', 'second']);
  assert.deepEqual((await pkg.body.getComments()).map((c) => c.content), ['across two paragraphs']);

  // the id is the caller's, and must be free in the comments part
  await assert.rejects(addCommentEntry(pkg.body, { id: 7, content: 'again' }), /already in use/);
  await assert.rejects(addCommentEntry(pkg.body, { id: -1, content: 'negative' }), /non-negative integer/);

  // a reply names its parent in w15:commentEx
  const reply = await addCommentEntry(pkg.body, { id: 8, content: 'the answer', author: { name: 'Alan Turing' }, parent: comment });
  const extended = await pkg.getMainDocumentPart().commentsExtendedPart.getXml();
  assert.match(extended, new RegExp(`w15:paraId="${reply.paraId}"[^>]*w15:paraIdParent="${comment.paraId}"|w15:paraIdParent="${comment.paraId}"[^>]*w15:paraId="${reply.paraId}"`));
  assert.match(extended, /w15:done="0"/);
  const people = await pkg.getMainDocumentPart().peoplePart.getXml();
  assert.match(people, /w15:author="Grace Hopper"/);
  assert.match(people, /w15:author="Alan Turing"/);

  // in Word's document, which has the w16cid and w16cex parts: an entry in each, the UTC date given
  const word = await WordprocessingMLPackage.load(await fixture('loadAndSave.docx'));
  const body = await word.getBody();
  const inWord = await addCommentEntry(body, { id: 900, content: 'in Word\'s document', date: made });
  const saved = await word.save();
  const extensible = new TextDecoder().decode(await partBytes(saved, 'word/commentsExtensible.xml'));
  const ids = new TextDecoder().decode(await partBytes(saved, 'word/commentsIds.xml'));
  assert.match(ids, new RegExp(`w16cid:paraId="${inWord.paraId}"`));
  assert.match(extensible, /w16cex:dateUtc="2026-09-29T03:00:00Z"/);
});

// CR-002 section 37: the editor adds the comment styles when a comment is made, before any save.
test('styles.ensure splices the two comment styles', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  assert.deepEqual(await pkg.styles.ensure(['CommentText', 'CommentReference']), ['CommentText', 'CommentReference']);
  assert.deepEqual(await pkg.styles.ensure(['CommentText', 'CommentReference']), [], 'a second call adds nothing');
  const styles = await pkg.getMainDocumentPart().styleDefinitionsPart.getXml();
  assert.match(styles, /<w:style (?=[^>]*w:type="paragraph")[^>]*w:styleId="CommentText"[^>]*>(?:(?!<\/w:style>).)*<w:basedOn w:val="Normal"\/>(?:(?!<\/w:style>).)*<w:sz w:val="20"\/>/s);
  assert.match(styles, /<w:style (?=[^>]*w:type="character")[^>]*w:styleId="CommentReference"[^>]*>(?:(?!<\/w:style>).)*<w:sz w:val="16"\/>/s);
  // and a comment made afterwards finds them there: nothing added twice
  pkg.body.insertParagraph('text', 'End');
  await pkg.body.paragraphs[0].insertComment('a comment');
  const after = await pkg.getMainDocumentPart().styleDefinitionsPart.getXml();
  assert.equal(after.split('w:styleId="CommentText"').length - 1, 1);
});
