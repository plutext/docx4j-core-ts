// The label Office JS gives a numbered paragraph whose mark is tracked as deleted (docx4j's round delcount-w1; core-ts CR-012
// section 34): Word's printed page numbers the deleted ones on, COM's ListFormat.ListString gave the one measured "1.".
// This reads, for every body paragraph, its text, its text in both revision views, its tracked changes (so that Word says which
// paragraphs are deleted) and its list item; and how Word is showing revisions, which the answer may depend on: once before and
// once after. Nothing is written, and the view is left as it is.
// #out is set once, last.
const out = document.getElementById('out');
document.getElementById('run').addEventListener('click', () => check().catch((e) => {
  out.value = JSON.stringify({ check: 'delcount-labels', failed: String((e && e.stack) || e) });
}));

const err = (e) => String((e && (e.code || e.message)) || e);

/** How Word shows revisions: the review pane's markup (all, simple, none) and view (final, original), where this Word has them. */
async function viewOf(context) {
  try {
    const filter = context.document.activeWindow.view.revisionsFilter;
    filter.load('markup,view');
    await context.sync();
    return { markup: filter.markup, view: filter.view };
  } catch (e) { return { error: err(e) }; }
}

async function check() {
  const report = { check: 'delcount-labels', ranAt: new Date().toISOString(), host: Office.context.diagnostics, errors: {} };
  await Word.run(async (context) => {
    report.viewBefore = await viewOf(context);
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items/text,items/isListItem,items/style');
    await context.sync();
    report.paragraphs = paragraphs.items.map((p, i) => ({ i, text: p.text, style: p.style, isListItem: p.isListItem }));

    // each on its own: one that fails must not lose the others
    for (let i = 0; i < paragraphs.items.length; i++) {
      const p = paragraphs.items[i];
      const row = report.paragraphs[i];
      try {
        const item = p.listItemOrNullObject;
        item.load('listString,level,siblingIndex');
        await context.sync();
        row.item = item.isNullObject ? null : { listString: item.listString, level: item.level, siblingIndex: item.siblingIndex };
      } catch (e) { row.itemError = err(e); }
      try {
        const changes = p.getRange('Whole').getTrackedChanges();
        changes.load('items/type,items/text');
        await context.sync();
        row.trackedChanges = changes.items.map((c) => ({ type: c.type, text: c.text }));
      } catch (e) { row.trackedChangesError = err(e); }
      for (const version of ['Original', 'Current']) {
        try {
          const text = p.getReviewedText(version);
          await context.sync();
          row[version.toLowerCase()] = text.value;
        } catch (e) { row[`${version.toLowerCase()}Error`] = err(e); }
      }
    }

    report.viewAfter = await viewOf(context);
    try {
      context.document.load('changeTrackingMode');
      await context.sync();
      report.changeTrackingMode = context.document.changeTrackingMode;
    } catch (e) { report.errors.changeTrackingMode = err(e); }
  });
  out.value = JSON.stringify(report);
}
