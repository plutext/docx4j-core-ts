// Word check 82 (CR-012 section 32): what Office JS's text does with a run hidden by a table style's w:vanish, its own or a
// conditional format's, and with the toggle cases of the portfolio's round toggle-w1. Each case is one token run between a
// label and "] END", which are made visible directly, so only the token's visibility varies. This reads, for every
// paragraph, its text; every table's values; each token's search hits and their font.hidden; and the body's text. Nothing
// is written. #out is set once, last.
const out = document.getElementById('out');
document.getElementById('run').addEventListener('click', () => check().catch((e) => {
  out.value = JSON.stringify({ check: 82, failed: String((e && e.stack) || e) });
}));

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const TOKEN = /^[A-Za-z]\d\d[a-z]?_[A-Za-z0-9_]+$/;
const err = (e) => String((e && (e.code || e.message)) || e);

/** The tokens the document holds: each w:t whose text is one, in order. */
function tokensOf(flat) {
  const doc = new DOMParser().parseFromString(flat, 'application/xml');
  const main = Array.from(doc.getElementsByTagNameNS(PKG, 'part')).find((p) => p.getAttribute('pkg:name') === '/word/document.xml');
  if (!main) return [];
  return Array.from(main.getElementsByTagNameNS(W, 't')).map((t) => t.textContent).filter((t) => TOKEN.test(t));
}

async function check() {
  const report = { check: 82, ranAt: new Date().toISOString(), host: Office.context.diagnostics, errors: {} };
  await Word.run(async (context) => {
    const body = context.document.body;
    const flat = body.getOoxml();
    const paragraphs = body.paragraphs;
    paragraphs.load('items/text,items/tableNestingLevel');
    body.load('text');
    await context.sync();
    report.paragraphs = paragraphs.items.map((p) => ({ text: p.text, nesting: p.tableNestingLevel }));
    report.bodyText = body.text;
    const tokens = tokensOf(flat.value);
    report.tokens = [];
    for (const token of tokens) {
      const t = { token };
      try {
        const hits = body.search(token, { matchCase: true });
        hits.load('items/text');
        await context.sync();
        t.hits = hits.items.length;
        if (hits.items.length > 0) {
          try {
            const font = hits.items[0].font;
            font.load('hidden');
            await context.sync();
            t.hidden = font.hidden;
          } catch (e) { t.hiddenError = err(e); }
        }
      } catch (e) { t.error = err(e); }
      report.tokens.push(t);
    }
    try {
      const tables = body.tables;
      tables.load('items/values');
      await context.sync();
      report.tables = tables.items.map((t) => ({ values: t.values }));
      try {
        tables.load('items/nestingLevel');
        await context.sync();
        tables.items.forEach((t, i) => { report.tables[i].nesting = t.nestingLevel; });
      } catch (e) { report.errors.tableNesting = err(e); }
    } catch (e) { report.errors.tables = err(e); }
    try {
      const view = context.document.activeWindow.view;
      view.load('showHiddenText');
      await context.sync();
      report.showHiddenText = view.showHiddenText;
    } catch (e) { report.errors.view = err(e); }
  });
  out.value = JSON.stringify(report);
}
