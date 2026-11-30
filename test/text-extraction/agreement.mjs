// CR-012 phase 0 (D8 b): the agreement test's runner, a mirror of docx4j's ViewAgreementTest (WD
// REQ-406 and REQ-1202). For each fixture, in the accepted and original views, in the default scope
// and with every story and content class included, the view walk's plain text must equal the plain
// text of a copy resolved by acceptAllRevisions or rejectAllRevisions and read with no view logic.
// The copy is the reference: where they differ, the walk is wrong.
//
// The fixtures are docx4j's: every .docx under its revisions/ (CR-043's) and text-extraction/, as
// manifest.json lists them, in docx4j's order. As in docx4j the copy is the fixture loaded a second
// time, not clone().
//
// An engine is the text model's (docx4j `PlainText.of(Texts.of(...))` and `Texts.ofResolved`):
//   walk(pkg, view, all)      the walk's plain text, view 'accepted' or 'original'
//   resolved(copy, view, all) the resolved copy's plain text, read with no view logic
// `all` asks for headers and footers, comments, hidden text and field codes. With no engine (null)
// every comparison is pending.
//
// One departure from docx4j: where the copy cannot be resolved because the content API refuses the
// package (a styles or numbering part that cannot be read: CR-001 section 26, kept by CR-012 section
// 28), the comparison is `refused`, with the refusal's message, and not compared. docx4j's
// acceptAllRevisions reads such a package; its broken-part/ and part-not-read/ files (17.3.6) hold
// eight. The test pins them by name, so a change either way fails it.
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const root = dirname(dirname(here));

const REVISIONS = 'docx4j-core-tests/src/test/resources/revisions/';
const SUITE = 'docx4j-core-tests/src/test/resources/text-extraction/';

/**
 * The broken-part family's files that docx4j refuses by design, to read as text (a main part not well formed) or to
 * load (the package's relationships part and a store not well formed); its BrokenPartTest checks them, and its
 * ViewAgreementTest leaves them out by name (docx4j 17.3.6).
 */
export const REFUSED = new Set(['broken-part-document-entity.docx', 'broken-part-document-encoding.docx',
  'broken-part-document-truncated.docx', 'broken-part-package-rels.docx', 'store-not-read.docx']);

/** docx4j's fixture list: revisions/ then text-extraction/, each sorted, .docx only, less REFUSED; with the path here. */
export function agreementFixtures() {
  const { files } = JSON.parse(readFileSync(join(here, 'manifest.json'), 'utf8'));
  const under = (prefix) => files
    .filter((f) => f.docx4j.startsWith(prefix) && f.docx4j.endsWith('.docx')
      && !REFUSED.has(f.docx4j.slice(f.docx4j.lastIndexOf('/') + 1)))
    .sort((a, b) => (a.docx4j < b.docx4j ? -1 : a.docx4j > b.docx4j ? 1 : 0));
  return [...under(REVISIONS), ...under(SUITE)].map((f) => ({
    name: f.docx4j.startsWith(REVISIONS) ? `revisions/${f.docx4j.slice(REVISIONS.length)}` : `text-extraction/${f.docx4j.slice(SUITE.length)}`,
    path: join(root, f.path),
  }));
}

/** The first line on which two texts differ, as ViewAgreementTest reports it. */
export function firstDifference(walk, reference) {
  const w = walk.split('\n');
  const r = reference.split('\n');
  let i = 0;
  while (i < Math.min(w.length, r.length) && w[i] === r[i]) i++;
  return `: line ${i + 1}\n  walk: ${i < w.length ? w[i] : '<end>'}\n  copy: ${i < r.length ? r[i] : '<end>'}`;
}

/** The content API's refusal of a package whose styles or numbering part cannot be read (CR-001 section 26). */
const CANNOT_BE_OPENED = /^The document cannot be opened: its (styles|numbering) part could not be read/;

/**
 * Runs the comparison over the fixtures. `load(bytes)` loads a package (WordprocessingMLPackage.load).
 * Returns the differences, each naming the fixture, view and scope; how many comparisons were made and
 * how many are pending; and those refused, each naming the fixture, view and scope and the refusal.
 */
export async function agreement(fixtures, engine, load) {
  const differences = [];
  let compared = 0;
  let pending = 0;
  const refused = [];
  for (const f of fixtures) {
    const bytes = readFileSync(f.path);
    for (const view of ['accepted', 'original']) {
      for (const all of [false, true]) {
        if (engine === null) { pending++; continue; }
        const walk = await engine.walk(await load(bytes), view, all);
        const copy = await load(bytes);
        try {
          if (view === 'accepted') await copy.acceptAllRevisions();
          else await copy.rejectAllRevisions();
        } catch (e) {
          if (e?.name !== 'PartUnmarshalException' || !CANNOT_BE_OPENED.test(e.message)) throw e;
          refused.push(`${f.name} ${view}${all ? ' (all stories)' : ''}: ${e.message.match(CANNOT_BE_OPENED)[0]}`);
          continue;
        }
        const reference = await engine.resolved(copy, view, all);
        compared++;
        if (walk !== reference) differences.push(`${f.name} ${view}${all ? ' (all stories)' : ''}${firstDifference(walk, reference)}`);
      }
    }
  }
  return { compared, pending, differences, refused };
}
