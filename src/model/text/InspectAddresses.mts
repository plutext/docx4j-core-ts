// CR-036 phase 2 (D7): each finding's extraction address (WD REQ-901; docx4j's InspectAddresses): the address of the
// block that holds its content in the output its reveal names, as the text model gives it. The package is read through
// the text model once for each set of options the findings' reveals name, with the Extractor's record of the block each
// paragraph, table, bound control and WordArt shape went into, over the trees the inspection itself read (an untouched
// part's `readContents()` gives a new tree each call, so the reading takes the inspection's, `PackageTrees.read`'s
// `contentsOf`). A finding's address is then its element's, its nearest recorded ancestor's (a run's paragraph), or its
// first recorded descendant's (a text box's first paragraph, a header's first block). Where the text model doesn't read
// the container yet (a chart, REQ-511; an embedded package, REQ-512: CR-012's phases 5c and 5d; an HTML chunk, which has
// no reader here), the finding has no address. Nothing in the package changes, and no output of the text model does.
import { InspectFinding, InspectLocation, Needs, needsHidden, revealView } from './InspectFinding.mjs';
import type { InspectFound } from './InspectWalk.mjs';
import type { InspectStore } from './InspectStore.mjs';
import type { InspectRun } from './InspectRun.mjs';
import type { TextPackage } from './TextContext.mjs';
import { PackageTrees, TextContext } from './TextContext.mjs';
import type { TextOptionsInit, TextInclude } from './TextOptions.mjs';
import { optionsOf } from './Texts.mjs';
import { Extractor } from './Extractor.mjs';
import { is, iter, parent, M, V, W, WP } from './InspectXml.mjs';

/**
 * The run's findings as the API gives them, each with its address where `addresses` asks for them (a report a global
 * limit stopped carries none: reading the package through the text model is the cost the limit refused).
 */
export async function inspectFindings(pkg: TextPackage, run: InspectRun, store: InspectStore | undefined,
  addresses: boolean): Promise<InspectFinding[]> {
  const recorded = new Map<string, Map<object, string>>();
  const out: InspectFinding[] = [];
  for (const f of run.found) {
    const location = new InspectLocation(f.chain, f.part, f.path, f.start, f.endPath, f.end);
    let finding = new InspectFinding(f.kind, location, undefined, f.visible, f.excerpt, f.summary, f.subject, f.parsed, f.needs);
    if (addresses && store !== undefined && addressable(f)) {
      // one reading for each reveal: needs the defaults meet ask for no other options
      const key = finding.reveal.toString();
      let sources = recorded.get(key);
      if (sources === undefined) recorded.set(key, sources = await record(pkg, options(f.needs), store, run));
      const address = addressOf(f, sources);
      if (address !== undefined) {
        finding = new InspectFinding(f.kind, location, address, f.visible, f.excerpt, f.summary, f.subject, f.parsed, f.needs);
      }
    }
    finding.struckApart = f.struckApart;
    finding.setApart = f.setApart;
    out.push(finding);
  }
  return out;
}

/** An extractable finding with a block: not an author or the properties (metadata). */
function addressable(f: InspectFound): boolean {
  return !f.needs.has(Needs.NEVER) && f.kind !== InspectFinding.REVISION_AUTHOR && f.kind !== InspectFinding.PROPERTIES;
}

/**
 * The options a finding's needs name, the defaults otherwise. `embedded: true` is left out: the text model refuses it
 * until CR-012's phase 5d (REQ-512), and a finding in an embedded package has no address before then.
 */
export function options(needs: ReadonlySet<string>): TextOptionsInit {
  const o: { -readonly [K in keyof TextOptionsInit]: TextOptionsInit[K] } = {};
  if (needs.has(Needs.VIEW_MARKUP)) o.view = 'markup';
  else if (needs.has(Needs.VIEW_ORIGINAL)) o.view = 'original';
  const include: TextInclude[] = [];
  if (needs.has(Needs.HEADERS)) include.push('headers');
  if (needs.has(Needs.FOOTERS)) include.push('footers');
  if (needs.has(Needs.GLOSSARY)) include.push('glossary');
  if (include.length > 0) o.include = include;
  if (needs.has(Needs.COMMENTS)) o.comments = true;
  if (needsHidden(needs, revealView(needs))) o.hidden = true;
  if (needs.has(Needs.FIELD_CODES)) o.field_codes = true;
  if (needs.has(Needs.TOC)) o.toc = true;
  if (needs.has(Needs.SURFACE)) o.bindings = 'surface';
  if (needs.has(Needs.ALT_TEXT)) o.alt_text = true;
  if (needs.has(Needs.METADATA)) o.metadata = true;
  if (needs.has(Needs.MARKUP_DETAIL)) o.markup_detail = 'author_date';
  return o;
}

/** One reading through the text model, over the inspection's trees, its blocks' sources recorded; the package is not changed. */
async function record(pkg: TextPackage, init: TextOptionsInit, store: InspectStore, run: InspectRun): Promise<Map<object, string>> {
  const sources = new Map<object, string>();
  try {
    const o = optionsOf(init);
    const trees = await PackageTrees.read(pkg, (part) => store.treeOf(part.partName.name));
    const context = new TextContext(trees);
    context.view = o.view;
    // a chunk's package as the inspection read it, its trees among them (docx4j `Extractor.packages`)
    trees.nestedReadingOf = (part) => {
      const inner = run.loaded.get(part);
      return inner === undefined ? undefined : { pkg: inner, contentsOf: (p) => run.stores.get(part)?.treeOf(p.partName.name) };
    };
    await trees.prepare(o);
    const x = new Extractor(trees, o, 'view', context);
    x.sources = sources;
    x.extract();
  } catch {
    // what was read before it failed keeps its addresses
  }
  return sources;
}

function addressOf(f: InspectFound, sources: Map<object, string>): string | undefined {
  if (f.scope !== undefined) {
    for (const e of f.scope) {
      const a = recorded(f, e, sources);
      if (a !== undefined) return a;
    }
    return undefined;
  }
  if (f.anchor === undefined) {
    // a whole part the text model reads as one (a chart)
    const part = f.store?.part(f.part);
    return part === undefined ? undefined : sources.get(part);
  }
  if (withinParagraph(f)) return ancestorOrSelf(f, f.anchor, sources) ?? descendantOrSelf(f, f.anchor, sources);
  return descendantOrSelf(f, f.anchor, sources) ?? ancestorOrSelf(f, f.anchor, sources);
}

/** A finding whose block is its paragraph's: a run's, a paragraph's, a field's, a control's content, a picture's alt text. */
function withinParagraph(f: InspectFound): boolean {
  const e = f.anchor;
  return is(e, W, 'r') || is(e, M, 'r') || is(e, W, 'p') || is(e, W, 'fldSimple') || is(e, W, 'sdtContent')
    || is(e, WP, 'docPr') || is(e, V, 'imagedata') || f.kind.startsWith('alt_text.');
}

function recorded(f: InspectFound, e: Element, sources: Map<object, string>): string | undefined {
  const o = f.store?.jaxb(e);
  return typeof o === 'object' && o !== null ? sources.get(o) : undefined;
}

function ancestorOrSelf(f: InspectFound, e: Element, sources: Map<object, string>): string | undefined {
  for (let a: Element | undefined = e; a !== undefined; a = parent(a)) {
    const r = recorded(f, a, sources);
    if (r !== undefined) return r;
  }
  return undefined;
}

function descendantOrSelf(f: InspectFound, e: Element, sources: Map<object, string>): string | undefined {
  for (const d of iter(e)) {
    const r = recorded(f, d, sources);
    if (r !== undefined) return r;
  }
  return undefined;
}
