// CR-036: the inspector (WD section 9; a port of docx4j 17.3.7's org.docx4j.model.text.Inspect, CR-050): where the text
// an agent holds diverges from the document a person sees and from the file Office would open, reported without judging
// intent. Phase 1: the frame, the inventory and the payloads; the stored stories (phase 2), embedded faces and
// metafiles (phase 3) and REQ-903's counts in an extraction (phase 4) follow.
import type { Part } from '../../parts/Part.mjs';
import type { RelationshipsPart } from '../../parts/RelationshipsPart.mjs';
import { CustomXmlDataStoragePart } from '../../parts/DefaultXmlPart.mjs';
import type { TextPackage } from './TextContext.mjs';
import { TextWarning } from './TextResult.mjs';
import { InspectFinding, InspectLocation } from './InspectFinding.mjs';
import { Inspection } from './Inspection.mjs';
import {
  InspectRun, InspectStop, InspectReason, DEFAULT_INSPECT_LIMITS, INSPECT_EXCERPT, INSPECT_MAX_FINDINGS, INSPECT_MAX_PAYLOAD_BYTES,
  INSPECT_MAX_TOTAL_BYTES, INSPECT_MAX_ELEMENTS, INSPECT_MAX_SKIPPED, type InspectLimits,
} from './InspectRun.mjs';
import { InspectStore } from './InspectStore.mjs';
import { InspectWalk, type InspectFound } from './InspectWalk.mjs';

/**
 * What an inspection reads (CR-036 D2): the package the text model reads (`TextPackage`), widened by the inventory's
 * needs, every part with its name and content type, and the package's relationships. A `WordprocessingMLPackage`
 * satisfies it; so does a host's view of one that answers its main part's contents with the host's own tree, since the
 * main part's contents are read only through `getMainDocumentPart()`, by every route the walk reaches the part by.
 */
export interface InspectPackage extends TextPackage {
  readonly parts: Iterable<Part>;
  readonly relationshipsPart: RelationshipsPart | undefined;
}

/**
 * The inspector (WD section 9, CR-036; docx4j's `Inspect`, CR-050).
 *
 * ```ts
 * const i = await Inspect.of(pkg);
 * for (const f of i.findings) ...
 * i.counts(options, 'plain');   // { unseen, omitted, active, info, lowerBound }
 * ```
 *
 * Three passes make one inspection. **The stored stories, before any selection** (CR-036 phase 2). **The package
 * inventory**: macros, ActiveX, custom XML, the people part, the document variables, `w:updateFields`, `w:rsids`, the
 * properties, every relationship, every chunk and embedded object, ink, and parts of an unknown kind. **The payloads**,
 * decoded by the inspector itself: an HTML, XHTML or MHT chunk scanned for scripts, event handlers and external
 * references, then skipped as `not_decoded`, since this package has no HTML reader (D6); a docx or Flat OPC chunk and
 * an embedded docx, xlsx or pptx inspected one level deep.
 *
 * It is read-only: every part is read through `readContents()`, so an untouched part stays untouched and a save
 * afterwards writes what it would have written before. It never fetches or computes: nothing here calls a network API,
 * and no field is updated. It is browser-safe: nothing it imports needs Node.
 *
 * **Bounds** (REQ-907), each enforced while decoding or walking: at most 10,000 findings; 16 MB decoded from any one
 * payload and 64 MB in all; 5,000,000 elements walked; embedded packages and chunks one level deep. A payload's limit
 * stops that payload; a global limit stops the inspection, and what was not inspected is listed in `skipped` (the first
 * 1,000). Either makes the inspection `PARTIAL`, and its counts lower bounds. What Office would run or fetch outside the
 * stories is found before them, so that a limit reached in them never drops it.
 *
 * Departures from docx4j's names (CLAUDE.md's rule): getters are properties; Java's nested enums are string unions
 * (`InspectStatus`, `InspectFormat`, `InspectCapability`, `InspectVisible`, `InspectGroup`) and its nested classes
 * top-level (`InspectEntry`, `InspectCounts`, `InspectLocation`, `InspectReveal`); `of` is async, since a part's contents
 * are; there is no `capabilitiesOnClassPath()`, the capabilities here being none; docx4j's internal `InspectPackage`
 * class is `InspectStore`, its name taken by the input type.
 */
export class Inspect {
  /** An excerpt's bound, in code points. */
  static readonly EXCERPT = INSPECT_EXCERPT;
  /** The findings an inspection makes at most. */
  static readonly MAX_FINDINGS = INSPECT_MAX_FINDINGS;
  /** The bytes decoded from any one payload at most: 16 MB. */
  static readonly MAX_PAYLOAD_BYTES = INSPECT_MAX_PAYLOAD_BYTES;
  /** The bytes decoded from payloads in all at most: 64 MB. */
  static readonly MAX_TOTAL_BYTES = INSPECT_MAX_TOTAL_BYTES;
  /** The elements walked in all at most. */
  static readonly MAX_ELEMENTS = INSPECT_MAX_ELEMENTS;
  /** The skipped entries listed at most; the rest are counted. */
  static readonly MAX_SKIPPED = INSPECT_MAX_SKIPPED;

  private constructor() {}

  /** The inspection of a package. */
  static async of(pkg: InspectPackage): Promise<Inspection> {
    return inspectWithin(pkg, DEFAULT_INSPECT_LIMITS);
  }
}

/** @internal An inspection under other budgets (docx4j's package-private `Inspect.of(pkg, run)`): for the tests. */
export async function inspectWithin(pkg: InspectPackage, limits: InspectLimits): Promise<Inspection> {
  if (pkg === undefined || pkg === null) throw new TypeError('No package');
  const run = new InspectRun(limits);
  const stopped = await walk(pkg, run);
  if (!stopped) await mainPartRead(pkg, run);
  return new Inspection(run.found.map(findingOf), run.skipped, run.skippedBeyond, run.undecided);
}

/** A finding as the walk made it, as the API gives it; its address is CR-036 phase 2's. */
function findingOf(f: InspectFound): InspectFinding {
  const location = new InspectLocation(f.chain, f.part, f.path, f.start, f.endPath, f.end);
  return new InspectFinding(f.kind, location, undefined, f.visible, f.excerpt, f.summary, f.subject, f.parsed, f.needs);
}

/**
 * The walk reads a main part as XML, whatever its root, so a part that can't be read as a document is told here, or the
 * report would read as a clean one (docx4j CR-079 D9). After the walk, as a global limit refuses the cost of reading it.
 */
async function mainPartRead(pkg: InspectPackage, run: InspectRun): Promise<void> {
  let main: ReturnType<InspectPackage['getMainDocumentPart']>;
  try {
    main = pkg.getMainDocumentPart();
  } catch {
    return; // no main document part
  }
  const location = `|${main.partName.name}|`;
  try {
    await main.readContents();
  } catch {
    run.skip(InspectReason.UNREADABLE, location);
    return;
  }
  if ((main as { unexpectedRoot?: string }).unexpectedRoot !== undefined) run.skip(InspectReason.UNEXPECTED_ROOT, location);
}

/** The three passes; true when a global limit stopped them. */
async function walk(pkg: InspectPackage, run: InspectRun): Promise<boolean> {
  // what the load read around (docx4j CR-075 D2): reported, so the inspection reads as partial
  for (const d of pkg.duplicateEntries ?? []) run.skip(TextWarning.PACKAGE_DUPLICATE_ENTRY, `|${d.entry}|`);
  if (pkg.externalMainPart) run.skip(TextWarning.PACKAGE_EXTERNAL_MAIN_PART, `|${pkg.externalMainPart.partName}|`);
  if (pkg.multipleMainParts) run.skip(TextWarning.PACKAGE_MULTIPLE_MAIN_PARTS, `|${pkg.multipleMainParts.partName}|`);
  for (const r of pkg.relationshipsNamespaces ?? []) run.skip(TextWarning.PACKAGE_RELATIONSHIPS_NAMESPACE, `|${r.partName}|`);
  for (const r of pkg.relationshipsNotRead ?? []) run.skip(TextWarning.PART_NOT_READ, `|${r.partName}|`);
  // a custom XML store that cannot be read, read as absent (docx4j's getUnreadableStores, CR-075 D7)
  for (const part of pkg.parts) {
    if (!(part instanceof CustomXmlDataStoragePart)) continue;
    try {
      await part.parseDocument();
    } catch {
      run.skip(InspectReason.UNREADABLE, `|${part.partName.name}|`);
    }
  }
  const store = new InspectStore(pkg, [], run);
  try {
    await new InspectWalk(store, run, 0, []).walk();
    return false;
  } catch (e) {
    if (!(e instanceof InspectStop)) throw e;
    run.stopped(e.reason);
    return true;
  } finally {
    run.placeRest();
  }
}
