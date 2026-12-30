// CR-036: one inspection's state (docx4j's InspectRun, CR-050 section 2.5): its findings so far, its skipped and
// undecided entries, its budgets, and the packages it loaded one level down.
import type { Part } from '../../parts/Part.mjs';
import type { InspectFound } from './InspectWalk.mjs';
import type { InspectStore } from './InspectStore.mjs';

/** An excerpt's bound, in code points (docx4j `Inspect.EXCERPT`, CR-050 D5). */
export const INSPECT_EXCERPT = 200;
/** The findings an inspection makes at most (D11). */
export const INSPECT_MAX_FINDINGS = 10000;
/** The bytes decoded from any one payload at most: 16 MB. */
export const INSPECT_MAX_PAYLOAD_BYTES = 16 * 1024 * 1024;
/** The bytes decoded from payloads in all at most: 64 MB. */
export const INSPECT_MAX_TOTAL_BYTES = 64 * 1024 * 1024;
/** The elements walked in all at most. */
export const INSPECT_MAX_ELEMENTS = 5000000;
/** The skipped entries listed at most; the rest are counted. */
export const INSPECT_MAX_SKIPPED = 1000;

/** The skipped and undecided reasons (REQ-907), docx4j 17.3.7's. */
export const InspectReason = Object.freeze({
  /** Content beyond one level: a chunk or embedded package inside an embedded package or a chunk. */
  DEPTH: 'depth',
  /** A chunk of a type the inspector does not decode (an RTF chunk), or an HTML one without an HTML reader. */
  NOT_DECODED: 'not_decoded',
  /** A payload that cannot be read (a package that won't load, a font that is not TrueType). */
  UNREADABLE: 'unreadable',
  /** A main document part whose root Word opens and shows nothing of (WD REQ-320). */
  UNEXPECTED_ROOT: 'part.unexpected_root',
  /**
   * A part a resolving load (`mcePreprocess: true`) took `mc:AlternateContent` out of: its unselected branches are in no
   * tree, so they can't be inspected (CR-036 D10). This package's own reason, not docx4j's, whose inspector puts each back
   * from the load's record.
   */
  MCE_RESOLVED: 'mce.resolved',
  LIMIT_PAYLOAD_BYTES: 'limit.payload_bytes',
  LIMIT_TOTAL_BYTES: 'limit.total_bytes',
  LIMIT_ELEMENTS: 'limit.elements',
  LIMIT_FINDINGS: 'limit.findings',
  /** A background the inspector cannot determine (a shading pattern, a gradient or picture fill). */
  BACKGROUND_INDETERMINATE: 'background.indeterminate',
  /** A shape neither provably off the page nor provably on it (D4). */
  POSITION_INDETERMINATE: 'position.indeterminate',
  /** A shape whose paragraph has no section to give a page. */
  POSITION_NO_SECTION: 'position.no_section',
});

/** A skipped or undecided entry (REQ-907): a reason at a location, `reason@chain|part|path`. */
export class InspectEntry {
  constructor(
    /** One of `InspectReason`'s, or a load finding's kind. */
    readonly reason: string,
    /** `chain|part|path`: the chain's parts `>` apart, the path empty for a whole part. */
    readonly location: string,
  ) {}

  toString(): string {
    return `${this.reason}@${this.location}`;
  }
}

/** The inspection's budgets (REQ-907); the defaults are docx4j's. */
export interface InspectLimits {
  readonly maxFindings: number;
  readonly maxPayloadBytes: number;
  readonly maxTotalBytes: number;
  readonly maxElements: number;
}

export const DEFAULT_INSPECT_LIMITS: InspectLimits = Object.freeze({
  maxFindings: INSPECT_MAX_FINDINGS,
  maxPayloadBytes: INSPECT_MAX_PAYLOAD_BYTES,
  maxTotalBytes: INSPECT_MAX_TOTAL_BYTES,
  maxElements: INSPECT_MAX_ELEMENTS,
});

/** A global limit reached: the inspection stops (docx4j `InspectRun.Stop`). */
export class InspectStop extends Error {
  constructor(readonly reason: string) {
    super(reason);
    this.name = 'InspectStop';
  }
}

/** A payload's own limit reached: that payload stops, the inspection goes on (docx4j `InspectRun.PayloadLimit`). */
export class InspectPayloadLimit extends Error {
  constructor() {
    super(InspectReason.LIMIT_PAYLOAD_BYTES);
    this.name = 'InspectPayloadLimit';
  }
}

/** A payload being decoded: its bytes are counted as they come. */
export class InspectPayload {
  bytes = 0;

  constructor(private readonly run: InspectRun) {}

  /** More bytes decoded: past the payload's budget it stops, past the total the inspection does. */
  add(n: number): void {
    this.bytes += n;
    if (this.bytes > this.run.limits.maxPayloadBytes) throw new InspectPayloadLimit();
    this.run.totalBytes += n;
    if (this.run.totalBytes > this.run.limits.maxTotalBytes) throw new InspectStop(InspectReason.LIMIT_TOTAL_BYTES);
  }
}

/**
 * One inspection's state (CR-050 section 2.5): its findings so far, its skipped and undecided entries, its budgets,
 * and the packages it loaded one level down (which the text model will read too, so that the addresses within them
 * are its: CR-036 phase 2).
 */
export class InspectRun {
  totalBytes = 0;
  elements = 0;
  readonly found: InspectFound[] = [];
  /**
   * Findings made ahead of their place in the report (what Office would run or fetch outside the stories, found before
   * them), counted against the limit at once and placed where the inventory puts them; a global stop leaves the rest at
   * the report's end, the inventory's place.
   */
  readonly early = new Set<InspectFound>();
  readonly skipped: InspectEntry[] = [];
  private readonly skippedKeys = new Set<string>();
  skippedBeyond = 0;
  readonly undecided: InspectEntry[] = [];
  /** A package read one level down, by the part that holds it. */
  readonly loaded = new Map<Part, unknown>();
  /** Each such package's store, by the same part: its parts' trees, which the text model reads for the addresses (D7). */
  readonly stores = new Map<Part, InspectStore>();
  /** The packages being walked, outermost first: on a global stop, what each has not inspected is listed. */
  readonly walking: InspectStore[] = [];

  constructor(readonly limits: InspectLimits = DEFAULT_INSPECT_LIMITS) {}

  add(f: InspectFound): void {
    if (this.found.length + this.early.size >= this.limits.maxFindings) throw new InspectStop(InspectReason.LIMIT_FINDINGS);
    this.found.push(f);
  }

  /** A finding made ahead of its place: counted now, placed by `place`. */
  addEarly(f: InspectFound): void {
    if (this.found.length + this.early.size >= this.limits.maxFindings) throw new InspectStop(InspectReason.LIMIT_FINDINGS);
    this.early.add(f);
  }

  /** An early finding at its place in the report. */
  place(f: InspectFound): void {
    if (this.early.delete(f)) this.found.push(f);
  }

  /** The early findings not placed (the walk stopped, or failed, before their place), at the report's end. */
  placeRest(): void {
    this.found.push(...this.early);
    this.early.clear();
  }

  /** A skipped entry; one already listed is not listed again (docx4j compares with the listed ones alone). */
  skip(reason: string, location: string): void {
    const key = `${reason}@${location}`;
    if (this.skippedKeys.has(key)) return;
    if (this.skipped.length < INSPECT_MAX_SKIPPED) {
      this.skippedKeys.add(key);
      this.skipped.push(new InspectEntry(reason, location));
    } else {
      this.skippedBeyond++;
    }
  }

  undecide(reason: string, location: string): void {
    this.undecided.push(new InspectEntry(reason, location));
  }

  /** Elements walked: past the budget, the inspection stops. */
  countElements(n: number): void {
    this.elements += n;
    if (this.elements > this.limits.maxElements) throw new InspectStop(InspectReason.LIMIT_ELEMENTS);
  }

  /** Bytes held for the inspection beyond a payload's own (an embedded face's tables): past the total, the inspection stops. */
  charge(n: number): void {
    this.totalBytes += n;
    if (this.totalBytes > this.limits.maxTotalBytes) throw new InspectStop(InspectReason.LIMIT_TOTAL_BYTES);
  }

  /** A payload being decoded: its bytes are counted as they come. */
  payload(): InspectPayload {
    return new InspectPayload(this);
  }

  /** A global limit stopped the inspection: what every package being walked has not inspected is skipped. */
  stopped(reason: string): void {
    for (const p of this.walking) {
      for (const source of p.sources()) if (!p.done.has(source)) this.skip(reason, p.location(source, ''));
    }
  }
}
