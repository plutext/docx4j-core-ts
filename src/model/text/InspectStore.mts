// CR-036: a package as the inspector reads it (docx4j's InspectPackage, CR-050): its parts by name, each XML part's DOM
// (a typed part marshalled, its elements linked to their objects), each binary part's bytes, and its relationships with
// their targets resolved. Nothing in the package is changed: every typed part is read through `readContents()`, so an
// untouched part is read privately and stays untouched, and the main part through `getMainDocumentPart()` (CR-036 D2).
import type { Jsonix } from '@docx4j/generated-objects-ts';
import { Part } from '../../parts/Part.mjs';
import { XmlPart } from '../../parts/XmlPart.mjs';
import { DefaultXmlPart } from '../../parts/DefaultXmlPart.mjs';
import { BinaryPart } from '../../parts/BinaryPart.mjs';
import type { RelationshipsPart } from '../../parts/RelationshipsPart.mjs';
import { serializeXml } from '../../xml/dom.mjs';
import { Dom, marshal, children, is, attr, REL, W } from './InspectXml.mjs';
import { InspectReason, InspectStop, type InspectRun } from './InspectRun.mjs';
import { mceResolvedIn } from '../../opc/mce/preprocessor.mjs';

/** As much of a package as the store reads: its parts, its relationships and, for a document, its main part. */
export interface StoredPackage {
  readonly parts: Iterable<Part>;
  readonly relationshipsPart: RelationshipsPart | undefined;
  getMainDocumentPart?(): unknown;
  /** The options it was loaded with, `repair` among them: under `'word'` a bound control is read as Word's repair leaves it (REQ-509). */
  readonly loadOptions?: { readonly repair?: 'refuse' | 'word' | 'all' };
  /** The language of last resort (CR-042). */
  readonly defaultLanguage?: string;
  /** What a bound control's XPath is evaluated by (`sdt.stored_surface`); a package without one reads every surface as stale-free. */
  readonly xpathEngine?: { ready(context: Node): Promise<void>; select(xpath: string, context: Node, namespaces?: Record<string, string>): Node[] };
}

/** A relationship as stored. */
export interface StoredRel {
  readonly id: string | undefined;
  readonly type: string;
  /** The target as written where external, else resolved to a part name. */
  readonly target: string | undefined;
  readonly external: boolean;
  readonly element: Element;
}

/** A main part as `getMainDocumentPart()` gives it: what its contents are read through. */
interface MainView {
  readonly partName: { readonly name: string };
  readonly rootName?: { readonly namespaceURI: string; readonly localPart: string } | undefined;
  readContents(): Promise<unknown>;
}

function isMainView(v: unknown): v is MainView {
  return typeof v === 'object' && v !== null && typeof (v as MainView).readContents === 'function'
    && typeof (v as MainView).partName?.name === 'string';
}

/** Whether bytes begin, after a byte order mark and white space, with `<`. */
function looksLikeXml(b: Uint8Array): boolean {
  let i = 0;
  if (b.length >= 3 && b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) i = 3;
  while (i < b.length && (b[i] === 0x20 || (b[i]! >= 0x09 && b[i]! <= 0x0d) || (b[i]! >= 0x1c && b[i]! <= 0x1f))) i++;
  return i < b.length && b[i] === 0x3c;
}

/** A path with its `.` and `..` steps resolved (posixpath.normpath). */
export function normalizePath(path: string): string {
  const steps: string[] = [];
  for (const s of path.split('/')) {
    if (s === '' || s === '.') continue;
    if (s === '..') {
      steps.pop();
      continue;
    }
    steps.push(s);
  }
  return `/${steps.join('/')}`;
}

/** The inspector's reading of one package, at its place in the chain of containing packages. */
export class InspectStore {
  readonly chain: readonly string[];
  private readonly parts = new Map<string, Part>();
  private readonly doms = new Map<string, Dom | undefined>();
  private readonly relsCache = new Map<string, StoredRel[]>();
  /** The main part as `getMainDocumentPart()` gives it, where the package has one: its contents are read there (D2). */
  private readonly mainView: MainView | undefined;
  /** The parts (and relationships parts) inspected, so that a global stop can list the rest. */
  readonly done = new Set<string>();
  /** Each typed part's tree as the inspection read and marshalled it: the text model's record reads these (D7). */
  private readonly trees = new Map<string, Jsonix.TypedNamedValue<unknown>>();
  /** The tree object each element of this package's snapshots was marshalled from. */
  private readonly objects = new WeakMap<Element, unknown>();

  constructor(readonly pkg: StoredPackage, chain: readonly string[], readonly run: InspectRun) {
    this.chain = [...chain];
    for (const p of [...pkg.parts].sort((a, b) => compare(a.partName.name, b.partName.name))) this.parts.set(p.partName.name, p);
    let view: unknown;
    try {
      view = typeof pkg.getMainDocumentPart === 'function' ? pkg.getMainDocumentPart() : undefined;
    } catch {
      view = undefined; // a package with no main document part
    }
    this.mainView = isMainView(view) && this.parts.has(view.partName.name) ? view : undefined;
  }

  /** The part names, sorted, relationships parts aside. */
  partNames(): string[] {
    return [...this.parts.keys()];
  }

  /** What an inspection reads: every part and every relationships part. */
  sources(): string[] {
    const out: string[] = [];
    if (this.pkg.relationshipsPart) out.push(this.pkg.relationshipsPart.partName.name);
    for (const [name, part] of this.parts) {
      out.push(name);
      const rp = part.relationshipsPart;
      if (rp) out.push(rp.partName.name);
    }
    return out;
  }

  /** `chain|part|path` */
  location(part: string, path: string | undefined): string {
    return `${this.chain.join('>')}|${part}|${path ?? ''}`;
  }

  has(part: string | undefined): boolean {
    return part !== undefined && this.parts.has(part);
  }

  part(name: string | undefined): Part | undefined {
    return name === undefined ? undefined : this.parts.get(name);
  }

  contentType(part: string): string | undefined {
    return this.parts.get(part)?.contentType || undefined;
  }

  /** A part's DOM, read once and counted against the element budget; undefined for a part that is not XML or can't be read. */
  async dom(name: string): Promise<Dom | undefined> {
    if (this.doms.has(name)) return this.doms.get(name);
    let dom: Dom | undefined;
    let p: Part | undefined = this.parts.get(name);
    if (p === undefined && this.pkg.relationshipsPart?.partName.name === name) p = this.pkg.relationshipsPart;
    if (p === undefined) p = this.relationshipsPartNamed(name);
    try {
      if (p instanceof XmlPart) {
        const tree = await this.typedElementOf(p);
        this.trees.set(name, tree);
        dom = await marshal(tree, this.run, this.objects);
        // a resolving load took elements out of it: their unselected branches can't be inspected (D10)
        if (mceResolvedIn(p) > 0) this.run.skip(InspectReason.MCE_RESOLVED, this.location(name, ''));
      } else if (p instanceof DefaultXmlPart) {
        dom = Dom.of(await p.parseDocument());
      } else if (p instanceof BinaryPart) {
        const bytes = await p.getBytes();
        if (looksLikeXml(bytes)) dom = Dom.parse(bytes);
      }
    } catch (e) {
      if (e instanceof InspectStop) throw e;
      dom = undefined;
    }
    this.doms.set(name, dom);
    if (dom !== undefined) this.run.countElements(dom.elements);
    return dom;
  }

  /**
   * A typed part's tree: the main part's through `getMainDocumentPart()`, which a host's view of the package answers with
   * its own tree (D2); any other's through `readContents()`, privately where the part is untouched.
   */
  private async typedElementOf(p: XmlPart<unknown>): Promise<Jsonix.TypedNamedValue<unknown>> {
    if (this.mainView !== undefined && p.partName.name === this.mainView.partName.name) {
      const value = await this.mainView.readContents();
      const root = this.mainView.rootName ?? { namespaceURI: W, localPart: 'document' };
      return { name: { namespaceURI: root.namespaceURI, localPart: root.localPart }, value } as Jsonix.TypedNamedValue<unknown>;
    }
    return p.readTypedElement();
  }

  /** A relationships part by its name, found through its source part. */
  private relationshipsPartNamed(name: string): RelationshipsPart | undefined {
    for (const p of this.parts.values()) {
      const rp = p.relationshipsPart;
      if (rp && rp.partName.name === name) return rp;
    }
    return undefined;
  }

  /** A part's root element, or undefined. */
  async xml(name: string): Promise<Element | undefined> {
    return (await this.dom(name))?.root;
  }

  /** An element's canonical path in its part, whose DOM has been read. */
  path(part: string, e: Element): string {
    return this.doms.get(part)?.paths.of(e) ?? '';
  }

  /** The tree object an element was marshalled from, or undefined. */
  object(part: string, e: Element): unknown {
    return this.doms.get(part)?.objects.get(e);
  }

  /** The tree object an element of any of this package's snapshots was marshalled from (docx4j's `jaxb`), or undefined. */
  jaxb(e: Element | undefined): unknown {
    return e === undefined ? undefined : this.objects.get(e);
  }

  /** A typed part's contents as the inspection read them, or undefined where it hasn't read the part (D7's record reads these). */
  treeOf(name: string): unknown {
    return this.trees.get(name)?.value;
  }

  /** A binary part's bytes, or undefined. */
  async bytes(name: string): Promise<Uint8Array | undefined> {
    const p = this.parts.get(name);
    if (!(p instanceof BinaryPart)) return undefined;
    try {
      return await p.getBytes();
    } catch {
      return undefined;
    }
  }

  /**
   * A part's size in bytes, for a payload's budget: a binary part's bytes, else the bytes a save would write for it (an
   * SVG this package's registry made an XML part), read without changing it; 0 where it has none.
   */
  async size(name: string): Promise<number> {
    const p = this.parts.get(name);
    try {
      if (p instanceof BinaryPart) return (await p.getBytes()).length;
      if (p instanceof DefaultXmlPart) return new TextEncoder().encode(serializeXml(await p.parseDocument())).length;
    } catch {
      return 0;
    }
    return 0;
  }

  /** The name of the relationships part of a part (`/` the package). */
  relsPart(part: string): string {
    const rp = part === '/' ? this.pkg.relationshipsPart : this.parts.get(part)?.relationshipsPart;
    if (rp) return rp.partName.name;
    const slash = part.lastIndexOf('/');
    return `${part.substring(0, slash + 1)}_rels/${part.substring(slash + 1)}.rels`;
  }

  /** A part's relationships (`/` the package's), as stored, their internal targets resolved. */
  async rels(part: string): Promise<StoredRel[]> {
    const known = this.relsCache.get(part);
    if (known !== undefined) return known;
    const out: StoredRel[] = [];
    const rp = part === '/' ? this.pkg.relationshipsPart : this.parts.get(part)?.relationshipsPart;
    if (rp) {
      const root = await this.xml(rp.partName.name);
      const base = part === '/' ? '/' : part.substring(0, part.lastIndexOf('/') + 1);
      for (const e of children(root)) {
        if (!is(e, REL, 'Relationship')) continue;
        const external = attr(e, null, 'TargetMode') === 'External';
        let target = attr(e, null, 'Target');
        if (!external && target !== undefined) target = target.startsWith('/') ? normalizePath(target) : normalizePath(base + target);
        out.push({ id: attr(e, null, 'Id'), type: attr(e, null, 'Type') ?? '', target, external, element: e });
      }
    }
    this.relsCache.set(part, out);
    return out;
  }

  /** The target of a part's relationship by id, or undefined. */
  async target(part: string, id: string | undefined): Promise<string | undefined> {
    if (id === undefined) return undefined;
    for (const r of await this.rels(part)) if (r.id === id) return r.target;
    return undefined;
  }

  /** The target of a part's relationship by id, its relationships read already (`rels`); undefined otherwise. */
  targetKnown(part: string, id: string | undefined): string | undefined {
    if (id === undefined) return undefined;
    for (const r of this.relsCache.get(part) ?? []) if (r.id === id) return r.target;
    return undefined;
  }

  /** The internal targets of a part's relationships whose type ends so. */
  async byType(part: string | undefined, suffix: string): Promise<string[]> {
    const out: string[] = [];
    if (part === undefined) return out;
    for (const r of await this.rels(part)) if (!r.external && r.type.endsWith(suffix) && r.target !== undefined) out.push(r.target);
    return out;
  }

  /** The main part: the package relationship of type `officeDocument`'s target. */
  async main(): Promise<string | undefined> {
    for (const r of await this.rels('/')) if (!r.external && r.type.endsWith('/officeDocument')) return r.target;
    return undefined;
  }
}

/** Java's `String.compareTo`: by UTF-16 code unit. */
function compare(a: string, b: string): number {
  return a < b ? -1 : a > b ? 1 : 0;
}
