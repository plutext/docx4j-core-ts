// CR-002 phase E, section 3.6: XPath 1.0 over the custom XML DOM.
//
// Two runtimes, one interface. In a browser or an Office add-in `document.evaluate` is native and
// complete; in Node the `xpath` package (goto100, MIT) is the companion of the @xmldom/xmldom DOM
// the runtime brings, and is an **optional peer dependency** so that an add-in bundle never carries
// it (CR-002 open question 7). `pkg.xpathEngine` is settable, so a consumer with another DOM, or
// one who wants no dynamic import at all, plugs in its own.
//
// Readiness: loading the `xpath` package is asynchronous, and section 3's rule is that only what
// marshals or unmarshals is asynchronous. So the engine is **warmed once** — `await
// pkg.xpathEngine.ready()`, which `pkg.customXmlParts.load()` does for you — and every node call
// afterwards is synchronous. A call before the engine is ready throws, naming the fix.
import { Docx4JException } from '../../opc/exceptions.mjs';
import { serializeXml } from '../../xml/dom.mjs';

/** The XPath result kinds `selectValue` can report. */
export type XPathValue = string | number | boolean | undefined;

/**
 * How an XPaths entry becomes a boolean (OpenDoPE specification v3 section 7.2, table 7, declared
 * in the XPaths part's `booleanConversion` attribute; CR-005 phase A):
 *
 * - `java`: the string value is true only if it equals `true`, ignoring case. `"1"` and `"yes"`
 *   are false. docx4j's `Boolean.parseBoolean`, and the default for a template that declares no
 *   mode.
 * - `xpath1`: XPath 1.0 `boolean()`. A node-set is true if non-empty, a string if non-empty - so
 *   `"false"` is **true**.
 * - `xpath2`: the effective boolean value, a string cast to `xs:boolean` accepting only `true`,
 *   `false`, `1` and `0` - so `"false"` is false and `"yes"` is an **error**. Needs an XPath 2.0
 *   engine: `FontoXPathEngine` from `@docx4j/core-ts/xpath-fonto`.
 */
export type BooleanConversionMode = 'java' | 'xpath1' | 'xpath2';

/**
 * XPath 1.0 over a DOM (CR-002 section 3.6). `select` answers a node set; `selectValue` answers a
 * string, number or boolean result. `namespaces` maps prefixes used in the expression to URIs.
 */
export interface XPathEngine {
  /**
   * Prepares the engine (loads the `xpath` package in Node); idempotent, and cheap once done.
   *
   * `context` is a node from a document the engine will be asked about, when the caller has one:
   * whether a native `document.evaluate` can be used is a property of **that document**, not of
   * the global one, and the two differ in a mixed environment - a jsdom test whose XML is parsed
   * by xmldom has a global `document.evaluate` that cannot evaluate over the parsed tree.
   */
  ready(context?: Node): Promise<void>;
  /** True when `select` and `selectValue` can be called synchronously. */
  readonly isReady: boolean;
  /** The nodes the expression selects; none where its value is a true or false, a number or text. */
  select(expression: string, context: Node, namespaces?: Record<string, string>): Node[];
  selectValue(expression: string, context: Node, namespaces?: Record<string, string>): XPathValue;
  /**
   * The expression as a boolean in one conversion mode, for an engine that can do more than the
   * function {@link booleanValue} can do over `selectValue` - in practice `xpath2`, which needs an
   * XPath 2.0 evaluator. Optional: `XPathEngine` is public and a consumer may implement it, so a
   * required member would break every implementation that predates this. Callers go through
   * {@link booleanValue}, never here.
   */
  booleanValue?(expression: string, context: Node, namespaces: Record<string, string>, mode: BooleanConversionMode): boolean;
}

/**
 * The expression as a boolean in a declared conversion mode (table 7 above).
 *
 * `java` and `xpath1` need nothing an `XPathEngine` does not already have, so they work over any
 * engine: `java` is the string value compared with `true`, `xpath1` is XPath 1.0 `boolean()` of the
 * expression. `xpath2` is delegated to the engine's own `booleanValue` when it has one, and
 * otherwise throws naming the engine to install - which is the specification's REQ-032, a processor
 * evaluating in the declared mode or refusing to process the template.
 */
export function booleanValue(
  engine: XPathEngine,
  expression: string,
  context: Node,
  namespaces: Record<string, string> = {},
  mode: BooleanConversionMode = 'java',
): boolean {
  if (engine.booleanValue) return engine.booleanValue(expression, context, namespaces, mode);
  switch (mode) {
    case 'java': {
      const value = engine.selectValue(expression, context, namespaces);
      return typeof value === 'boolean' ? value : String(value ?? '').toLowerCase() === 'true';
    }
    case 'xpath1': {
      // boolean() is XPath 1.0's own conversion, so the engine applies the rules rather than this.
      const value = engine.selectValue(`boolean(${expression})`, context, namespaces);
      return value === true;
    }
    default:
      throw new Docx4JException(
        `The boolean conversion mode "${mode}" needs an XPath 2.0 engine: `
        + "import { FontoXPathEngine } from '@docx4j/core-ts/xpath-fonto' (npm install fontoxpath) "
        + 'and set pkg.xpathEngine to it',
      );
  }
}

/** What this engine uses of the `xpath` package (typed here: the package is an optional peer). */
interface XPathModule {
  useNamespaces(map: Record<string, string>): (expression: string, node: Node, single?: boolean) => unknown;
  select(expression: string, node: Node, single?: boolean): unknown;
}

// XPathResult constants, spelled out because `XPathResult` is not a global in Node.
const ANY_TYPE = 0;
const NUMBER_TYPE = 1;
const STRING_TYPE = 2;
const BOOLEAN_TYPE = 3;
const ORDERED_NODE_SNAPSHOT_TYPE = 7;

function documentOf(context: Node): Document | undefined {
  return (context.nodeType === 9 ? (context as Document) : context.ownerDocument) ?? undefined;
}

function nativeEvaluatorFor(context: Node): Document | undefined {
  const doc = documentOf(context);
  return doc && typeof (doc as { evaluate?: unknown }).evaluate === 'function' ? doc : undefined;
}

/**
 * The default engine: `document.evaluate` where the runtime has it, else the `xpath` package,
 * imported on `ready()`. The import specifier is a variable so that a bundler does not follow it
 * and a consumer without the optional peer still type-checks.
 */
export class DefaultXPathEngine implements XPathEngine {
  private module: XPathModule | undefined;
  private loading: Promise<void> | undefined;
  /** True when the runtime has a native `document.evaluate` (a browser, a Word add-in). */
  private native = typeof document !== 'undefined' && typeof (document as { evaluate?: unknown }).evaluate === 'function';

  get isReady(): boolean {
    return this.native || this.module !== undefined;
  }

  /**
   * @param context a node from a document this engine will be asked about. Given one, readiness is
   *   decided from **that document** rather than from the global: a global `document.evaluate` says
   *   nothing about a tree some other parser built, and in a mixed environment - jsdom's global
   *   with xmldom's parser, which is what a Node test runner gives when the runtime resolves its
   *   `node` export condition - the global would claim readiness the parsed tree cannot honour.
   *   `pkg.customXmlParts.load()` passes a parsed document for exactly this reason.
   */
  async ready(context?: Node): Promise<void> {
    if (this.module !== undefined) return;
    if (context === undefined ? this.native : nativeEvaluatorFor(context) !== undefined) return;
    this.loading ??= (async () => {
      const specifier = 'xpath';
      try {
        this.module = (await import(/* @vite-ignore */ specifier)) as XPathModule;
      } catch (e) {
        throw new Docx4JException(
          "XPath needs either a DOM with document.evaluate or the optional peer dependency 'xpath' (npm install xpath); "
          + 'set pkg.xpathEngine to your own engine to avoid both',
          { cause: e },
        );
      }
    })();
    await this.loading;
  }

  select(expression: string, context: Node, namespaces: Record<string, string> = {}): Node[] {
    const doc = nativeEvaluatorFor(context);
    if (doc) {
      const result = this.snapshot(doc, expression, context, namespaces);
      const out: Node[] = [];
      if (!result) return out;
      for (let i = 0; i < result.snapshotLength; i++) {
        const node = result.snapshotItem(i);
        if (node) out.push(node);
      }
      return out;
    }
    const value = this.call(expression, context, namespaces);
    return Array.isArray(value) ? (value as Node[]) : isNode(value) ? [value] : [];
  }

  /**
   * The nodes an expression selects, by the host's `document.evaluate`; undefined where its value is no nodes but a true or
   * false, a number or text, as an OpenDoPE position condition's is (`position()=last()`). The host throws there, where the
   * `xpath` package gives the value and `select` no nodes: one such control stopped a whole document being bound in a
   * browser (CR-002 section 74). An expression it can't evaluate throws, as before.
   */
  private snapshot(doc: Document, expression: string, context: Node, namespaces: Record<string, string>): XPathResult | undefined {
    const resolver = resolverFor(namespaces);
    try {
      return doc.evaluate(expression, context, resolver, ORDERED_NODE_SNAPSHOT_TYPE, null);
    } catch (e) {
      let type: number | undefined;
      try {
        type = doc.evaluate(expression, context, resolver, ANY_TYPE, null).resultType;
      } catch {
        // not an expression, or a prefix it can't resolve
      }
      if (type === NUMBER_TYPE || type === STRING_TYPE || type === BOOLEAN_TYPE) return undefined;
      throw e;
    }
  }

  selectValue(expression: string, context: Node, namespaces: Record<string, string> = {}): XPathValue {
    const doc = nativeEvaluatorFor(context);
    if (doc) {
      const result = doc.evaluate(expression, context, resolverFor(namespaces), ANY_TYPE, null);
      switch (result.resultType) {
        case NUMBER_TYPE: return result.numberValue;
        case STRING_TYPE: return result.stringValue;
        case BOOLEAN_TYPE: return result.booleanValue;
        default: {
          const node = result.iterateNext();
          return node ? (node.textContent ?? '') : undefined;
        }
      }
    }
    const value = this.call(expression, context, namespaces);
    if (Array.isArray(value)) {
      const node = value[0] as Node | undefined;
      return node ? (node.textContent ?? '') : undefined;
    }
    if (isNode(value)) return value.textContent ?? '';
    return value === null || value === undefined ? undefined : (value as XPathValue);
  }

  private call(expression: string, context: Node, namespaces: Record<string, string>): unknown {
    if (!this.module) {
      throw new Docx4JException(
        this.native
          ? 'This document cannot be evaluated by the host DOM: it was parsed by another one (jsdom\'s '
            + 'document.evaluate over an xmldom tree, say). Install the optional peer dependency '
            + "'xpath' and await pkg.xpathEngine.ready(node) with a node of this document, or set "
            + 'pkg.xpathEngine to an engine that can read it'
          : 'The XPath engine is not ready yet: await pkg.customXmlParts.load() (or pkg.xpathEngine.ready()) once before selecting nodes',
      );
    }
    const plain = selectPlainPath(expression, context, namespaces);
    if (plain) return plain;
    const select = Object.keys(namespaces).length > 0 ? this.module.useNamespaces(namespaces) : this.module.select;
    return select(expression, context);
  }
}

const STEP = /^(?:([\p{L}_][\p{L}\p{N}_.-]*):)?([\p{L}_][\p{L}\p{N}_.-]*|\*)((?:\[\d+\])*)$/u;
const XMLNS = 'http://www.w3.org/2000/xmlns/';

/**
 * The nodes of a plain path from the root, `/ns0:data[1]/ns0:row[37]/ns0:name[1]` or one ending in `@id`, which is what Word
 * and a repeat's processing write in a binding: each step the children of a name, or the one in a place among them. The same
 * nodes as the `xpath` package's, which sorts all of a step's nodes again for every `[n]`: 400 rows of five bound controls
 * took it 42 seconds to fill, and as long to read (CR-012 section 27.7). And a name matches in its own case alone, as in a
 * browser and in docx4j, where the package takes `Name` for `name` (CR-005 section 7's defect). Undefined for any other expression, and for a
 * prefix `namespaces` lacks, which are the package's to evaluate or to refuse.
 */
function selectPlainPath(expression: string, context: Node, namespaces: Record<string, string>): Node[] | undefined {
  if (!expression.startsWith('/')) return undefined;
  const root = context.nodeType === 9 ? context : context.ownerDocument;
  if (!root) return undefined;
  const parts = expression.slice(1).split('/');
  const steps: { attribute: boolean; uri: string; name: string; places: number[] }[] = [];
  for (const [i, part] of parts.entries()) {
    const attribute = part.startsWith('@');
    const m = STEP.exec(attribute ? part.slice(1) : part);
    if (!m || (attribute && (i < parts.length - 1 || m[2] === '*' || m[3] !== '')) || (m[2] === '*' && m[1])) return undefined;
    const uri = m[1] === undefined ? '' : Object.prototype.hasOwnProperty.call(namespaces, m[1]) ? namespaces[m[1]] : undefined;
    if (uri === undefined || (m[1] !== undefined && uri === '') || uri === XMLNS) return undefined;
    steps.push({ attribute, uri, name: m[2], places: (m[3].match(/\d+/g) ?? []).map(Number) });
  }
  let nodes: Node[] = [root];
  for (const { attribute, uri, name, places } of steps) {
    const matches = (n: Node): boolean => name === '*' || (((n as Element).localName || n.nodeName) === name && ((n as Element).namespaceURI || '') === uri);
    const next: Node[] = [];
    for (const node of nodes) {
      if (attribute) {
        const all = (node as Element).attributes;
        for (let i = 0; i < (all?.length ?? 0); i++) if (matches(all.item(i)!)) next.push(all.item(i)!);
        continue;
      }
      // the first [n] picks among the children of the name; another, `[12][1]`, among the one that picked
      const place = places[0];
      if (places.slice(1).some((again) => again !== 1)) continue;
      let count = 0;
      for (let child = node.firstChild; child; child = child.nextSibling) {
        if (child.nodeType !== 1 || !matches(child)) continue;
        count++;
        if (place === undefined || place === count) next.push(child);
        if (place === count) break;
      }
    }
    nodes = next;
  }
  return nodes;
}

/**
 * Why an engine couldn't evaluate an expression, from what it threw: it is no XPath, or has a prefix nothing declares. A binding
 * pass leaves that control with this in its note, and goes on (CR-002 section 74). This package's own errors, an engine not
 * ready or a part not parsed, say nothing of the expression, and are thrown on.
 */
export function xpathProblem(e: unknown): string {
  if (e instanceof Docx4JException) throw e;
  const message = String((e as { message?: unknown } | undefined)?.message ?? e).replace(/\s+/g, ' ').trim();
  return message.length > 160 ? `${message.slice(0, 157)}...` : message;
}

function isNode(value: unknown): value is Node {
  return typeof value === 'object' && value !== null && typeof (value as { nodeType?: unknown }).nodeType === 'number';
}

function resolverFor(namespaces: Record<string, string>): XPathNSResolver {
  return { lookupNamespaceURI: (prefix: string | null) => (prefix ? namespaces[prefix] ?? null : null) };
}

/**
 * Word's prefix mapping string, `xmlns:ns0='http://x' xmlns:ns1="http://y"`, as a map. The default
 * declaration (`xmlns='...'`) is read under the empty prefix, though XPath 1.0 never uses it.
 */
export function parsePrefixMappings(mappings: string | undefined): Record<string, string> {
  const out: Record<string, string> = {};
  if (!mappings) return out;
  const re = /xmlns(?::([\w.\-]+))?\s*=\s*(['"])(.*?)\2/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(mappings)) !== null) out[m[1] ?? ''] = m[3]!;
  return out;
}

/** The inverse: the `xmlns:ns0='...'` form Word writes into `w:prefixMappings`. */
export function formatPrefixMappings(namespaces: Record<string, string>): string {
  return Object.entries(namespaces)
    .map(([prefix, uri]) => (prefix === '' ? `xmlns='${uri}'` : `xmlns:${prefix}='${uri}'`))
    .join(' ');
}

/** A node's canonical XPath and the prefixes it uses. */
export interface CanonicalXPath {
  xpath: string;
  prefixMappings: string;
}

/**
 * The canonical `/ns0:a[1]/ns0:b[2]` form Word writes for a node (`setMappingByNode`,
 * `CustomXmlNode.xpath`): a location path from the document element down, every step with its
 * position among the siblings of the same name, prefixes allocated ns0, ns1, ... in the order the
 * namespaces are met. A node in no namespace gets no prefix, which is what Word writes too
 * (`/invoice[1]/customer[1]/name[1]` in the OpenDoPE invoice).
 */
export function canonicalXPathOf(node: Node): CanonicalXPath {
  const chain: Node[] = [];
  let current: Node | null = node;
  while (current && current.nodeType !== 9) {
    chain.unshift(current);
    current = current.nodeType === 2 ? ((current as Attr).ownerElement as Node | null) : current.parentNode;
  }
  const prefixes = new Map<string, string>();
  const qname = (namespaceURI: string | null, localName: string): string => {
    if (!namespaceURI) return localName;
    let prefix = prefixes.get(namespaceURI);
    if (prefix === undefined) {
      prefix = `ns${prefixes.size}`;
      prefixes.set(namespaceURI, prefix);
    }
    return `${prefix}:${localName}`;
  };
  const steps: string[] = [];
  for (const item of chain) {
    if (item.nodeType === 2) {
      const attr = item as Attr;
      steps.push(`@${qname(attr.namespaceURI, attr.localName ?? attr.name)}`);
      continue;
    }
    if (item.nodeType === 3 || item.nodeType === 4) {
      steps.push(`text()[${positionOf(item, (n) => n.nodeType === 3 || n.nodeType === 4)}]`);
      continue;
    }
    if (item.nodeType === 8) {
      steps.push(`comment()[${positionOf(item, (n) => n.nodeType === 8)}]`);
      continue;
    }
    const element = item as Element;
    const local = element.localName ?? element.nodeName;
    const ns = element.namespaceURI;
    const position = positionOf(element, (n) => n.nodeType === 1 && ((n as Element).localName ?? n.nodeName) === local && ((n as Element).namespaceURI ?? null) === (ns ?? null));
    steps.push(`${qname(ns, local)}[${position}]`);
  }
  const namespaces: Record<string, string> = {};
  for (const [uri, prefix] of prefixes) namespaces[prefix] = uri;
  return { xpath: `/${steps.join('/')}`, prefixMappings: formatPrefixMappings(namespaces) };
}

function positionOf(node: Node, matches: (candidate: Node) => boolean): number {
  const parent = node.parentNode;
  if (!parent) return 1;
  let position = 0;
  for (let child = parent.firstChild; child; child = child.nextSibling) {
    if (!matches(child)) continue;
    position++;
    if (child === node) return position;
  }
  return position || 1;
}

/** The XML of a node, without an XML declaration (`CustomXmlNode.xml`). */
export function xmlOf(node: Node): string {
  if (node.nodeType === 2) {
    const attr = node as Attr;
    return `${attr.name}="${attr.value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')}"`;
  }
  return serializeXml(node);
}
