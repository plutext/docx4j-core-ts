#!/usr/bin/env node
// Measures an adapter against docx-platform-tests with an evaluator of our own (CR-023 D2 (a)). A clone of the suite is read as data,
// its scenario.json, input.docx and expected/document.xml files: nothing in it is run. The rules are those of the suite's
// docs/scenario-dsl.md, version 1.8, and docs/adapter-protocol.md.
//
//   node measure.mjs <suite> [--results out.json] [--adapter '["cmd", "arg", ...]']
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { spawnSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { join, posix } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { DOMParser } from '@xmldom/xmldom';
import { unzipSync, strFromU8 } from 'fflate';
import xpath from 'xpath';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const XML = 'http://www.w3.org/XML/1998/namespace';
const XMLNS = 'http://www.w3.org/2000/xmlns/';

const parse = (text) => new DOMParser().parseFromString(text, 'text/xml');
const select = xpath.useNamespaces({ w: W, r: R });
const isW = (node, name) => node?.nodeType === 1 && node.namespaceURI === W && node.localName === name;
const childrenOf = (node, name) => [...Array(node?.childNodes.length ?? 0).keys()].map((i) => node.childNodes.item(i)).filter((child) => (name ? isW(child, name) : child.nodeType === 1));
const childOf = (node, ...path) => path.reduce((at, name) => childrenOf(at, name)[0], node);
const all = (node, name) => { const list = node.getElementsByTagNameNS(W, name); return [...Array(list.length).keys()].map((i) => list.item(i)); };
const val = (node, name = 'val') => (node?.hasAttributeNS(W, name) ? node.getAttributeNS(W, name) : undefined);

/** A `w:t`'s text, trimmed unless `xml:space` keeps it, as the suite's body text projection reads it. */
const textOf = (t) => (t.getAttributeNS(XML, 'space') === 'preserve' ? t.textContent : t.textContent.trim());

/** The body text projection: every `w:p` under `w:body`, its `w:t` text, joined with line feeds. */
export function bodyText(document) {
  return all(all(document, 'body')[0] ?? document, 'p').map((p) => all(p, 't').map(textOf).join('')).join('\n');
}

/** The output package: its parts, resolved by relationship and never by name. */
class Package {
  constructor(bytes) {
    this.entries = unzipSync(bytes);
    this.types = parse(this.text('[Content_Types].xml')).documentElement;
    const main = this.relationshipsOf('').filter(({ type }) => type === `${R}/officeDocument`);
    if (main.length !== 1) throw new Error(`${main.length} officeDocument relationships`);
    this.main = main[0].target;
    this.document = parse(this.text(this.main));
  }
  text(name) {
    const bytes = this.entries[name];
    if (!bytes) throw new Error(`no part ${name}`);
    return strFromU8(bytes).replace(/^\uFEFF/, '');
  }
  relationshipsOf(source) {
    const name = posix.join(posix.dirname(source || 'x'), '_rels', `${posix.basename(source)}.rels`);
    if (!this.entries[name]) return [];
    return childrenOf(parse(this.text(name)).documentElement).map((item) => {
      const [id, type, target, mode] = ['Id', 'Type', 'Target', 'TargetMode'].map((attribute) => item.getAttribute(attribute));
      const external = mode === 'External';
      return { id, type, external, target: external ? target : posix.join(posix.dirname(source || 'x'), target.startsWith('/') ? posix.relative(`/${posix.dirname(source || 'x')}`, target) : target) };
    });
  }
  contentTypeOf(name) {
    const items = childrenOf(this.types);
    const override = items.find((item) => item.localName === 'Override' && item.getAttribute('PartName').toLowerCase() === `/${name}`.toLowerCase());
    const extension = posix.extname(name).slice(1).toLowerCase();
    return (override ?? items.find((item) => item.localName === 'Default' && item.getAttribute('Extension').toLowerCase() === extension))?.getAttribute('ContentType');
  }
  /** The one part of a type the main part names. */
  related(type) {
    const found = this.relationshipsOf(this.main).filter((item) => item.type === type && !item.external);
    if (found.length !== 1) throw new Error(`${found.length} parts with relationship type ${type}`);
    return found[0].target;
  }
  resolve(asserted = { partResolution: 'mainDocumentPart' }) {
    let name;
    if (asserted.partResolution === 'mainDocumentPart') name = this.main;
    else if (asserted.partResolution === 'relationshipFromMainPart') name = this.related(asserted.relationshipTypeUri);
    else {
      const kind = asserted.partResolution;   // headerReference or footerReference
      const type = asserted[`${kind}Type`];
      const reference = all(this.document, kind).find((item) => (val(item, 'type') ?? 'default') === type);
      if (!reference) throw new Error(`no w:${kind} of type ${type}`);
      const target = this.relationshipsOf(this.main).find((item) => item.id === reference.getAttributeNS(R, 'id') && item.type === `${R}/${kind.replace('Reference', '')}`);
      if (!target) throw new Error(`the w:${kind} names no such part`);
      name = target.target;
    }
    if (asserted.expectedContentType && this.contentTypeOf(name) !== asserted.expectedContentType) throw new Error(`${name} is ${this.contentTypeOf(name)}`);
    return { name, document: name === this.main ? this.document : parse(this.text(name)) };
  }
}

// ---- canonicalXmlEquals: the suite's canonical form ----

const REVISIONS = new Set(['ins', 'del', 'moveFrom', 'moveTo', 'cellIns', 'cellDel', 'cellMerge']);

function canonical(element) {
  const wml = element.namespaceURI === W;
  const attributes = [];
  for (let i = 0; i < element.attributes.length; i++) {
    const { namespaceURI: namespace, localName, name, value } = element.attributes.item(i);
    const local = localName ?? name;
    if (namespace === XMLNS || name === 'xmlns' || (namespace === XML && local === 'space')) continue;
    if (namespace === W && (local.startsWith('rsid') || (local === 'id' && wml && REVISIONS.has(element.localName)))) continue;
    attributes.push(`{${namespace ?? ''}}${local}=${value}`);
  }
  const node = { name: `{${element.namespaceURI ?? ''}}${element.localName}`, attributes: attributes.sort(), children: [] };
  if (wml && ['t', 'delText'].includes(element.localName)) { node.children.push(textOf(element)); return node; }
  const elements = childrenOf(element);
  for (let i = 0; i < element.childNodes.length; i++) {
    const child = element.childNodes.item(i);
    if (child.nodeType === 1) node.children.push(canonical(child));
    else if ((child.nodeType === 3 || child.nodeType === 4) && !(elements.length > 0 && child.nodeValue.trim() === '')) node.children.push(child.nodeValue);
  }
  node.children = mergeRuns(node.children);
  return node;
}

/** Runs next to each other with the same properties read as one, and so do the texts next to each other in it. */
function mergeRuns(children) {
  const isRun = (node) => node?.name === `{${W}}r` && node.attributes.length === 0;
  const isProperties = (node) => node.name === `{${W}}rPr`;
  const properties = (run) => JSON.stringify(run.children.find(isProperties) ?? null);
  const out = [];
  for (const child of children) {
    const last = out.at(-1);
    if (!isRun(child) || !isRun(last) || properties(child) !== properties(last)) { out.push(child); continue; }
    last.children = [...last.children, ...child.children.filter((node) => !isProperties(node))].reduce((items, node) => {
      const before = items.at(-1);
      if (node.name === `{${W}}t` && before?.name === node.name) before.children = [`${before.children[0] ?? ''}${node.children[0] ?? ''}`];
      else items.push(node);
      return items;
    }, []);
  }
  return out;
}

// ---- the assertions ----

const within = (node, names) => { for (let at = node.parentNode; at; at = at.parentNode) if (names.some((name) => isW(at, name))) return true; return false; };
const visibleText = (element) => all(element, 't').filter((t) => !within(t, ['del', 'moveFrom'])).map(textOf).join('');

/** The text between a comment's range markers, and whether its reference is there. */
function anchorOf(document, id) {
  let open = false;
  let text = '';
  let referenced = false;
  for (const node of select('//w:commentRangeStart | //w:commentRangeEnd | //w:commentReference | //w:t', document)) {
    if (node.localName === 't') { if (open) text += textOf(node); continue; }
    if (val(node, 'id') !== id) continue;
    if (node.localName === 'commentReference') referenced = true; else open = node.localName === 'commentRangeStart';
  }
  return { referenced, text };
}

/** The `w:numFmt` a paragraph's numbering resolves to: its own `w:numPr`, else its style's, through the numbering part. */
function numberFormatOf(pkg, paragraph) {
  let numPr = childOf(paragraph, 'pPr', 'numPr');
  if (!numPr) {
    const styles = pkg.resolve({ partResolution: 'relationshipFromMainPart', relationshipTypeUri: `${R}/styles` }).document;
    const seen = new Set();
    for (let id = val(childOf(paragraph, 'pPr', 'pStyle')); id && !numPr && !seen.has(id); ) {
      seen.add(id);
      const style = all(styles, 'style').find((item) => val(item, 'styleId') === id);
      numPr = childOf(style, 'pPr', 'numPr');
      id = val(childOf(style, 'basedOn'));
    }
  }
  const [numId, level] = [val(childOf(numPr, 'numId')), val(childOf(numPr, 'ilvl')) ?? '0'];
  const numbering = pkg.resolve({ partResolution: 'relationshipFromMainPart', relationshipTypeUri: `${R}/numbering` }).document;
  const num = all(numbering, 'num').find((item) => val(item, 'numId') === numId);
  const levelOf = (node) => childrenOf(node, 'lvl').find((item) => val(item, 'ilvl') === level);
  const override = childrenOf(num, 'lvlOverride').find((item) => val(item, 'ilvl') === level);
  const abstract = all(numbering, 'abstractNum').find((item) => val(item, 'abstractNumId') === val(childOf(num, 'abstractNumId')));
  return val(childOf(levelOf(override) ?? levelOf(abstract), 'numFmt'));
}

/** Each assertion kind: true where it holds, else what was found. */
const ASSERTIONS = {
  xpathQueryCount: (pkg, { xpathExpression, expectedCount, assertedPart }) => {
    const { name, document } = pkg.resolve(assertedPart);
    const count = select(xpathExpression, document).length;
    return count === expectedCount || `${xpathExpression} selects ${count} in ${name}, not ${expectedCount}`;
  },
  xpathQueryExists: (pkg, { xpathExpression, assertedPart }) => {
    const { name, document } = pkg.resolve(assertedPart);
    return select(xpathExpression, document).length > 0 || `${xpathExpression} selects nothing in ${name}`;
  },
  xpathElementTextEquals: (pkg, { xpathExpression, expectedText, assertedPart }) => {
    const found = select(xpathExpression, pkg.resolve(assertedPart).document);
    if (found.length !== 1) return `${xpathExpression} selects ${found.length}, not one`;
    return visibleText(found[0]) === expectedText || `its text is ${JSON.stringify(visibleText(found[0]))}`;
  },
  documentTextContainsAtOffset: (pkg, { expectedSubstring, expectedOffset }) => {
    const text = bodyText(pkg.document);
    return text.startsWith(expectedSubstring, expectedOffset) || `at ${expectedOffset}: ${JSON.stringify(text.slice(expectedOffset, expectedOffset + expectedSubstring.length))}`;
  },
  ignorableNamespaceDeclared: (pkg, { xpathExpression, expectedNamespaceUri, assertedPart }) => {
    const found = select(xpathExpression, pkg.resolve(assertedPart).document);
    if (found.length !== 1) return `${xpathExpression} selects ${found.length}, not one`;
    for (let at = found[0].nodeType === 2 ? found[0].ownerElement : found[0]; at?.nodeType === 1; at = at.parentNode) {
      if (at.getAttributeNS(MC, 'Ignorable')?.trim().split(/\s+/).some((prefix) => prefix && at.lookupNamespaceURI(prefix) === expectedNamespaceUri)) return true;
    }
    return `no mc:Ignorable in scope names ${expectedNamespaceUri}`;
  },
  hyperlinkResolvesToExternalUrl: (pkg, { hyperlinkDisplayText, expectedTargetUrl }) => {
    const links = all(pkg.document, 'hyperlink').filter((link) => all(link, 't').map(textOf).join('') === hyperlinkDisplayText);
    const targets = links.map((link) => pkg.relationshipsOf(pkg.main).find((item) => item.id === link.getAttributeNS(R, 'id')));
    return targets.some((item) => item?.external && item.type === `${R}/hyperlink` && item.target === expectedTargetUrl) || `${links.length} link(s) with that text, to ${targets.map((item) => item?.target)}`;
  },
  commentExistsWithTextAndAnchor: (pkg, { expectedCommentText, expectedAuthorName, expectedAnchorText }) => {
    const { document } = pkg.resolve({ partResolution: 'relationshipFromMainPart', relationshipTypeUri: `${R}/comments` });
    const comments = all(document, 'comment').filter((comment) => all(comment, 't').map(textOf).join('').includes(expectedCommentText)
      && (expectedAuthorName === undefined || val(comment, 'author') === expectedAuthorName));
    const anchors = comments.map((comment) => anchorOf(pkg.document, val(comment, 'id')));
    return anchors.some(({ referenced, text }) => referenced && text.includes(expectedAnchorText ?? '')) || `${comments.length} such comment(s), anchored ${JSON.stringify(anchors)}`;
  },
  paragraphNumberingResolvesToFormat: (pkg, { anchorText, expectedNumberFormat }) => {
    const paragraph = all(pkg.document, 'p').find((p) => all(p, 't').map(textOf).join('').includes(anchorText));
    if (!paragraph) return `no paragraph contains ${JSON.stringify(anchorText)}`;
    const format = numberFormatOf(pkg, paragraph);
    return format === expectedNumberFormat || `it resolves to ${format}`;
  },
  canonicalXmlEquals: (pkg, _, expected) => {
    const [mine, wanted] = [pkg.document, parse(expected)].map((document) => JSON.stringify(canonical(document.documentElement)));
    if (mine === wanted) return true;
    let at = 0;
    while (mine[at] === wanted[at]) at++;
    return `from ${at}: ${mine.slice(Math.max(0, at - 40), at + 80)} | expected ${wanted.slice(Math.max(0, at - 40), at + 80)}`;
  },
};

/** One scenario's status and what each failed assertion found. */
async function measure(suite, group, id, adapter, invariants, scratch) {
  const at = join(suite, 'scenarios', group, id);
  const scenario = JSON.parse(await readFile(join(at, 'scenario.json'), 'utf8'));
  const [operation, output] = [join(scratch, `${id}.json`), join(scratch, `${id}.docx`)];
  await writeFile(operation, JSON.stringify(scenario.operationDescriptor));
  const [command, ...args] = adapter;
  const ran = spawnSync(command, [...args, '--protocol-version', '1', '--operation', operation, '--input', join(at, scenario.inputDocumentPath), '--output', output], { encoding: 'utf8', timeout: 120_000 });
  if (ran.status === 2) return { group, id, status: 'unsupported', details: [ran.stdout.trim()] };
  if (ran.status !== 0) return { group, id, status: 'error', details: [(ran.stderr || String(ran.error ?? ran.status)).trim().slice(-400)] };
  const results = [];
  let pkg;
  try { pkg = new Package(new Uint8Array(await readFile(output))); } catch (e) { return { group, id, status: 'error', details: [`the output isn't read: ${e.message}`] }; }
  for (const assertion of scenario.assertionList) {
    const check = ASSERTIONS[assertion.assertionKind];
    let found;
    try {
      const expected = assertion.expectedDocumentPath ? await readFile(join(at, assertion.expectedDocumentPath), 'utf8') : undefined;
      found = check ? check(pkg, assertion, expected) : 'an assertion this evaluator does not know';
    } catch (e) { found = e.message; }
    results.push({ kind: assertion.assertionKind, passed: found === true, detail: found === true ? undefined : found });
  }
  const failed = results.filter(({ passed }) => !passed);
  const status = invariants.has(id) ? (failed.length ? 'invariant-fail' : 'invariant-pass')
    : failed.some(({ kind }) => kind !== 'canonicalXmlEquals') ? 'fail' : failed.length ? 'pass-divergent' : 'pass';
  return { group, id, status, assertions: results.map(({ kind, passed }) => ({ kind, passed })), details: failed.map(({ kind, detail }) => `${kind}: ${detail}`) };
}

/** Every scenario in a clone of the suite, through one adapter's command. */
export async function measureAll(suite, adapter = [process.execPath, fileURLToPath(new URL('run-adapter.mjs', import.meta.url))]) {
  const { mappings } = JSON.parse(await readFile(join(suite, 'registry/scenario-capabilities.json'), 'utf8'));
  const invariants = new Set(mappings.filter(({ oracleClasses }) => oracleClasses.includes('metamorphic-invariant')).map(({ scenarioId }) => scenarioId));
  const scratch = await mkdtemp(join(tmpdir(), 'platform-tests-'));
  try {
    const out = [];
    for (const group of (await readdir(join(suite, 'scenarios'))).sort()) {
      for (const id of (await readdir(join(suite, 'scenarios', group))).sort()) out.push(await measure(suite, group, id, adapter, invariants, scratch));
    }
    return out;
  } finally {
    await rm(scratch, { recursive: true });
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  const args = process.argv.slice(2);
  const option = (name) => { const at = args.indexOf(name); return at < 0 ? undefined : args.splice(at, 2)[1]; };
  const [results, adapter] = [option('--results'), option('--adapter')];
  if (!args[0]) throw new Error("usage: node measure.mjs <suite> [--results out.json] [--adapter '[\"cmd\", ...]']");
  const rows = await measureAll(args[0], adapter && JSON.parse(adapter));
  for (const { group, id, status, details } of rows) console.log(`${status.padEnd(15)} ${group}/${id}${status.endsWith('pass') ? '' : `\n                ${details.join('\n                ')}`}`);
  const totals = new Map();
  for (const { status } of rows) totals.set(status, (totals.get(status) ?? 0) + 1);
  console.log(`${rows.length} scenarios: ${[...totals].map(([status, count]) => `${count} ${status}`).join(', ')}`);
  if (results) await writeFile(results, `${JSON.stringify(rows, null, 1)}\n`);
}
