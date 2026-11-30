// CR-012 phases 2 and 3: the conformance suite's engine over this package's text model, a mirror of docx4j's
// TextsAdapter (GOLDENS.md, "adapter contract"): a scenario becomes options, and only the statements this
// package implements are advertised, so that every other row stays pending with its phase.
import { readFileSync } from 'node:fs';
import { WordprocessingMLPackage, Texts, PlainText, TextOptions, MarkdownExporter, Inspect } from '../../dist/index.mjs';
import { HTML_READER_ABSENT } from './conformance.mjs';

/**
 * The statements CR-012 phases 2 and 3 implement (its sections 15 and 16). Not among them: REQ-203 (Strict,
 * CR-001 section 17.6); REQ-506, REQ-511, REQ-512, REQ-513 and REQ-604, phase 5's; REQ-705, HTML, which this package doesn't write; REQ-1203, the whole-document goldens,
 * which hold phase 5's content; and the inspector's (REQ-901 to 907, REQ-1204, and docx4j CR-069 phase 4's
 * text.formatting_join).
 */
export const IMPLEMENTED = Object.freeze([
  'REQ-201', 'REQ-202', 'REQ-204',
  'REQ-301', 'REQ-302', 'REQ-303', 'REQ-304', 'REQ-305', 'REQ-306', 'REQ-307',
  'REQ-401', 'REQ-402', 'REQ-403', 'REQ-404', 'REQ-405', 'REQ-406',
  'REQ-501', 'REQ-502', 'REQ-503', 'REQ-504', 'REQ-505', 'REQ-507', 'REQ-508', 'REQ-509', 'REQ-510',
  'REQ-514', 'REQ-515', 'REQ-516', 'REQ-517', 'REQ-518', 'REQ-520',
  'REQ-601', 'REQ-602', 'REQ-603', 'REQ-605', 'REQ-606',
  'REQ-701', 'REQ-702', 'REQ-703', 'REQ-704', 'REQ-706', 'REQ-707', 'REQ-708', 'REQ-709',
  'REQ-801', 'REQ-802', 'REQ-1001', 'REQ-1202',
  // profile: word-text (WD 0.41; CR-012 section 23.1)
  'REQ-1002',
  // w:caps in capitals by the run's language, w:smallCaps as stored, small_caps (docx4j CR-069 phase 1; CR-012 section 24)
  'REQ-607',
  // a drop cap joined to its word, paragraph.drop_cap_joined, drop_caps (CR-069 phase 2; section 24.3)
  'REQ-521',
  // <sup> and <sub> in Markdown, the baseline in plain text, the block model's flag (CR-069 phase 3; section 24.4)
  'REQ-710',
  // broken-part/'s labels this package answers (CR-012 section 31): a custom XML store that cannot be read left out of the
  // binding's candidates (section 28's D3 (c), as WD 0.69 has it), a relationships part read short (CR-032), and Word's
  // default list for a numbering part absent or unreadable (section 28.5, WD 0.76), which docx4j doesn't claim
  'WD 0.69 (c)', 'WD 0.73 (rels)', 'WD 0.72 (2)',
]);

/** A scenario's options: `default` (and `markdown`), or WD options as `name: value`, several `; ` apart. */
export function optionsOf(view, scenario) {
  const options = TextOptions.of({ view });
  if (scenario === undefined || scenario === 'default' || scenario === 'markdown' || scenario.startsWith('html reader')) return options;
  for (const option of scenario.split(';')) {
    const colon = option.indexOf(':');
    if (colon < 0) throw new Error(`Unknown scenario: ${scenario}`);
    options.set(option.slice(0, colon).trim(), option.slice(colon + 1).trim());
  }
  return options;
}

/** The options and format of each of the inspection table's six outputs (INSPECTION.md), as docx4j's `TextsAdapter` makes them. */
export const INSPECTION_OUTPUT_OPTIONS = Object.freeze({
  plain: [() => new TextOptions(), 'plain'],
  markdown: [() => new TextOptions(), 'markdown'],
  blocks: [() => new TextOptions(), 'blocks'],
  hidden: [() => Object.assign(new TextOptions(), { hidden: true }), 'plain'],
  embedded: [() => Object.assign(new TextOptions(), { embedded: true }), 'plain'],
  comments: [() => Object.assign(new TextOptions(), { comments: true }), 'plain'],
});

/**
 * A finding as `expected-inspection.tsv` writes it (docx4j's `TextsAdapter.row`): its location, address, visibility,
 * reveal, its group under each output, its excerpt's length. No capability: this package has no HTML reader (CR-036 D6).
 */
export function inspectionRow(f) {
  const l = f.location;
  const row = {
    kind: f.kind, chain: l.chain.join('>'), part: l.part, path: l.path, start: l.start === undefined ? '' : String(l.start),
    end_path: l.endPath, end: l.end === undefined ? '' : String(l.end), address: f.address ?? '', visible: f.visible,
    reveal: f.reveal.toString(),
  };
  for (const [output, [options, format]] of Object.entries(INSPECTION_OUTPUT_OPTIONS)) row[output] = f.group(options(), format);
  row.excerpt_length = String(f.excerptLength);
  row.excerpt_cut = String(f.excerptCut);
  row.parsed = f.parsed ?? '';
  return row;
}

/** The engine: a package per fixture, loaded once; findings from the warnings and the metadata, as docx4j's adapter makes them. */
export function textsAdapter() {
  const packages = new Map();
  return {
    implementedStatements: () => [...IMPLEMENTED, HTML_READER_ABSENT],
    async extract(fixture, view, scenario, format) {
      if (format !== 'txt' && format !== 'md') throw new Error(`format ${format}`);
      const options = optionsOf(view, scenario);
      // repair is the load's (REQ-207, CR-031): a package per fixture and setting
      const key = `${fixture}\u0000${options.repair}`;
      let pkg = packages.get(key);
      if (!pkg) packages.set(key, (pkg = await WordprocessingMLPackage.load(readFileSync(fixture), { repair: options.repair })));
      const result = await Texts.of(pkg, options);
      const findings = {};
      for (const w of result.warnings) {
        const key = `warning\t${w.kind}\t${w.selector ?? ''}`;
        findings[key] = String(Number(findings[key] ?? 0) + 1);
      }
      // the properties (core, app, custom) by their own names, as the findings table names them
      for (const [k, v] of Object.entries(result.metadata)) {
        if (v !== null && typeof v === 'object') for (const [pk, pv] of Object.entries(v)) findings[`metadata\t${pk}\t`] = String(pv);
        else findings[`metadata\t${k}\t`] = String(v);
      }
      // Markdown with the package for the quote style's indent, as docx4j's adapter writes it
      return { text: format === 'md' ? await MarkdownExporter.export(result, pkg) : PlainText.of(result), findings };
    },
    /**
     * The inspection (CR-036), in the runner's form. Not advertised until phase 3's end, so the runner pends every row on
     * REQ-901 meanwhile; `test/inspect.test.mjs` holds each phase's kinds to the table. REQ-903's `counts` is phase 4's.
     */
    async inspect(fixture) {
      const i = await Inspect.of(await WordprocessingMLPackage.load(readFileSync(fixture)));
      return {
        findings: i.findings.map(inspectionRow),
        status: i.status,
        skipped: i.skipped.map(String),
        undecided: i.undecided.map(String),
        limitations: i.limitations,
      };
    },
  };
}

/** The agreement test's engine: the walk's plain text, and the resolved copy's read with no view logic. */
export function agreementEngine() {
  const options = (view, all) => {
    const o = TextOptions.of({ view });
    if (all) { o.include('headers', 'footers'); o.comments = true; o.hidden = true; o.fieldCodes = true; }
    return o;
  };
  return {
    walk: async (pkg, view, all) => PlainText.of(await Texts.of(pkg, options(view, all))),
    resolved: async (copy, view, all) => PlainText.of(await Texts.ofResolved(copy, options(view, all))),
  };
}
