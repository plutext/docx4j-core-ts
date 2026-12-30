// CR-012 D3: Body.outline() and pkg.outline() read the text model. The paragraph text is the model's (hidden
// text left out, a deleted mark joined, the view's), each text box's paragraphs follow their anchor at
// `textbox:` addresses, flagged, and the options are the model's; the shape is the outline's own.
import { setOutlineReader } from '../content/outline.mjs';
import type { Body, Outline, OutlineParagraph, OutlineTable } from '../content/Body.mjs';
import type { Part } from '../../parts/Part.mjs';
import { Extractor } from './Extractor.mjs';
import { PackageTrees, TextContext } from './TextContext.mjs';
import type { TextOptions, TextOptionsInit } from './TextOptions.mjs';
import type { TextBlock, TextStory } from './TextResult.mjs';
import { contextFor, optionsOf, isPackage } from './Texts.mjs';
import { tableRunOf, defaultTableStyleIdOf } from '../content/touchingTables.mjs';
import { type Element, typeNameOf } from '../content/tree.mjs';
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';

/** The story a body's blocks are in, from its address prefix. */
function storyOf(prefix: string): TextStory {
  const kind = prefix.split(':')[0];
  switch (kind) {
    case 'header': return 'HEADER';
    case 'footer': return 'FOOTER';
    case 'footnote': return 'FOOTNOTE';
    case 'endnote': return 'ENDNOTE';
    case 'comment': return 'COMMENT';
    default: return 'MAIN';
  }
}

/** The outline of blocks: each paragraph with its address, paraId, style and text, each table with its size; a cell's blocks after its table. */
export function outlineOfBlocks(blocks: readonly TextBlock[]): Outline {
  const paragraphs: OutlineParagraph[] = [];
  const tables: OutlineTable[] = [];
  const visit = (list: readonly TextBlock[]): void => {
    for (const block of list) {
      if (block.kind === 'PARAGRAPH') {
        const entry: OutlineParagraph = { address: block.address, style: block.style ?? 'Normal', text: block.text };
        if (block.paraId) entry.paraId = block.paraId;
        if (block.textbox) entry.textbox = true;
        if (block.joined.length > 0) entry.joined = [...block.joined];
        paragraphs.push(entry);
      } else if (block.kind === 'TABLE') {
        tables.push({ address: block.address, rows: block.rows.length, cols: block.rows[0]?.cells.length ?? 0 });
        for (const row of block.rows) for (const cell of row.cells) visit(cell.blocks);
      }
    }
  };
  visit(blocks);
  return { paragraphs, tables };
}

/**
 * Names, on the entry of each `w:tbl` Word reads as part of a joined table, that table: its first part's address (CR-038
 * D16 (b)), as `Body.tables` and `Table` read the run. Each entry stays its own `w:tbl`'s.
 */
function nameJoinedTables(outline: Outline, body: Body): Outline {
  if (outline.tables.length === 0) return outline;
  const defaultTableStyleId = defaultTableStyleIdOf(body.package_);
  for (const entry of outline.tables) {
    const found = body.elementAt(entry.address);
    if (!found || typeNameOf(found.element) !== 'org_docx4j_wml.Tbl') continue;
    const run = tableRunOf(found.element as Element<wml.Tbl>, found.container, defaultTableStyleId);
    if (run.length < 2) continue;
    const first = body.addressOf(run[0]!);
    if (first !== undefined) entry.joinedTable = first;
  }
  return outline;
}

setOutlineReader(async (body: Body, options: unknown, context: unknown, blocks?: readonly number[]): Promise<Outline> =>
  nameJoinedTables(await readOutline(body, options, context, blocks), body));

async function readOutline(body: Body, options: unknown, context: unknown, blocks?: readonly number[]): Promise<Outline> {
  // the outline lists what an address reaches: a chunk's paragraphs and SmartArt's lines are none of the body's (CR-012 section 36)
  const o = optionsOf(options as TextOptionsInit | TextOptions | undefined).copy();
  o.altchunks = false;
  o.smartart = false;
  const pkg = body.package_ as unknown;
  const kind = storyOf(body.prefix);
  if (!isPackage(pkg)) {
    // content with no package: read as it stands, as Texts.of(content) does
    const none = PackageTrees.none();
    const x = new Extractor(none, o, 'planless', new TextContext(none));
    if (blocks === undefined) return outlineOfBlocks(x.extractContent(body.container, kind, body.prefix, undefined).blocks);
    const starts = Extractor.fieldsAtBlocks(none, o, 'planless', new TextContext(none), body.container, kind, body.prefix, undefined);
    return outlineOfBlocks(x.extractBlocks(body.container, kind, body.prefix, undefined, blocks, starts).blocks);
  }
  const ctx = await contextFor(pkg, context as TextContext | undefined, o);
  const part = body.part as unknown as Part | undefined;
  if (blocks === undefined) return outlineOfBlocks(new Extractor(ctx.trees, o, 'view', ctx).extractContent(body.container, kind, body.prefix, part).blocks);
  // some blocks (section 17.13): the plan made in the context itself, so that the siblings share it, and the
  // reading under a sibling, so that it numbers no note and counts no list in the caller's context
  if (o.view !== 'markup') ctx.plan(o.view === 'accepted');
  const starts = ctx.blockStarts(body.container, JSON.stringify(o.toMap()),
    () => Extractor.fieldsAtBlocks(ctx.trees, o, 'view', ctx, body.container, kind, body.prefix, part));
  return outlineOfBlocks(new Extractor(ctx.trees, o, 'view', ctx.sibling()).extractBlocks(body.container, kind, body.prefix, part, blocks, starts).blocks);
}
