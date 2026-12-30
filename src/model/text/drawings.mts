// CR-012 phase 5c: DrawingML's text for the text model, docx4j's org.docx4j.model.text.Drawings: a paragraph's (`a:p`), and
// SmartArt's (WD REQ-511) in reading order.
import type * as dml from '@docx4j/generated-objects-ts/modules/org_docx4j_dml';
import type * as diagram from '@docx4j/generated-objects-ts/modules/org_docx4j_dml_diagram';

/** A DrawingML paragraph's text: its runs' and fields' `a:t`, an `a:br` a line break. */
export function drawingParagraphText(p: dml.CTTextParagraph): string {
  let s = '';
  for (const v of (p.egTextRun ?? []) as { TYPE_NAME?: string; t?: string }[]) {
    if (v.TYPE_NAME === 'org_docx4j_dml.CTRegularTextRun' || v.TYPE_NAME === 'org_docx4j_dml.CTTextField') s += v.t ?? '';
    else if (v.TYPE_NAME === 'org_docx4j_dml.CTTextLineBreak') s += '\n';
  }
  return s;
}

/** A text body's paragraphs, a line each; none when every one is empty. */
export function textBodyLines(body: dml.CTTextBody | undefined): string[] {
  const lines = (body?.p ?? []).map(drawingParagraphText);
  return lines.some((s) => s !== '') ? lines : [];
}

/**
 * SmartArt's text from its data part (REQ-511): from the `doc` point depth-first along the `parOf` connections, each
 * point's children by `@srcOrd`, the text of the points of type `node` and `asst`, each `a:p` a line. A point whose
 * paragraphs are all empty gives nothing. Storage order (of `dgm:ptLst` or `dgm:cxnLst`) is not reading order, and the
 * drawing part's cached shapes are not read. `starts` is given each point that has lines, with the index of its first.
 */
export function smartArtLines(model: diagram.CTDataModel | undefined, starts?: Map<object, number>): string[] {
  const lines: string[] = [];
  const points = new Map<string, diagram.CTPt>();
  let doc: diagram.CTPt | undefined;
  for (const pt of model?.ptLst?.pt ?? []) {
    if (pt.modelId === undefined || pt.modelId === null) continue;
    points.set(pt.modelId, pt);
    if (doc === undefined && pt.type === 'doc') doc = pt;
  }
  if (doc === undefined) return lines;
  const children = new Map<string, diagram.CTCxn[]>();
  for (const c of model?.cxnLst?.cxn ?? []) {
    if ((c.type ?? 'parOf') !== 'parOf' || c.srcId === undefined || c.srcId === null) continue;
    const list = children.get(c.srcId);
    if (list === undefined) children.set(c.srcId, [c]);
    else list.push(c);
  }
  for (const list of children.values()) list.sort((a, b) => Number(a.srcOrd ?? 0) - Number(b.srcOrd ?? 0));
  const seen = new Set<string>();
  // depth-first with a stack of its own: a connection list from a file may chain as deep as it likes
  const stack: diagram.CTPt[] = [doc];
  while (stack.length > 0) {
    const pt = stack.pop()!;
    if (seen.has(pt.modelId)) continue;                                // a cycle
    seen.add(pt.modelId);
    const type = pt.type ?? 'node';
    if (type === 'node' || type === 'asst') {
      const own = textBodyLines(pt.t);
      if (own.length > 0) starts?.set(pt, lines.length);
      for (const s of own) lines.push(s);
    }
    const list = children.get(pt.modelId) ?? [];
    for (let i = list.length - 1; i >= 0; i--) {
      const child = points.get(list[i]!.destId);
      if (child !== undefined) stack.push(child);
    }
  }
  return lines;
}
