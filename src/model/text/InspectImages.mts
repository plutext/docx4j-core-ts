// CR-036: the text an image part draws (docx4j's InspectImages, CR-050 D21). Phase 2: an SVG's `<text>` elements, the
// part parsed as XML by this package's reader (CR-033), never fetching. A metafile's text records are phase 3's (D5).
import { iter, SVG } from './InspectXml.mjs';

/** True for a metafile's content type (WMF or EMF). */
export function isMetafile(contentType: string | undefined): boolean {
  if (contentType === undefined) return false;
  const t = contentType.toLowerCase();
  return t === 'image/x-emf' || t === 'image/x-wmf' || t === 'image/emf' || t === 'image/wmf';
}

/** True for an SVG image part's content type. */
export function isSvg(contentType: string | undefined): boolean {
  return contentType !== undefined && contentType.toLowerCase() === 'image/svg+xml';
}

/** The lines of an SVG's text, one per `<text>` element with characters, in document order. */
export function svgText(root: Element | undefined): string[] {
  const out: string[] = [];
  if (root === undefined) return out;
  for (const t of iter(root, SVG, 'text')) {
    const s = collapse(t.textContent ?? '');
    if (s !== '') out.push(s);
  }
  return out;
}

/** White space collapsed as SVG's default `xml:space` does: runs to one space, the ends dropped. */
export function collapse(s: string): string {
  let b = '';
  let space = false;
  for (let i = 0; i < s.length; i++) {
    const c = s[i]!;
    if (c === ' ' || c === '\t' || c === '\n' || c === '\r') {
      space = true;
    } else {
      if (space && b.length > 0) b += ' ';
      space = false;
      b += c;
    }
  }
  return b;
}
