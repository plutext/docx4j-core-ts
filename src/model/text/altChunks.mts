// CR-012 phase 5e: an altChunk read for its expansion at its place (WD REQ-513), docx4j's org.docx4j.model.text.AltChunks. A
// plain-text chunk is its lines; a WordprocessingML or Flat OPC chunk is a package read one level down. An HTML, XHTML or MHT
// chunk needs an HTML reader (an [HTML] parser and a reader of its tree), which this package doesn't have, and an RTF chunk
// an RTF reader: those, and anything else, are not expanded. The chunk's bytes are read, and a package in them loaded, before
// the walk begins (`PackageTrees.prepare`); nothing is fetched, and nothing in the document changes (REQ-204).
import { OpcPackage } from '../../packages/OpcPackage.mjs';
import type { AlternativeFormatInputPart } from '../../parts/BinaryPart.mjs';
import { decodeXmlText } from '../../xml/dom.mjs';
import { decodeWindows1252 } from './codePages.mjs';

const FLAT_OPC_NS = 'http://schemas.microsoft.com/office/2006/xmlPackage';

/** What a chunk was read as: its lines, a package to read one level down, or undefined where it is not expanded. */
export type ChunkContent = { readonly lines: readonly string[] } | { readonly pkg: OpcPackage } | undefined;

/** The chunk's content type as the package declares it, without parameters: `altchunk.not_expanded`'s. */
export function chunkContentType(part: AlternativeFormatInputPart): string {
  const ct = part.contentType ?? '';
  const semi = ct.indexOf(';');
  return (semi >= 0 ? ct.slice(0, semi) : ct).trim();
}

/** A chunk's content by its declared type, else its extension, else its bytes, in docx4j's order. */
export async function readChunk(part: AlternativeFormatInputPart): Promise<ChunkContent> {
  let bytes: Uint8Array;
  try {
    bytes = await part.getBytes();
  } catch {
    return undefined;                                                 // absent from the container (CR-037)
  }
  const ct = chunkContentType(part).toLowerCase();
  const name = part.partName.name;
  const dot = name.lastIndexOf('.');
  const ext = dot > name.lastIndexOf('/') ? name.slice(dot + 1).toLowerCase() : '';
  if (ct === 'text/plain' || (ct === '' && ext === 'txt')) return { lines: textLines(decodeText(bytes)) };
  if (ct === 'application/rtf' || ct === 'text/rtf' || ext === 'rtf') return undefined;
  if (ct === 'text/html' || ct === 'application/xhtml+xml' || ct === 'message/rfc822'
    || (ct === '' && (ext === 'htm' || ext === 'html' || ext === 'xhtml')) || ext === 'mht' || ext === 'mhtml') return undefined;
  const zip = bytes.length > 3 && bytes[0] === 0x50 && bytes[1] === 0x4b;
  if (!zip && !new TextDecoder().decode(bytes.subarray(0, 2048)).includes(FLAT_OPC_NS)) return undefined;
  try {
    return { pkg: await OpcPackage.load(zip ? bytes : decodeXmlText(bytes)) };
  } catch {
    return undefined;                                                 // a package that won't load, as docx4j leaves it
  }
}

/** A text file's lines; its last line break ends a line and begins none. */
function textLines(text: string): string[] {
  const lines = text.split(/\r\n|\r|\n/);
  if (lines[lines.length - 1] === '') lines.pop();
  return lines;
}

/** A text file's bytes: by its byte-order mark, else UTF-8 if they are, else windows-1252 (docx4j `Embedded.decode`). */
function decodeText(b: Uint8Array): string {
  if (b.length >= 3 && b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) return new TextDecoder('utf-8', { ignoreBOM: true }).decode(b.subarray(3));
  if (b.length >= 2 && b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le', { ignoreBOM: true }).decode(b.subarray(2));
  if (b.length >= 2 && b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be', { ignoreBOM: true }).decode(b.subarray(2));
  try {
    return new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(b);
  } catch {
    return decodeWindows1252(b);
  }
}
