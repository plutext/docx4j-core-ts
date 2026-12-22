import { Part } from './Part.mjs';
import { PartName } from '../opc/PartName.mjs';
import { ContentTypes, isStoredUncompressed } from '../opc/ContentTypes.mjs';
import { Namespaces } from './Namespaces.mjs';
import { Docx4JException, PartContentMissingException } from '../opc/exceptions.mjs';

/** A part whose content is bytes (docx4j BinaryPart): images, fonts, embeddings, anything unknown. */
export class BinaryPart extends Part {
  private bytes: Uint8Array | undefined;
  private absentFromSource = false;

  constructor(partName: PartName | string, contentType: string = ContentTypes.OCTET_STREAM, relationshipType: string = '') {
    super(partName, contentType, relationshipType);
  }

  get isLoaded(): boolean {
    return this.bytes !== undefined;
  }

  /**
   * Whether a relationship names this part and the package's container lacks it (CR-037 D1 and D4; docx4j's
   * `isContentMissing()`): the load reads such a part as absent, with a `package.missing_part` warning, at every value of
   * `repair`. Its bytes are a `PartContentMissingException`, every reader here takes it as no part, and a save leaves it out,
   * its relationship and any `Override` written as the package had them. False again once `setBytes` gives it content.
   */
  get absent(): boolean {
    return this.absentFromSource && this.bytes === undefined;
  }

  /** For the load: this part is named by a relationship and the container lacks it (docx4j's `setAbsentFromSource`). */
  markAbsent(): void {
    this.absentFromSource = true;
  }

  override get compress(): boolean {
    return !isStoredUncompressed(this.contentType);
  }

  /** The bytes, loaded from the source container on first call; a `PartContentMissingException` for an absent part (CR-037). */
  async getBytes(): Promise<Uint8Array> {
    if (this.bytes === undefined) {
      if (this.absentFromSource) {
        const rel = this.sourceRelationship;
        const rels = this.owningRelationshipPart;
        throw new PartContentMissingException(this.partName.name, rel && rels ? { id: rel.id, relationshipsPart: rels.partName.name } : undefined);
      }
      const loaded = await this.loadSourceBytes();
      if (loaded === undefined) throw new Docx4JException(`Part ${this.partName} has no content and no source container`);
      this.bytes = loaded;
    }
    return this.bytes;
  }

  setBytes(bytes: Uint8Array): void {
    this.bytes = bytes;
  }
}

/** Whether a part is a binary part the package doesn't hold (CR-037): what every reader here takes as no part. */
export function isAbsent(part: Part | undefined): boolean {
  return part instanceof BinaryPart && part.absent;
}

/** An image of any kind (docx4j BinaryPartAbstractImage and its Image*Part subclasses); the kind is the content type. */
export class ImagePart extends BinaryPart {
  constructor(partName: PartName | string, contentType: string) {
    super(partName, contentType, Namespaces.IMAGE);
  }
}

/** An embedded Office package, e.g. an .xlsx behind a chart (docx4j EmbeddedPackagePart). Stored, not deflated. */
export class EmbeddedPackagePart extends BinaryPart {
  constructor(partName: PartName | string, contentType: string) {
    super(partName, contentType, Namespaces.EMBEDDED_PKG);
  }
  override get compress(): boolean {
    return false;
  }
}

/** An OLE object's binary (docx4j OleObjectBinaryPart). */
export class OleObjectBinaryPart extends BinaryPart {
  constructor(partName: PartName | string, contentType: string = ContentTypes.OFFICEDOCUMENT_OLE_OBJECT) {
    super(partName, contentType, Namespaces.OLE_OBJECT);
  }
}

/** An obfuscated embedded font (docx4j ObfuscatedFontPart). */
export class ObfuscatedFontPart extends BinaryPart {
  constructor(partName: PartName | string) {
    super(partName, ContentTypes.OFFICEDOCUMENT_FONT, Namespaces.FONT);
  }
}

/** A TrueType font part (docx4j TrueTypeFontPart). */
export class TrueTypeFontPart extends BinaryPart {
  constructor(partName: PartName | string) {
    super(partName, ContentTypes.TRUETYPE_FONT, Namespaces.FONT);
  }
}

/** An altChunk's content, HTML, RTF, plain text or another docx (docx4j AlternativeFormatInputPart). */
export class AlternativeFormatInputPart extends BinaryPart {
  constructor(partName: PartName | string, contentType: string) {
    super(partName, contentType, Namespaces.AF);
  }
  override get compress(): boolean {
    // docx4j: a WordprocessingML altChunk is a zip already
    return !(this.contentType.includes('wordprocessingml') || this.contentType.includes('ms-word'));
  }
}
