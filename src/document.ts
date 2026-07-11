/**
 * Document — merged port of docx/document.py + the module-level Document()
 * factory. `Document.open()` replaces the factory; there is no default-template
 * mode (a source is always required). `save`/`toBuffer` are async (they touch
 * the zip container); the object model is synchronous.
 */
import { DocxError } from "./exc.js";
import { XmlElement } from "./xml/dom.js";
import { OpcPackage } from "./opc/package.js";
import { CT_Document } from "./oxml/document.js";
import { BlockItemContainer } from "./blkcntnr.js";
import { Paragraph } from "./text/paragraph.js";
import { Section, Sections } from "./section.js";
import { WD_SECTION, WdSectionStart } from "./enums/section.js";
import { documentStyles } from "./styles/styles.js";
import { RELATIONSHIP_TYPE as RT } from "./opc/constants.js";
import { InlineShape, InlineShapes } from "./shape.js";
import { replaceInParagraphs } from "./replace.js";
import { nsmap } from "./oxml/ns.js";
import type { CoreProperties, CorePropertiesPart } from "./parts/coreprops.js";
import type { Styles } from "./styles/styles.js";
import type { Table } from "./table.js";
import type { Emu } from "./util.js";
import type { DocumentPart } from "./parts/document.js";

/** Heading style ids by level: 0 → "Title", 1..9 → "Heading{n}". */
function headingStyleId(level: number): string {
  if (!Number.isInteger(level) || level < 0 || level > 9) {
    throw new DocxError("heading level must be an integer 0..9");
  }
  return level === 0 ? "Title" : `Heading${level}`;
}

export class Document {
  #body: BlockItemContainer | undefined;

  constructor(
    readonly element: XmlElement,
    readonly part: DocumentPart,
  ) {}

  /** Open an existing .docx from a path or buffer. */
  static async open(source: string | Uint8Array | ArrayBuffer): Promise<Document> {
    const pkg = await OpcPackage.open(source);
    const main = pkg.mainDocumentPart;
    // Registered via src/index.ts; guard against a non-Word main part.
    const doc = (main as { document?: Document }).document;
    if (!(doc instanceof Document)) {
      throw new DocxError(
        `main document part is not a Word document (content type: ${main.contentType})`,
      );
    }
    return doc;
  }

  private get bodyElm() {
    return new CT_Document(this.element).body;
  }

  private get bodyContainer(): BlockItemContainer {
    if (this.#body === undefined) {
      this.#body = new BlockItemContainer(this.bodyElm.el, this.part);
    }
    return this.#body;
  }

  /** All sections in document order (final body sectPr last). */
  get sections(): Sections {
    return new Sections(this.bodyElm.el, this.part);
  }

  /** Append a section break; returns the new (final) section. */
  addSection(startType: WdSectionStart = WD_SECTION.NEW_PAGE): Section {
    const sectPr = this.bodyElm.addSectionBreak();
    const section = new Section(sectPr, this.part);
    section.startType = startType;
    return section;
  }

  /** Body paragraphs, in document order. */
  get paragraphs(): Paragraph[] {
    return this.bodyContainer.paragraphs;
  }

  /** Body tables, in document order. */
  get tables(): Table[] {
    return this.bodyContainer.tables;
  }

  /** The document's style collection (word/styles.xml). */
  get styles(): Styles {
    const styles = documentStyles(this.part);
    if (styles === null) throw new DocxError("document has no styles part");
    return styles;
  }

  /** Append a paragraph to the body (before the final w:sectPr). */
  addParagraph(text = "", styleId?: string): Paragraph {
    return this.bodyContainer.addParagraph(text, styleId);
  }

  /** Append a heading. Level 0 → Title style; 1..9 → HeadingN. */
  addHeading(text = "", level = 1): Paragraph {
    return this.addParagraph(text, headingStyleId(level));
  }

  /** Append an empty paragraph carrying a page break. */
  addPageBreak(): Paragraph {
    const p = this.addParagraph();
    p.addRun().addBreak("page");
    return p;
  }

  /** Append a `rows` × `cols` table to the body. */
  addTable(rows: number, cols: number, width?: Emu): Table {
    return width === undefined
      ? this.bodyContainer.addTable(rows, cols)
      : this.bodyContainer.addTable(rows, cols, width);
  }

  /** Inline shapes (pictures) in the document body. */
  get inlineShapes(): InlineShapes {
    return new InlineShapes(this.bodyElm.el, this.part);
  }

  /** Append an inline picture in its own paragraph. */
  addPicture(source: string | Uint8Array, width?: Emu, height?: Emu): InlineShape {
    return this.addParagraph().addRun().addPicture(source, width, height);
  }

  /** Read/write core document properties (docProps/core.xml). */
  get coreProperties(): CoreProperties {
    const part = this.part.pkg.partRelatedBy(RT.CORE_PROPERTIES) as CorePropertiesPart;
    return part.coreProperties;
  }

  /**
   * Run-aware find & replace across the body (including table cells). Matches
   * text split across `w:r` runs; the replacement inherits the first matched
   * run's formatting. `all` (default true) replaces every occurrence.
   * Returns the number of replacements made.
   */
  replaceText(search: string, replace: string, opts: { all?: boolean } = {}): number {
    const all = opts.all ?? true;
    const paras = this.bodyElm.el
      .findAllDeep(nsmap.w, "p")
      .map((el) => new Paragraph(el, this.part));
    return replaceInParagraphs(paras, search, replace, all);
  }

  async save(path: string): Promise<void> {
    await this.part.pkg.save(path);
  }

  async toBuffer(): Promise<Uint8Array> {
    return this.part.pkg.toBuffer();
  }
}
