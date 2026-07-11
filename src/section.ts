/** Section / Sections / Header / Footer — port of docx/section.py. */
import { XmlElement } from "./xml/dom.js";
import { CT_SectPr } from "./oxml/section.js";
import { nsmap } from "./oxml/ns.js";
import { RELATIONSHIP_TYPE as RT } from "./opc/constants.js";
import { BlockItemContainer } from "./blkcntnr.js";
import { Paragraph } from "./text/paragraph.js";
import { Table } from "./table.js";
import { HeaderPart, FooterPart } from "./parts/hdrftr.js";
import { WdHeaderFooterType, WdOrient, WdSectionStart } from "./enums/section.js";
import { Emu, Length, Twips } from "./util.js";
import type { XmlPart } from "./opc/package.js";

const W = nsmap.w;

/** A header or footer definition for one section + type (default/first/even). */
abstract class HeaderFooter {
  constructor(
    protected readonly sectPr: CT_SectPr,
    protected readonly docPart: XmlPart,
    protected readonly type: WdHeaderFooterType,
  ) {}

  protected abstract reference(): XmlElement | null;
  protected abstract addReference(rId: string): void;
  protected abstract removeReference(): string | null;
  protected abstract createPart(): XmlPart;
  protected abstract get reltype(): string;

  /** True when this section inherits its header/footer (no definition here). */
  get isLinkedToPrevious(): boolean {
    return this.reference() === null;
  }
  set isLinkedToPrevious(value: boolean) {
    if (value) {
      if (!this.isLinkedToPrevious) this.#drop();
    } else if (this.isLinkedToPrevious) {
      const part = this.#ensurePart();
      // a bare unlink must still yield a schema-valid, non-empty container
      const c = new BlockItemContainer(part.root, part);
      if (c.paragraphs.length === 0 && c.tables.length === 0) c.addParagraph();
    }
  }

  get paragraphs(): Paragraph[] {
    const part = this.#definitionPart();
    return part ? new BlockItemContainer(part.root, part).paragraphs : [];
  }
  get tables(): Table[] {
    const part = this.#definitionPart();
    return part ? new BlockItemContainer(part.root, part).tables : [];
  }
  addParagraph(text = "", styleId?: string): Paragraph {
    const part = this.#ensurePart();
    return new BlockItemContainer(part.root, part).addParagraph(text, styleId);
  }
  addTable(rows: number, cols: number, width?: Emu): Table {
    const part = this.#ensurePart();
    const c = new BlockItemContainer(part.root, part);
    return width === undefined ? c.addTable(rows, cols) : c.addTable(rows, cols, width);
  }

  #definitionPart(): XmlPart | null {
    const ref = this.reference();
    if (!ref) return null;
    const rId = ref.getAttrNS(nsmap.r, "id");
    if (!rId) return null;
    return this.docPart.relatedPart(rId) as XmlPart;
  }
  #ensurePart(): XmlPart {
    const existing = this.#definitionPart();
    if (existing) return existing;
    const part = this.createPart();
    const rId = this.docPart.relateTo(part, this.reltype);
    this.addReference(rId);
    return part;
  }
  #drop(): void {
    const rId = this.removeReference();
    if (rId) this.docPart.dropRel(rId);
  }

  protected get pkg() {
    return this.docPart.pkg;
  }
}

export class Header extends HeaderFooter {
  protected reference(): XmlElement | null {
    return this.sectPr.headerReference(this.type);
  }
  protected addReference(rId: string): void {
    this.sectPr.addHeaderReference(this.type, rId);
  }
  protected removeReference(): string | null {
    return this.sectPr.removeHeaderReference(this.type);
  }
  protected createPart(): XmlPart {
    return HeaderPart.createNew(this.pkg);
  }
  protected get reltype(): string {
    return RT.HEADER;
  }
}

export class Footer extends HeaderFooter {
  protected reference(): XmlElement | null {
    return this.sectPr.footerReference(this.type);
  }
  protected addReference(rId: string): void {
    this.sectPr.addFooterReference(this.type, rId);
  }
  protected removeReference(): string | null {
    return this.sectPr.removeFooterReference(this.type);
  }
  protected createPart(): XmlPart {
    return FooterPart.createNew(this.pkg);
  }
  protected get reltype(): string {
    return RT.FOOTER;
  }
}

export class Section {
  readonly sectPr: CT_SectPr;

  constructor(
    sectPrEl: XmlElement,
    private readonly docPart: XmlPart,
  ) {
    this.sectPr = new CT_SectPr(sectPrEl);
  }

  get element(): XmlElement {
    return this.sectPr.el;
  }

  // -- start type --------------------------------------------------------
  get startType(): WdSectionStart {
    return (this.sectPr.startType as WdSectionStart | undefined) ?? "nextPage";
  }
  set startType(value: WdSectionStart) {
    this.sectPr.startType = value === "nextPage" ? undefined : value;
  }

  // -- orientation & page size ------------------------------------------
  get orientation(): WdOrient {
    return (this.sectPr.pgSzAttr("w:orient") as WdOrient | null) ?? "portrait";
  }
  set orientation(value: WdOrient) {
    if (value === "portrait") this.sectPr.removePgSzAttr("w:orient");
    else this.sectPr.setPgSzAttr("w:orient", value);
  }

  #pgSz(name: string): Emu | undefined {
    const v = this.sectPr.pgSzAttr(name);
    return v == null ? undefined : Twips(parseInt(v, 10));
  }
  #setPgSz(name: string, value: Emu | undefined): void {
    if (value === undefined) this.sectPr.removePgSzAttr(name);
    else this.sectPr.setPgSzAttr(name, String(Length.twips(value)));
  }
  get pageWidth(): Emu | undefined {
    return this.#pgSz("w:w");
  }
  set pageWidth(value: Emu | undefined) {
    this.#setPgSz("w:w", value);
  }
  get pageHeight(): Emu | undefined {
    return this.#pgSz("w:h");
  }
  set pageHeight(value: Emu | undefined) {
    this.#setPgSz("w:h", value);
  }

  // -- margins -----------------------------------------------------------
  #pgMar(name: string): Emu | undefined {
    const v = this.sectPr.pgMarAttr(name);
    return v == null ? undefined : Twips(parseInt(v, 10));
  }
  #setPgMar(name: string, value: Emu | undefined): void {
    if (value === undefined) this.sectPr.child("pgMar")?.removeAttr(name);
    else this.sectPr.setPgMarAttr(name, String(Length.twips(value)));
  }
  get leftMargin(): Emu | undefined {
    return this.#pgMar("w:left");
  }
  set leftMargin(v: Emu | undefined) {
    this.#setPgMar("w:left", v);
  }
  get rightMargin(): Emu | undefined {
    return this.#pgMar("w:right");
  }
  set rightMargin(v: Emu | undefined) {
    this.#setPgMar("w:right", v);
  }
  get topMargin(): Emu | undefined {
    return this.#pgMar("w:top");
  }
  set topMargin(v: Emu | undefined) {
    this.#setPgMar("w:top", v);
  }
  get bottomMargin(): Emu | undefined {
    return this.#pgMar("w:bottom");
  }
  set bottomMargin(v: Emu | undefined) {
    this.#setPgMar("w:bottom", v);
  }
  get gutter(): Emu | undefined {
    return this.#pgMar("w:gutter");
  }
  set gutter(v: Emu | undefined) {
    this.#setPgMar("w:gutter", v);
  }
  get headerDistance(): Emu | undefined {
    return this.#pgMar("w:header");
  }
  set headerDistance(v: Emu | undefined) {
    this.#setPgMar("w:header", v);
  }
  get footerDistance(): Emu | undefined {
    return this.#pgMar("w:footer");
  }
  set footerDistance(v: Emu | undefined) {
    this.#setPgMar("w:footer", v);
  }

  // -- headers & footers -------------------------------------------------
  get differentFirstPageHeaderFooter(): boolean {
    return this.sectPr.titlePg;
  }
  set differentFirstPageHeaderFooter(value: boolean) {
    this.sectPr.titlePg = value;
  }

  get header(): Header {
    return new Header(this.sectPr, this.docPart, "default");
  }
  get footer(): Footer {
    return new Footer(this.sectPr, this.docPart, "default");
  }
  get firstPageHeader(): Header {
    return new Header(this.sectPr, this.docPart, "first");
  }
  get firstPageFooter(): Footer {
    return new Footer(this.sectPr, this.docPart, "first");
  }
  get evenPageHeader(): Header {
    return new Header(this.sectPr, this.docPart, "even");
  }
  get evenPageFooter(): Footer {
    return new Footer(this.sectPr, this.docPart, "even");
  }
}

export class Sections {
  constructor(
    private readonly bodyEl: XmlElement,
    private readonly docPart: XmlPart,
  ) {}

  #sectPrEls(): XmlElement[] {
    return this.bodyEl.findAllDeep(W, "sectPr");
  }

  get length(): number {
    return this.#sectPrEls().length;
  }

  get(index: number): Section {
    const els = this.#sectPrEls();
    const el = els.at(index);
    if (!el) throw new RangeError(`section index ${index} out of range (${els.length})`);
    return new Section(el, this.docPart);
  }

  [Symbol.iterator](): Iterator<Section> {
    const docPart = this.docPart;
    return this.#sectPrEls().map((el) => new Section(el, docPart))[Symbol.iterator]();
  }
}
