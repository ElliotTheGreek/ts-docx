/**
 * WordprocessingML document-level element wrappers — port of
 * docx/oxml/document.py + the block-container half of docx/oxml/table.py.
 *
 * A `w:body` holds `w:p` and `w:tbl` in document order, terminated by an
 * optional body-level `w:sectPr` (which is NOT a block). New paragraphs/tables
 * insert before that `w:sectPr` (python-docx `successors=('w:sectPr',)`); in
 * containers without one (table cell, header, footer) they append.
 */
import { XmlElement } from "../xml/dom.js";
import { OxmlWrapper, createElement } from "./base.js";
import { NsTag, nsmap } from "./ns.js";
import { CT_P } from "./text.js";

const W = nsmap.w;

/** Successors that keep new p/tbl before a trailing body-level w:sectPr. */
const BLOCK_SUCCESSORS: readonly NsTag[] = ["w:sectPr"];

/** Shared base for any element that holds block-level content (w:body, w:tc,
 * w:hdr, w:ftr). */
export class BlockContainerElm extends OxmlWrapper {
  /** Direct w:p children. */
  get pLst(): CT_P[] {
    return this.zeroOrMore("w:p").map((e) => new CT_P(e));
  }

  /** Direct w:tbl child elements (wrapped by the Table layer in M3). */
  get tblLst(): XmlElement[] {
    return this.zeroOrMore("w:tbl");
  }

  /** Direct w:p and w:tbl children, in document order. */
  get innerContentElements(): XmlElement[] {
    return this.el.childElements.filter(
      (c) => c.nsUri === W && (c.localName === "p" || c.localName === "tbl"),
    );
  }

  addP(): CT_P {
    return new CT_P(this.addChild("w:p", BLOCK_SUCCESSORS));
  }

  addTbl(): XmlElement {
    return this.addChild("w:tbl", BLOCK_SUCCESSORS);
  }

  /** Insert a prebuilt block element (w:tbl/w:p) before a body w:sectPr, else
   * append. */
  appendBlock(block: XmlElement): void {
    const sectPr = this.el.find(W, "sectPr");
    if (sectPr) this.el.insertBefore(block, sectPr);
    else this.el.appendChild(block);
  }

  /** Insert a new w:p immediately before `ref` (for insertParagraphBefore). */
  insertPBefore(ref: XmlElement): CT_P {
    const p = createElement("w:p", this.el);
    this.el.insertBefore(p, ref);
    return new CT_P(p);
  }
}

/** `w:body`. */
export class CT_Body extends BlockContainerElm {
  /** Body-level w:sectPr (the final section), or null. */
  get sectPr(): XmlElement | null {
    return this.zeroOrOne("w:sectPr");
  }

  /** The body-level w:sectPr, creating one at the end if absent. */
  getOrAddSectPr(): XmlElement {
    return this.sectPr ?? this.el.appendChild(createElement("w:sectPr", this.el));
  }

  /** Add a section break: clone the final sectPr into a new trailing paragraph
   * (ending the current section) and return the body sectPr (the new section). */
  addSectionBreak(): XmlElement {
    const bodySectPr = this.getOrAddSectPr();
    const clone = bodySectPr.cloneNode();
    const p = createElement("w:p", this.el);
    this.el.insertBefore(p, bodySectPr);
    const pPr = createElement("w:pPr", p);
    p.appendChild(pPr);
    pPr.appendChild(clone);
    return bodySectPr;
  }
}

/** `w:document` (root of word/document.xml). */
export class CT_Document extends OxmlWrapper {
  get body(): CT_Body {
    return new CT_Body(this.oneAndOnlyOne("w:body"));
  }
}
