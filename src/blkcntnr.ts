/**
 * BlockItemContainer — port of docx/blkcntnr.py. Shared base for every object
 * that holds block-level content: the document body, a table cell, a header,
 * and a footer. Provides paragraphs, tables, and add operations.
 *
 * Table imports are used only at RUNTIME (inside getters/methods), never at
 * class-evaluation time, so the blkcntnr ↔ table module cycle is safe.
 */
import { XmlElement } from "./xml/dom.js";
import { BlockContainerElm } from "./oxml/document.js";
import { newTblElement } from "./oxml/table.js";
import { Paragraph } from "./text/paragraph.js";
import { Table } from "./table.js";
import { Emu, Inches, Length } from "./util.js";
import type { XmlPart } from "./opc/package.js";

export class BlockItemContainer {
  protected readonly container: BlockContainerElm;

  constructor(
    readonly element: XmlElement,
    protected readonly part: XmlPart,
  ) {
    this.container = new BlockContainerElm(element);
  }

  /** Direct-child paragraphs, in document order. */
  get paragraphs(): Paragraph[] {
    return this.container.pLst.map((p) => new Paragraph(p.el, this.part));
  }

  /** Direct-child tables, in document order. */
  get tables(): Table[] {
    return this.container.tblLst.map((el) => new Table(el, this.part));
  }

  /** Append a paragraph (before a body-level w:sectPr when present). */
  addParagraph(text = "", styleId?: string): Paragraph {
    const p = this.container.addP();
    const para = new Paragraph(p.el, this.part);
    if (text) para.addRun(text);
    if (styleId !== undefined) para.styleId = styleId;
    return para;
  }

  /** Append a `rows` × `cols` table (before a body-level w:sectPr). */
  addTable(rows: number, cols: number, width: Emu = Inches(6)): Table {
    const colWidth = Math.trunc(Length.twips(width) / cols);
    const tbl = newTblElement(rows, cols, colWidth);
    this.container.appendBlock(tbl);
    return new Table(tbl, this.part);
  }
}
