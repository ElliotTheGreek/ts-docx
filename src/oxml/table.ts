/**
 * WordprocessingML table element wrappers — port of docx/oxml/table.py.
 *
 * Includes the grid-coordinate model (grid_span / vMerge) and the cell-merge
 * algorithm (CT_Tc.merge → _grow_to → _span_to_width → _swallow_next_tc),
 * which lets `Cell.merge(other)` span an arbitrary rectangle exactly as
 * python-docx does.
 */
import { XmlElement } from "../xml/dom.js";
import { InvalidXmlError } from "../exc.js";
import { OxmlWrapper, createElement, xmlFragment } from "./base.js";
import { NsTag, nsdecls, nsmap } from "./ns.js";

const W = nsmap.w;

/** CT_TcPr child order. */
const TCPR_TAG_SEQ: readonly NsTag[] = [
  "w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge", "w:tcBorders", "w:shd",
  "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark",
  "w:cellIns", "w:cellDel", "w:cellMerge", "w:tcPrChange",
] as const;

function successorsAfter(seq: readonly NsTag[], tag: NsTag): NsTag[] {
  const i = seq.indexOf(tag);
  return i === -1 ? [] : seq.slice(i + 1);
}

/** `w:gridCol`. */
export class CT_TblGridCol extends OxmlWrapper {
  get w(): number | undefined {
    const v = this.el.getAttr("w:w");
    return v == null ? undefined : parseInt(v, 10);
  }
  set w(value: number | undefined) {
    if (value === undefined) this.el.removeAttr("w:w");
    else this.el.setAttr("w:w", String(Math.trunc(value)));
  }
}

/** `w:tblGrid`. */
export class CT_TblGrid extends OxmlWrapper {
  get gridColLst(): CT_TblGridCol[] {
    return this.zeroOrMore("w:gridCol").map((e) => new CT_TblGridCol(e));
  }
  addGridCol(): CT_TblGridCol {
    return new CT_TblGridCol(this.addChild("w:gridCol"));
  }
}

/** `w:tc` — a table cell. */
export class CT_Tc extends OxmlWrapper {
  get tcPr(): XmlElement | null {
    return this.zeroOrOne("w:tcPr");
  }
  getOrAddTcPr(): XmlElement {
    // w:tcPr is the first child of w:tc
    let tcPr = this.tcPr;
    if (tcPr === null) {
      tcPr = createElement("w:tcPr", this.el);
      this.el.insertBefore(tcPr, this.el.children[0] ?? null);
    }
    return tcPr;
  }

  #tcPrChild(localName: string): XmlElement | null {
    return this.tcPr?.find(W, localName) ?? null;
  }
  #getOrAddTcPrChild(tag: NsTag): XmlElement {
    const tcPr = this.getOrAddTcPr();
    const found = tcPr.find(W, tag.slice(2));
    if (found) return found;
    const child = createElement(tag, tcPr);
    insertInSeq(tcPr, child, tag, TCPR_TAG_SEQ);
    return child;
  }

  get gridSpan(): number {
    const v = this.#tcPrChild("gridSpan")?.getAttr("w:val");
    return v == null ? 1 : parseInt(v, 10);
  }
  set gridSpan(value: number) {
    if (value <= 1) {
      const gs = this.#tcPrChild("gridSpan");
      if (gs) this.tcPr!.removeChild(gs);
      return;
    }
    this.#getOrAddTcPrChild("w:gridSpan").setAttr("w:val", String(value));
  }

  /** "restart" | "continue" | undefined (element present with no val = continue). */
  get vMerge(): "restart" | "continue" | undefined {
    const el = this.#tcPrChild("vMerge");
    if (el === null) return undefined;
    const val = el.getAttr("w:val");
    return val === "restart" ? "restart" : "continue";
  }
  set vMerge(value: "restart" | "continue" | undefined) {
    if (value === undefined) {
      const el = this.#tcPrChild("vMerge");
      if (el) this.tcPr!.removeChild(el);
      return;
    }
    const el = this.#getOrAddTcPrChild("w:vMerge");
    if (value === "restart") el.setAttr("w:val", "restart");
    else el.removeAttr("w:val");
  }

  // -- grid coordinates --------------------------------------------------
  get tr(): XmlElement {
    const tr = this.el.parent;
    if (tr === null) throw new InvalidXmlError("w:tc has no parent w:tr");
    return tr;
  }
  get tbl(): CT_Tbl {
    const tbl = this.tr.parent;
    if (tbl === null) throw new InvalidXmlError("w:tr has no parent w:tbl");
    return new CT_Tbl(tbl);
  }
  get trIdx(): number {
    return this.tbl.trLst.findIndex((tr) => tr.el === this.tr);
  }
  /** Grid column of this cell's left edge (sum of preceding gridSpans). */
  get left(): number {
    let acc = 0;
    for (const tc of new CT_Tr(this.tr).tcLst) {
      if (tc.el === this.el) break;
      acc += tc.gridSpan;
    }
    return acc;
  }
  get right(): number {
    return this.left + this.gridSpan;
  }
  get top(): number {
    const vm = this.vMerge;
    if (vm === undefined || vm === "restart") return this.trIdx;
    return this.#tcAbove()!.top;
  }
  get bottom(): number {
    if (this.vMerge !== undefined) {
      const below = this.#tcBelow();
      if (below && below.vMerge === "continue") return below.bottom;
    }
    return this.trIdx + 1;
  }
  #tcAbove(): CT_Tc | null {
    return this.#tcInRow(this.trIdx - 1);
  }
  #tcBelow(): CT_Tc | null {
    return this.#tcInRow(this.trIdx + 1);
  }
  #tcInRow(rowIdx: number): CT_Tc | null {
    const rows = this.tbl.trLst;
    if (rowIdx < 0 || rowIdx >= rows.length) return null;
    return rows[rowIdx]!.tcAtGridOffset(this.left);
  }
  #nextTc(): CT_Tc | null {
    const sibs = new CT_Tr(this.tr).tcLst;
    const i = sibs.findIndex((tc) => tc.el === this.el);
    return i === -1 || i + 1 >= sibs.length ? null : sibs[i + 1]!;
  }

  // -- content -----------------------------------------------------------
  /** Block children (w:p / w:tbl). */
  get blockChildren(): XmlElement[] {
    return this.el.childElements.filter(
      (c) => c.nsUri === W && (c.localName === "p" || c.localName === "tbl"),
    );
  }
  get isEmpty(): boolean {
    const blocks = this.blockChildren;
    if (blocks.length !== 1) return false;
    const only = blocks[0]!;
    return only.localName === "p" && only.findAll(W, "r").length === 0;
  }
  addP(): XmlElement {
    return this.el.appendChild(createElement("w:p", this.el));
  }
  /** Remove block content (w:p/w:tbl); w:tcPr survives. */
  clearContent(): void {
    for (const b of this.blockChildren) this.el.removeChild(b);
  }
  #removeTrailingEmptyP(): void {
    const blocks = this.blockChildren;
    const last = blocks[blocks.length - 1];
    if (last && last.localName === "p" && last.findAll(W, "r").length === 0) {
      this.el.removeChild(last);
    }
  }
  #moveContentTo(other: CT_Tc): void {
    if (other.el === this.el) return;
    if (this.isEmpty) return;
    other.#removeTrailingEmptyP();
    for (const b of this.blockChildren) other.el.appendChild(b); // detaches from this
    this.addP(); // leave the emptied cell schema-valid
  }

  // -- merge -------------------------------------------------------------
  merge(other: CT_Tc): CT_Tc {
    const { top, left, height, width } = this.#spanDimensions(other);
    const topTc = this.tbl.trLst[top]!.tcAtGridOffset(left)!;
    topTc.#growTo(width, height, topTc, height > 1);
    return topTc;
  }

  #spanDimensions(other: CT_Tc): { top: number; left: number; height: number; width: number } {
    const top = Math.min(this.top, other.top);
    const left = Math.min(this.left, other.left);
    const bottom = Math.max(this.bottom, other.bottom);
    const right = Math.max(this.right, other.right);
    return { top, left, height: bottom - top, width: right - left };
  }

  /** `verticalMerge` is fixed by the overall span (not the recursion depth):
   * the top row gets vMerge=restart, every lower row gets vMerge=continue. */
  #growTo(width: number, height: number, topTc: CT_Tc, verticalMerge: boolean): void {
    const vMerge = !verticalMerge ? undefined : topTc.el === this.el ? "restart" : "continue";
    this.#spanToWidth(width, topTc, vMerge);
    if (height > 1) {
      const below = this.#tcBelow();
      if (below) below.#growTo(width, height - 1, topTc, verticalMerge);
    }
  }

  #spanToWidth(gridWidth: number, topTc: CT_Tc, vMerge: "restart" | "continue" | undefined): void {
    this.#moveContentTo(topTc);
    while (this.gridSpan < gridWidth) this.#swallowNextTc(topTc);
    this.vMerge = vMerge;
  }

  #swallowNextTc(topTc: CT_Tc): void {
    const next = this.#nextTc();
    if (next === null) throw new InvalidXmlError("cannot merge: ran out of cells in row");
    next.#moveContentTo(topTc);
    this.gridSpan = this.gridSpan + next.gridSpan;
    this.tr.removeChild(next.el);
  }
}

/** `w:tr` — a table row. */
export class CT_Tr extends OxmlWrapper {
  get tcLst(): CT_Tc[] {
    return this.zeroOrMore("w:tc").map((e) => new CT_Tc(e));
  }
  /** Total grid columns this row spans. */
  get gridWidth(): number {
    return this.tcLst.reduce((n, tc) => n + tc.gridSpan, 0);
  }
  /** The tc covering grid offset `offset` (start-aligned or spanned). */
  tcAtGridOffset(offset: number): CT_Tc {
    let acc = 0;
    for (const tc of this.tcLst) {
      const span = tc.gridSpan;
      if (offset < acc + span) return tc;
      acc += span;
    }
    throw new InvalidXmlError(`grid offset ${offset} out of range for row`);
  }
  addTc(): CT_Tc {
    const tc = new CT_Tc(this.addChild("w:tc"));
    tc.el.appendChild(createElement("w:tcPr", tc.el));
    tc.addP();
    return tc;
  }
  get trPr(): XmlElement | null {
    return this.zeroOrOne("w:trPr");
  }
}

/** `w:tbl`. */
export class CT_Tbl extends OxmlWrapper {
  get tblPr(): XmlElement | null {
    return this.zeroOrOne("w:tblPr");
  }
  getOrAddTblPr(): XmlElement {
    let tblPr = this.tblPr;
    if (tblPr === null) {
      tblPr = createElement("w:tblPr", this.el);
      this.el.insertBefore(tblPr, this.el.children[0] ?? null);
    }
    return tblPr;
  }
  get tblGrid(): CT_TblGrid {
    return new CT_TblGrid(this.oneAndOnlyOne("w:tblGrid"));
  }
  get trLst(): CT_Tr[] {
    return this.zeroOrMore("w:tr").map((e) => new CT_Tr(e));
  }
  get rowCount(): number {
    return this.zeroOrMore("w:tr").length;
  }
  get colCount(): number {
    return this.tblGrid.gridColLst.length;
  }
  addTr(): CT_Tr {
    return new CT_Tr(this.addChild("w:tr"));
  }
}

/** Build a new w:tbl skeleton (rows × cols empty cells). */
export function newTblElement(rows: number, cols: number, colWidthTwips: number): XmlElement {
  const gridCols = Array.from({ length: cols }, () => `<w:gridCol w:w="${colWidthTwips}"/>`).join("");
  const rowXml = (): string => {
    const cells = Array.from(
      { length: cols },
      () =>
        `<w:tc><w:tcPr><w:tcW w:w="${colWidthTwips}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`,
    ).join("");
    return `<w:tr>${cells}</w:tr>`;
  };
  const trs = Array.from({ length: rows }, rowXml).join("");
  const xml =
    `<w:tbl ${nsdecls("w")}>` +
    `<w:tblPr><w:tblW w:type="auto" w:w="0"/>` +
    `<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>` +
    `</w:tblPr>` +
    `<w:tblGrid>${gridCols}</w:tblGrid>${trs}</w:tbl>`;
  return xmlFragment(xml);
}

/** Insert `child` before the first existing element that follows `tag` in `seq`. */
function insertInSeq(
  parent: XmlElement,
  child: XmlElement,
  tag: NsTag,
  seq: readonly NsTag[],
): void {
  const succ = successorsAfter(seq, tag);
  for (const s of succ) {
    const ref = parent.find(W, s.slice(2));
    if (ref) {
      parent.insertBefore(child, ref);
      return;
    }
  }
  parent.appendChild(child);
}
