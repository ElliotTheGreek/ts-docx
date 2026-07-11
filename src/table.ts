/** Table / Row / Column / Cell — port of docx/table.py. */
import { XmlElement } from "./xml/dom.js";
import {
  CT_Tbl,
  CT_Tc,
  CT_Tr,
  CT_TblGridCol,
} from "./oxml/table.js";
import { createElement } from "./oxml/base.js";
import { nsmap } from "./oxml/ns.js";
import { BlockItemContainer } from "./blkcntnr.js";
import { Paragraph } from "./text/paragraph.js";
import {
  WdCellVerticalAlignment,
  WdTableAlignment,
} from "./enums/table.js";
import { Emu, Length, Twips } from "./util.js";
import type { XmlPart } from "./opc/package.js";

const W = nsmap.w;

/** A table cell — a block-item container (paragraphs, nested tables). Composes
 * BlockItemContainer (rather than extending it) to keep the blkcntnr ↔ table
 * module cycle free of an eval-time dependency. */
export class Cell {
  readonly tc: CT_Tc;
  private readonly block: BlockItemContainer;

  constructor(
    readonly element: XmlElement,
    private readonly part: XmlPart,
  ) {
    this.tc = new CT_Tc(element);
    this.block = new BlockItemContainer(element, part);
  }

  get paragraphs(): Paragraph[] {
    return this.block.paragraphs;
  }
  get tables(): Table[] {
    return this.block.tables;
  }
  addParagraph(text = "", styleId?: string): Paragraph {
    return this.block.addParagraph(text, styleId);
  }
  addTable(rows: number, cols: number, width?: Emu): Table {
    return width === undefined
      ? this.block.addTable(rows, cols)
      : this.block.addTable(rows, cols, width);
  }

  /** Cell text: paragraph texts joined with "\n". */
  get text(): string {
    return this.paragraphs.map((p) => p.text).join("\n");
  }
  /** Replaces cell content with a single paragraph carrying `value`. */
  set text(value: string) {
    this.tc.clearContent();
    const p = this.addParagraph();
    p.addRun(value);
  }

  get verticalAlignment(): WdCellVerticalAlignment | undefined {
    const v = this.tc.tcPr?.find(W, "vAlign")?.getAttr("w:val");
    return (v as WdCellVerticalAlignment | null) ?? undefined;
  }
  set verticalAlignment(value: WdCellVerticalAlignment | undefined) {
    const tcPr = this.tc.getOrAddTcPr();
    let vAlign = tcPr.find(W, "vAlign");
    if (value === undefined) {
      if (vAlign) tcPr.removeChild(vAlign);
      return;
    }
    if (!vAlign) {
      vAlign = createElement("w:vAlign", tcPr);
      // vAlign is late in the tcPr sequence; append is fine (nothing follows it here)
      tcPr.appendChild(vAlign);
    }
    vAlign.setAttr("w:val", value);
  }

  /** Preferred cell width (w:tcW, dxa twips) as EMU, or undefined. */
  get width(): Emu | undefined {
    const tcW = this.tc.tcPr?.find(W, "tcW");
    if (!tcW || tcW.getAttr("w:type") !== "dxa") return undefined;
    const v = tcW.getAttr("w:w");
    return v == null ? undefined : Twips(parseInt(v, 10));
  }
  set width(value: Emu | undefined) {
    const tcPr = this.tc.getOrAddTcPr();
    let tcW = tcPr.find(W, "tcW");
    if (value === undefined) {
      if (tcW) tcPr.removeChild(tcW);
      return;
    }
    if (!tcW) {
      tcW = createElement("w:tcW", tcPr);
      tcPr.insertBefore(tcW, tcPr.children[0] ?? null);
    }
    tcW.setAttr("w:type", "dxa");
    tcW.setAttr("w:w", String(Length.twips(value)));
  }

  // -- cell margins (w:tcPr/w:tcMar, twips) ------------------------------
  #margin(name: string): Emu | undefined {
    const v = this.tc.tcPr?.find(W, "tcMar")?.find(W, name)?.getAttr("w:w");
    return v == null ? undefined : Twips(parseInt(v, 10));
  }
  #setMargin(name: string, value: Emu | undefined): void {
    const tcPr = this.tc.getOrAddTcPr();
    let tcMar = tcPr.find(W, "tcMar");
    if (value === undefined) {
      const side = tcMar?.find(W, name);
      if (tcMar && side) tcMar.removeChild(side);
      return;
    }
    if (!tcMar) {
      tcMar = createElement("w:tcMar", tcPr);
      tcPr.appendChild(tcMar);
    }
    let side = tcMar.find(W, name);
    if (!side) {
      side = createElement(`w:${name}`, tcMar);
      tcMar.appendChild(side);
    }
    side.setAttr("w:w", String(Length.twips(value)));
    side.setAttr("w:type", "dxa");
  }
  get marginLeft(): Emu | undefined {
    return this.#margin("left");
  }
  set marginLeft(v: Emu | undefined) {
    this.#setMargin("left", v);
  }
  get marginRight(): Emu | undefined {
    return this.#margin("right");
  }
  set marginRight(v: Emu | undefined) {
    this.#setMargin("right", v);
  }
  get marginTop(): Emu | undefined {
    return this.#margin("top");
  }
  set marginTop(v: Emu | undefined) {
    this.#setMargin("top", v);
  }
  get marginBottom(): Emu | undefined {
    return this.#margin("bottom");
  }
  set marginBottom(v: Emu | undefined) {
    this.#setMargin("bottom", v);
  }

  /** Horizontal grid span of this cell. */
  get gridSpan(): number {
    return this.tc.gridSpan;
  }
  /** True when this cell originates a horizontal or vertical merge. */
  get isMergeOrigin(): boolean {
    return this.tc.gridSpan > 1 || this.tc.vMerge === "restart";
  }
  /** True when this cell is a spanned (continuation) grid position. */
  get isSpanned(): boolean {
    return this.tc.vMerge === "continue";
  }

  /** Merge this cell with `other`, spanning the enclosing rectangle. */
  merge(other: Cell): Cell {
    const merged = this.tc.merge(other.tc);
    return new Cell(merged.el, this.part);
  }
}

export class Row {
  readonly tr: CT_Tr;

  constructor(
    trEl: XmlElement,
    private readonly table: Table,
    private readonly part: XmlPart,
  ) {
    this.tr = new CT_Tr(trEl);
  }

  /** Cells at each grid column (horizontal spans repeat, vMerge → origin). */
  get cells(): Cell[] {
    const idx = this.table._trElements.indexOf(this.tr.el);
    return this.table._gridRow(idx).map((tc) => new Cell(tc.el, this.part));
  }

  /** Row height (w:trPr/w:trHeight, twips) as EMU, or undefined. */
  get height(): Emu | undefined {
    const v = this.tr.trPr?.find(W, "trHeight")?.getAttr("w:val");
    return v == null ? undefined : Twips(parseInt(v, 10));
  }
}

export class Column {
  constructor(
    private readonly gridCol: CT_TblGridCol,
    private readonly table: Table,
    private readonly index: number,
    private readonly part: XmlPart,
  ) {}

  /** Column width (w:gridCol/@w:w, twips) as EMU, or undefined. */
  get width(): Emu | undefined {
    return this.gridCol.w === undefined ? undefined : Twips(this.gridCol.w);
  }
  set width(value: Emu | undefined) {
    this.gridCol.w = value === undefined ? undefined : Length.twips(value);
  }

  get cells(): Cell[] {
    return this.table
      ._grid()
      .map((row) => new Cell(row[this.index]!.el, this.part));
  }
}

export class Table {
  readonly tbl: CT_Tbl;

  constructor(
    tblEl: XmlElement,
    private readonly part: XmlPart,
  ) {
    this.tbl = new CT_Tbl(tblEl);
  }

  get element(): XmlElement {
    return this.tbl.el;
  }

  get rows(): Row[] {
    return this.tbl.trLst.map((tr) => new Row(tr.el, this, this.part));
  }

  get columns(): Column[] {
    return this.tbl.tblGrid.gridColLst.map(
      (gc, i) => new Column(gc, this, i, this.part),
    );
  }

  get rowCount(): number {
    return this.tbl.rowCount;
  }
  get colCount(): number {
    return this.tbl.colCount;
  }

  /** The cell at grid position (rowIdx, colIdx), resolving merges. */
  cell(rowIdx: number, colIdx: number): Cell {
    const grid = this._grid();
    const row = grid[rowIdx];
    if (!row || !row[colIdx]) {
      throw new RangeError(`cell (${rowIdx}, ${colIdx}) out of range`);
    }
    return new Cell(row[colIdx]!.el, this.part);
  }

  /** Append a row with one cell per grid column; returns it. */
  addRow(): Row {
    const tr = this.tbl.addTr();
    const widths = this.tbl.tblGrid.gridColLst.map((gc) => gc.w);
    for (let c = 0; c < this.colCount; c++) {
      const tc = tr.addTc();
      const w = widths[c];
      if (w !== undefined) {
        const tcW = tc.getOrAddTcPr().find(W, "tcW") ?? addTcW(tc);
        tcW.setAttr("w:type", "dxa");
        tcW.setAttr("w:w", String(w));
      }
    }
    return new Row(tr.el, this, this.part);
  }

  /** Append a column (a gridCol + a cell in every row); returns it. */
  addColumn(width: Emu): Column {
    const gc = this.tbl.tblGrid.addGridCol();
    gc.w = Length.twips(width);
    for (const tr of this.tbl.trLst) {
      const tc = tr.addTc();
      const tcW = addTcW(tc);
      tcW.setAttr("w:type", "dxa");
      tcW.setAttr("w:w", String(Length.twips(width)));
    }
    return new Column(gc, this, this.colCount - 1, this.part);
  }

  // -- table properties --------------------------------------------------
  get style(): string | undefined {
    return this.tbl.tblPr?.find(W, "tblStyle")?.getAttr("w:val") ?? undefined;
  }
  set style(value: string | undefined) {
    const tblPr = this.tbl.getOrAddTblPr();
    let tblStyle = tblPr.find(W, "tblStyle");
    if (value === undefined) {
      if (tblStyle) tblPr.removeChild(tblStyle);
      return;
    }
    if (!tblStyle) {
      tblStyle = createElement("w:tblStyle", tblPr);
      tblPr.insertBefore(tblStyle, tblPr.children[0] ?? null); // tblStyle is first in tblPr
    }
    tblStyle.setAttr("w:val", value);
  }

  /** Autofit layout: true → auto column sizing, false → fixed (w:tblLayout). */
  get autofit(): boolean {
    const type = this.tbl.tblPr?.find(W, "tblLayout")?.getAttr("w:type");
    return type !== "fixed";
  }
  set autofit(value: boolean) {
    const tblPr = this.tbl.getOrAddTblPr();
    let layout = tblPr.find(W, "tblLayout");
    if (!layout) {
      layout = createElement("w:tblLayout", tblPr);
      tblPr.appendChild(layout);
    }
    layout.setAttr("w:type", value ? "autofit" : "fixed");
  }

  get alignment(): WdTableAlignment | undefined {
    const v = this.tbl.tblPr?.find(W, "jc")?.getAttr("w:val");
    return (v as WdTableAlignment | null) ?? undefined;
  }
  set alignment(value: WdTableAlignment | undefined) {
    const tblPr = this.tbl.getOrAddTblPr();
    let jc = tblPr.find(W, "jc");
    if (value === undefined) {
      if (jc) tblPr.removeChild(jc);
      return;
    }
    if (!jc) {
      jc = createElement("w:jc", tblPr);
      tblPr.appendChild(jc);
    }
    jc.setAttr("w:val", value);
  }

  // -- grid model (internal) --------------------------------------------
  get _trElements(): XmlElement[] {
    return this.tbl.trLst.map((tr) => tr.el);
  }

  /** Grid of origin CT_Tc for every (row, col) position, resolving spans. */
  _grid(): CT_Tc[][] {
    const rows = this.tbl.trLst;
    const cols = this.colCount;
    const matrix: CT_Tc[][] = [];
    for (let i = 0; i < rows.length; i++) {
      const rowCells: CT_Tc[] = new Array(cols);
      let gc = 0;
      for (const tc of rows[i]!.tcLst) {
        const span = tc.gridSpan;
        for (let k = 0; k < span && gc + k < cols; k++) {
          const col = gc + k;
          if (tc.vMerge === "continue" && i > 0) {
            rowCells[col] = matrix[i - 1]![col]!;
          } else {
            rowCells[col] = tc;
          }
        }
        gc += span;
      }
      matrix.push(rowCells);
    }
    return matrix;
  }

  _gridRow(rowIdx: number): CT_Tc[] {
    return this._grid()[rowIdx] ?? [];
  }
}

function addTcW(tc: CT_Tc): XmlElement {
  const tcPr = tc.getOrAddTcPr();
  const tcW = createElement("w:tcW", tcPr);
  tcPr.insertBefore(tcW, tcPr.children[0] ?? null);
  return tcW;
}
