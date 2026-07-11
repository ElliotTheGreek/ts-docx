/** Paragraph — port of docx/text/paragraph.py (M1 surface; paragraph-format in M2). */
import { XmlElement } from "../xml/dom.js";
import { CT_P } from "../oxml/text.js";
import { CT_PPr, CT_RPr } from "../oxml/props.js";
import { BlockContainerElm } from "../oxml/document.js";
import { createElement } from "../oxml/base.js";
import { nsmap } from "../oxml/ns.js";
import { Run } from "./run.js";
import { Font, RPrHost } from "./font.js";
import { ParagraphFormat, PPrHost } from "./parfmt.js";
import { WdAlignParagraph } from "../enums/text.js";
import { documentStyles } from "../styles/styles.js";
import type { Style } from "../styles/style.js";
import type { XmlPart } from "../opc/package.js";

const W = nsmap.w;

export class Paragraph {
  private readonly p: CT_P;

  constructor(
    pEl: XmlElement,
    protected readonly part: XmlPart,
  ) {
    this.p = new CT_P(pEl);
  }

  get element(): XmlElement {
    return this.p.el;
  }

  get runs(): Run[] {
    return this.p.rLst.map((r) => new Run(r.el, this.part));
  }

  /** Concatenated run text. */
  get text(): string {
    return this.p.text;
  }

  /** Replaces content with a single run; w:pPr (style/format) preserved. */
  set text(value: string) {
    this.p.clearContent();
    this.addRun(value);
  }

  /** The applied paragraph style, resolved against the document's styles. */
  get style(): Style | undefined {
    const styles = documentStyles(this.part);
    if (!styles) return undefined;
    const id = this.styleId ?? styles.defaultFor("paragraph")?.styleId;
    return id === undefined ? undefined : styles.getById(id);
  }
  set style(value: Style | string | undefined) {
    if (value === undefined) {
      this.styleId = undefined;
      return;
    }
    if (typeof value !== "string") {
      this.styleId = value.styleId;
      return;
    }
    const resolved = documentStyles(this.part)?.lookup(value);
    this.styleId = resolved?.styleId ?? value;
  }

  /** The paragraph-style id (w:pStyle/@w:val), or undefined. */
  get styleId(): string | undefined {
    return this.p.styleVal;
  }
  set styleId(value: string | undefined) {
    const pPr = this.p.getOrAddPPr();
    let pStyle = pPr.find(W, "pStyle");
    if (value === undefined) {
      if (pStyle) pPr.removeChild(pStyle);
      return;
    }
    if (!pStyle) {
      // w:pStyle is the first child of w:pPr
      pStyle = createElement("w:pStyle", pPr);
      pPr.insertBefore(pStyle, pPr.children[0] ?? null);
    }
    pStyle.setAttr("w:val", value);
  }

  // -- formatting --------------------------------------------------------
  #pprHost(): PPrHost {
    const p = this.p;
    return {
      pPr: () => {
        const e = p.pPr;
        return e ? new CT_PPr(e) : null;
      },
      getOrAddPPr: () => new CT_PPr(p.getOrAddPPr()),
    };
  }

  get paragraphFormat(): ParagraphFormat {
    return new ParagraphFormat(this.#pprHost());
  }

  get alignment(): WdAlignParagraph | undefined {
    return this.paragraphFormat.alignment;
  }
  set alignment(value: WdAlignParagraph | undefined) {
    this.paragraphFormat.alignment = value;
  }

  /** Default run properties for the paragraph (w:pPr/w:rPr — the mark props). */
  get font(): Font {
    const p = this.p;
    const host: RPrHost = {
      rPr: () => {
        const rPr = p.pPr?.find(W, "rPr");
        return rPr ? new CT_RPr(rPr) : null;
      },
      getOrAddRPr: () => new CT_RPr(new CT_PPr(p.getOrAddPPr()).getOrAddChild("w:rPr")),
    };
    return new Font(host);
  }

  addRun(text = ""): Run {
    const r = this.p.addR();
    if (text) r.setText(text);
    return new Run(r.el, this.part);
  }

  /** Insert a new paragraph before this one; returns it. */
  insertParagraphBefore(text = "", styleId?: string): Paragraph {
    const parentEl = this.p.el.parent;
    if (parentEl === null) throw new Error("paragraph has no parent to insert before");
    const newP = new BlockContainerElm(parentEl).insertPBefore(this.p.el);
    const para = new Paragraph(newP.el, this.part);
    if (text) para.addRun(text);
    if (styleId !== undefined) para.styleId = styleId;
    return para;
  }

  // -- list numbering (read; full authoring deferred) --------------------
  #numPr(): XmlElement | null {
    return this.p.pPr?.find(W, "numPr") ?? null;
  }
  /** The numbering id (w:numPr/w:numId), or undefined when not in a list. */
  get numId(): number | undefined {
    const v = this.#numPr()?.find(W, "numId")?.getAttr("w:val");
    return v == null ? undefined : parseInt(v, 10);
  }
  /** The list indent level (w:numPr/w:ilvl), default 0. */
  get listLevel(): number {
    const v = this.#numPr()?.find(W, "ilvl")?.getAttr("w:val");
    return v == null ? 0 : parseInt(v, 10);
  }

  /** Remove run-level content; w:pPr survives. */
  clear(): this {
    this.p.clearContent();
    return this;
  }
}
