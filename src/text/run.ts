/** Run — port of docx/text/run.py (text + breaks/tabs + character formatting). */
import { XmlElement } from "../xml/dom.js";
import { CT_R } from "../oxml/text.js";
import { CT_RPr } from "../oxml/props.js";
import { nsmap } from "../oxml/ns.js";
import { Font, RPrHost } from "./font.js";
import { WdUnderline } from "../enums/text.js";
import { documentStyles } from "../styles/styles.js";
import { newInlinePicture, nextDrawingId } from "../oxml/shape.js";
import { Image, getOrAddImagePart } from "../parts/image.js";
import { RELATIONSHIP_TYPE as RT } from "../opc/constants.js";
import { InlineShape } from "../shape.js";
import type { Emu } from "../util.js";
import type { Style } from "../styles/style.js";
import type { XmlPart } from "../opc/package.js";

/** A page/column/line break kind for `Run.addBreak`. */
export type BreakType = "line" | "page" | "column";

export class Run {
  private readonly r: CT_R;

  constructor(
    rEl: XmlElement,
    protected readonly part: XmlPart,
  ) {
    this.r = new CT_R(rEl);
  }

  get element(): XmlElement {
    return this.r.el;
  }

  get text(): string {
    return this.r.text;
  }

  /** THE formatting-preserving edit: w:rPr untouched; \t → w:tab, \n → w:br. */
  set text(value: string) {
    this.r.setText(value);
  }

  #host(): RPrHost {
    const r = this.r;
    return {
      rPr: () => {
        const e = r.rPr;
        return e ? new CT_RPr(e) : null;
      },
      getOrAddRPr: () => new CT_RPr(r.getOrAddRPr()),
    };
  }

  get font(): Font {
    return new Font(this.#host());
  }

  // convenience passthroughs (python-docx Run.bold/italic/underline)
  get bold(): boolean | undefined {
    return this.font.bold;
  }
  set bold(value: boolean | undefined) {
    this.font.bold = value;
  }
  get italic(): boolean | undefined {
    return this.font.italic;
  }
  set italic(value: boolean | undefined) {
    this.font.italic = value;
  }
  get underline(): boolean | WdUnderline | undefined {
    return this.font.underline;
  }
  set underline(value: boolean | WdUnderline | undefined) {
    this.font.underline = value;
  }

  /** The run's character-style id (w:rStyle/@w:val), or undefined. */
  get styleId(): string | undefined {
    return this.r.rPr?.find(nsmap.w, "rStyle")?.getAttr("w:val") ?? undefined;
  }
  set styleId(value: string | undefined) {
    new CT_RPr(this.r.getOrAddRPr()).setVal("w:rStyle", value);
  }

  /** The applied character style, resolved against the document's styles. */
  get style(): Style | undefined {
    const id = this.styleId;
    if (id === undefined) return undefined;
    return documentStyles(this.part)?.getById(id);
  }
  set style(value: Style | string | undefined) {
    if (value === undefined || typeof value !== "string") {
      this.styleId = value?.styleId;
      return;
    }
    const resolved = documentStyles(this.part)?.lookup(value);
    this.styleId = resolved?.styleId ?? value;
  }

  addBreak(type: BreakType = "line"): void {
    this.r.addBr(type === "line" ? undefined : type);
  }

  addTab(): void {
    this.r.addTab();
  }

  /** Append an inline picture (file path or bytes). Width/height keep aspect
   * ratio when only one is given; native size when neither is. */
  addPicture(source: string | Uint8Array, width?: Emu, height?: Emu): InlineShape {
    const image = typeof source === "string" ? Image.fromFile(source) : Image.fromBlob(source);
    const imagePart = getOrAddImagePart(this.part.pkg, image);
    const rId = this.part.relateTo(imagePart, RT.IMAGE);
    const [cx, cy] = imagePart.scaledDimensions(width, height);
    const shapeId = nextDrawingId(this.part.root);
    const drawing = newInlinePicture(rId, cx, cy, shapeId, imagePart.desc);
    this.r.el.appendChild(drawing);
    return new InlineShape(drawing, this.part);
  }
}
