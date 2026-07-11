/** InlineShape / InlineShapes — port of docx/shape.py. */
import { XmlElement } from "./xml/dom.js";
import { nsmap } from "./oxml/ns.js";
import { RELATIONSHIP_TYPE as RT } from "./opc/constants.js";
import { Image, ImagePart, getOrAddImagePart } from "./parts/image.js";
import { Emu } from "./util.js";
import type { XmlPart } from "./opc/package.js";

const A = nsmap.a;
const WP = nsmap.wp;

export type InlineShapeType = "picture" | "unknown";

export class InlineShape {
  constructor(
    readonly element: XmlElement, // the w:drawing element
    private readonly part: XmlPart,
  ) {}

  #extent(): XmlElement | null {
    return this.element.findAllDeep(WP, "extent")[0] ?? null;
  }
  #blip(): XmlElement | null {
    return this.element.findAllDeep(A, "blip")[0] ?? null;
  }

  get type(): InlineShapeType {
    return this.element.findAllDeep(nsmap.pic, "pic").length > 0 ? "picture" : "unknown";
  }

  get width(): Emu | undefined {
    const v = this.#extent()?.getAttr("cx");
    return v == null ? undefined : (parseInt(v, 10) as Emu);
  }
  set width(value: Emu | undefined) {
    if (value === undefined) return;
    this.#extent()?.setAttr("cx", String(Math.trunc(value)));
    this.element.findAllDeep(A, "ext")[0]?.setAttr("cx", String(Math.trunc(value)));
  }
  get height(): Emu | undefined {
    const v = this.#extent()?.getAttr("cy");
    return v == null ? undefined : (parseInt(v, 10) as Emu);
  }
  set height(value: Emu | undefined) {
    if (value === undefined) return;
    this.#extent()?.setAttr("cy", String(Math.trunc(value)));
    this.element.findAllDeep(A, "ext")[0]?.setAttr("cy", String(Math.trunc(value)));
  }

  /** The embedded image part, or undefined for a non-picture shape. */
  get image(): Image | undefined {
    const rId = this.#blip()?.getAttrNS(nsmap.r, "embed");
    if (!rId) return undefined;
    const part = this.part.relatedPart(rId);
    return part instanceof ImagePart ? part.image : undefined;
  }

  /** Swap the embedded image, keeping the shape's position and size. */
  replaceImage(source: Uint8Array): void {
    const blip = this.#blip();
    if (!blip) throw new Error("inline shape has no image to replace");
    const newPart = getOrAddImagePart(this.part.pkg, Image.fromBlob(source));
    const newRId = this.part.relateTo(newPart, RT.IMAGE);
    const oldRId = blip.getAttrNS(nsmap.r, "embed");
    blip.setAttr("r:embed", newRId);
    if (oldRId && oldRId !== newRId) this.part.dropRel(oldRId);
  }
}

export class InlineShapes {
  constructor(
    private readonly bodyEl: XmlElement,
    private readonly part: XmlPart,
  ) {}

  #drawings(): XmlElement[] {
    return this.bodyEl.findAllDeep(nsmap.w, "drawing").filter((d) => d.find(WP, "inline") !== null);
  }

  get length(): number {
    return this.#drawings().length;
  }
  get(index: number): InlineShape {
    const d = this.#drawings().at(index);
    if (!d) throw new RangeError(`inline shape index ${index} out of range`);
    return new InlineShape(d, this.part);
  }
  [Symbol.iterator](): Iterator<InlineShape> {
    const part = this.part;
    return this.#drawings().map((d) => new InlineShape(d, part))[Symbol.iterator]();
  }
}
