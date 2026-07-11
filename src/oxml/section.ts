/** `w:sectPr` element wrapper — port of docx/oxml/section.py CT_SectPr. */
import { XmlElement } from "../xml/dom.js";
import { OxmlWrapper, createElement } from "./base.js";
import { NsTag, nsmap } from "./ns.js";

const W = nsmap.w;

/** CT_SectPr child order. */
const SECTPR_TAG_SEQ: readonly NsTag[] = [
  "w:headerReference", "w:footerReference", "w:footnotePr", "w:endnotePr", "w:type",
  "w:pgSz", "w:pgMar", "w:paperSrc", "w:pgBorders", "w:lnNumType", "w:pgNumType",
  "w:cols", "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg", "w:textDirection",
  "w:bidi", "w:rtlGutter", "w:docGrid", "w:printerSettings", "w:sectPrChange",
] as const;

function successorsAfter(tag: NsTag): NsTag[] {
  const i = SECTPR_TAG_SEQ.indexOf(tag);
  return i === -1 ? [] : SECTPR_TAG_SEQ.slice(i + 1);
}

export class CT_SectPr extends OxmlWrapper {
  /** Get or create a child in schema order. */
  getOrAddChildSeq(tag: NsTag): XmlElement {
    return this.getOrAdd(tag, successorsAfter(tag));
  }

  child(localName: string): XmlElement | null {
    return this.el.find(W, localName);
  }

  // -- w:type ------------------------------------------------------------
  get startType(): string | undefined {
    return this.child("type")?.getAttr("w:val") ?? undefined;
  }
  set startType(value: string | undefined) {
    if (value === undefined) {
      const t = this.child("type");
      if (t) this.el.removeChild(t);
      return;
    }
    this.getOrAddChildSeq("w:type").setAttr("w:val", value);
  }

  // -- w:pgSz ------------------------------------------------------------
  pgSzAttr(name: string): string | null {
    return this.child("pgSz")?.getAttr(name) ?? null;
  }
  setPgSzAttr(name: string, value: string): void {
    this.getOrAddChildSeq("w:pgSz").setAttr(name, value);
  }
  removePgSzAttr(name: string): void {
    this.child("pgSz")?.removeAttr(name);
  }

  // -- w:pgMar -----------------------------------------------------------
  pgMarAttr(name: string): string | null {
    return this.child("pgMar")?.getAttr(name) ?? null;
  }
  setPgMarAttr(name: string, value: string): void {
    this.getOrAddChildSeq("w:pgMar").setAttr(name, value);
  }

  // -- header / footer references ---------------------------------------
  headerReference(type: string): XmlElement | null {
    return this.el.findAll(W, "headerReference").find((r) => refType(r) === type) ?? null;
  }
  footerReference(type: string): XmlElement | null {
    return this.el.findAll(W, "footerReference").find((r) => refType(r) === type) ?? null;
  }

  addHeaderReference(type: string, rId: string): XmlElement {
    const ref = createElement("w:headerReference", this.el);
    ref.setAttr("w:type", type);
    ref.setAttr("r:id", rId);
    this.#insertRef(ref);
    return ref;
  }
  addFooterReference(type: string, rId: string): XmlElement {
    const ref = createElement("w:footerReference", this.el);
    ref.setAttr("w:type", type);
    ref.setAttr("r:id", rId);
    this.#insertRef(ref);
    return ref;
  }

  #insertRef(ref: XmlElement): void {
    // header/footer references lead the sectPr; insert before the first
    // non-reference child.
    for (const c of this.el.childElements) {
      if (c.nsUri === W && (c.localName === "headerReference" || c.localName === "footerReference")) {
        continue;
      }
      this.el.insertBefore(ref, c);
      return;
    }
    this.el.appendChild(ref);
  }

  removeHeaderReference(type: string): string | null {
    const ref = this.headerReference(type);
    if (!ref) return null;
    const rId = ref.getAttrNS(nsmap.r, "id");
    this.el.removeChild(ref);
    return rId;
  }
  removeFooterReference(type: string): string | null {
    const ref = this.footerReference(type);
    if (!ref) return null;
    const rId = ref.getAttrNS(nsmap.r, "id");
    this.el.removeChild(ref);
    return rId;
  }

  // -- titlePg (different first page) ------------------------------------
  get titlePg(): boolean {
    const el = this.child("titlePg");
    if (el === null) return false;
    const val = el.getAttr("w:val");
    return !(val === "0" || val === "false" || val === "off");
  }
  set titlePg(value: boolean) {
    if (!value) {
      const el = this.child("titlePg");
      if (el) this.el.removeChild(el);
      return;
    }
    this.getOrAddChildSeq("w:titlePg").removeAttr("w:val");
  }
}

function refType(ref: XmlElement): string {
  return ref.getAttr("w:type") ?? "default";
}
