/** `w:styles` / `w:style` element wrappers — port of docx/oxml/styles.py. */
import { XmlElement } from "../xml/dom.js";
import { OxmlWrapper } from "./base.js";
import { nsmap } from "./ns.js";

const W = nsmap.w;

/** `w:style`. */
export class CT_Style extends OxmlWrapper {
  get type(): string | undefined {
    return this.el.getAttr("w:type") ?? undefined;
  }
  get styleId(): string | undefined {
    return this.el.getAttr("w:styleId") ?? undefined;
  }
  get isDefault(): boolean {
    const v = this.el.getAttr("w:default");
    return v === "1" || v === "true" || v === "on";
  }
  /** The display name (w:name/@w:val). */
  get name(): string | undefined {
    return this.el.find(W, "name")?.getAttr("w:val") ?? undefined;
  }
  /** The base style id (w:basedOn/@w:val). */
  get basedOn(): string | undefined {
    return this.el.find(W, "basedOn")?.getAttr("w:val") ?? undefined;
  }
  get rPr(): XmlElement | null {
    return this.el.find(W, "rPr");
  }
  getOrAddRPr(): XmlElement {
    return this.getOrAdd("w:rPr", ["w:tblPr", "w:trPr", "w:tcPr"]);
  }
  get pPr(): XmlElement | null {
    return this.el.find(W, "pPr");
  }
  getOrAddPPr(): XmlElement {
    return this.getOrAdd("w:pPr", ["w:rPr", "w:tblPr", "w:trPr", "w:tcPr"]);
  }
  get hidden(): boolean {
    return this.el.find(W, "hidden") !== null;
  }
  get priority(): number | undefined {
    const v = this.el.find(W, "uiPriority")?.getAttr("w:val");
    return v == null ? undefined : parseInt(v, 10);
  }
}

/** `w:styles` (root of word/styles.xml). */
export class CT_Styles extends OxmlWrapper {
  get styleLst(): CT_Style[] {
    return this.zeroOrMore("w:style").map((e) => new CT_Style(e));
  }
  getById(styleId: string): CT_Style | null {
    return this.styleLst.find((s) => s.styleId === styleId) ?? null;
  }
  getByName(name: string): CT_Style | null {
    return this.styleLst.find((s) => s.name === name) ?? null;
  }
  defaultForType(type: string): CT_Style | null {
    return this.styleLst.find((s) => s.type === type && s.isDefault) ?? null;
  }
}
