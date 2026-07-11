/** Style — port of docx/styles/style.py. */
import { CT_Style } from "../oxml/styles.js";
import { CT_PPr, CT_RPr } from "../oxml/props.js";
import { Font } from "../text/font.js";
import { ParagraphFormat } from "../text/parfmt.js";
import { WdStyleType } from "../enums/styles.js";
import type { Styles } from "./styles.js";

export class Style {
  constructor(
    readonly ct: CT_Style,
    private readonly styles: Styles,
  ) {}

  get element() {
    return this.ct.el;
  }
  get styleId(): string | undefined {
    return this.ct.styleId;
  }
  get name(): string | undefined {
    return this.ct.name;
  }
  get type(): WdStyleType | undefined {
    return this.ct.type as WdStyleType | undefined;
  }
  get isDefault(): boolean {
    return this.ct.isDefault;
  }
  get hidden(): boolean {
    return this.ct.hidden;
  }
  get priority(): number | undefined {
    return this.ct.priority;
  }

  /** The style this one is based on (w:basedOn), resolved, or undefined. */
  get baseStyle(): Style | undefined {
    const id = this.ct.basedOn;
    return id === undefined ? undefined : this.styles.getById(id);
  }

  /** Character formatting defined on the style (w:rPr). */
  get font(): Font {
    const ct = this.ct;
    return new Font({
      rPr: () => {
        const r = ct.rPr;
        return r ? new CT_RPr(r) : null;
      },
      getOrAddRPr: () => new CT_RPr(ct.getOrAddRPr()),
    });
  }

  /** Paragraph formatting defined on the style (w:pPr). */
  get paragraphFormat(): ParagraphFormat {
    const ct = this.ct;
    return new ParagraphFormat({
      pPr: () => {
        const p = ct.pPr;
        return p ? new CT_PPr(p) : null;
      },
      getOrAddPPr: () => new CT_PPr(ct.getOrAddPPr()),
    });
  }
}
