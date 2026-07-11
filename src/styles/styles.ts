/** Styles collection — port of docx/styles/styles.py. */
import { CT_Styles } from "../oxml/styles.js";
import { RELATIONSHIP_TYPE as RT } from "../opc/constants.js";
import { WdStyleType } from "../enums/styles.js";
import { Style } from "./style.js";
import type { XmlPart } from "../opc/package.js";

export class Styles {
  constructor(private readonly ct: CT_Styles) {}

  get length(): number {
    return this.ct.styleLst.length;
  }

  [Symbol.iterator](): Iterator<Style> {
    return this.ct.styleLst.map((s) => new Style(s, this))[Symbol.iterator]();
  }

  getById(styleId: string): Style | undefined {
    const ct = this.ct.getById(styleId);
    return ct ? new Style(ct, this) : undefined;
  }

  getByName(name: string): Style | undefined {
    const ct = this.ct.getByName(name);
    return ct ? new Style(ct, this) : undefined;
  }

  /** Resolve a style by name first, then by id (for `paragraph.style = "…"`). */
  lookup(nameOrId: string): Style | undefined {
    return this.getByName(nameOrId) ?? this.getById(nameOrId);
  }

  defaultFor(type: WdStyleType): Style | undefined {
    const ct = this.ct.defaultForType(type);
    return ct ? new Style(ct, this) : undefined;
  }
}

/** Resolve the package's styles part from any part, or null if absent. */
export function documentStyles(part: XmlPart): Styles | null {
  let stylesPart;
  try {
    stylesPart = part.pkg.mainDocumentPart.partRelatedBy(RT.STYLES);
  } catch {
    return null;
  }
  // StylesPart.styles builds the collection (typed loosely to avoid a cycle).
  return (stylesPart as unknown as { styles: Styles }).styles;
}
