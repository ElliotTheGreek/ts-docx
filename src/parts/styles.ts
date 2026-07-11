/** Styles part (word/styles.xml) — port of docx/parts/styles.py. */
import { XmlPart } from "../opc/package.js";
import { CT_Styles } from "../oxml/styles.js";
import { Styles } from "../styles/styles.js";

export class StylesPart extends XmlPart {
  get styles(): Styles {
    return new Styles(new CT_Styles(this.root));
  }
}
