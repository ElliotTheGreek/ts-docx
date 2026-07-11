/** Numbering part (word/numbering.xml) — port of docx/parts/numbering.py.
 * M5: read-only round-trip carrier. List level/numId are read from paragraphs;
 * full numbering authoring is a flagged later milestone. */
import { XmlPart } from "../opc/package.js";
import { CT_Numbering } from "../oxml/numbering.js";

export class NumberingPart extends XmlPart {
  get numbering(): CT_Numbering {
    return new CT_Numbering(this.root);
  }
}
