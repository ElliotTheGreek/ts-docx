/** `w:numbering` element wrapper — port of docx/oxml/numbering.py (read side). */
import { OxmlWrapper } from "./base.js";

/** `w:numbering` (root of word/numbering.xml). Full authoring is deferred; this
 * wrapper preserves the part on round-trip and exposes its abstractNum ids. */
export class CT_Numbering extends OxmlWrapper {
  get numIds(): number[] {
    return this.zeroOrMore("w:num")
      .map((n) => n.getAttr("w:numId"))
      .filter((v): v is string => v !== null)
      .map((v) => parseInt(v, 10));
  }
}
