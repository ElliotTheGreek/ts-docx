/**
 * w:rPr / w:pPr child-property wrappers — port of docx/oxml/text/font.py and
 * docx/oxml/text/parfmt.py (CT_RPr / CT_PPr).
 *
 * WordprocessingML expresses run and paragraph properties as ordered CHILD
 * ELEMENTS (unlike DrawingML's attributes). Children must appear in schema
 * order (EG_RPrBase / EG_PPrBase); a new child is inserted before the first
 * existing child that comes AFTER it in the sequence.
 */
import { XmlElement } from "../xml/dom.js";
import { OxmlWrapper } from "./base.js";
import { NsTag, nsmap } from "./ns.js";

const W = nsmap.w;

/** CT_RPr child order (EG_RPrBase). */
export const RPR_TAG_SEQ: readonly NsTag[] = [
  "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps",
  "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint",
  "w:noProof", "w:snapToGrid", "w:vanish", "w:webHidden", "w:color", "w:spacing",
  "w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect",
  "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang",
  "w:eastAsianLayout", "w:specVanish", "w:oMath",
] as const;

/** CT_PPr child order (EG_PPrBase + rPr + sectPr). */
export const PPR_TAG_SEQ: readonly NsTag[] = [
  "w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr",
  "w:widowControl", "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd", "w:tabs",
  "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct",
  "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd",
  "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents",
  "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
  "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr",
  "w:pPrChange",
] as const;

/** Tags that come after `tag` in `seq` (its insertion successors). */
export function successorsAfter(seq: readonly NsTag[], tag: NsTag): NsTag[] {
  const i = seq.indexOf(tag);
  return i === -1 ? [] : seq.slice(i + 1);
}

/** Parse ST_OnOff: absent-val (element present) counts as true. */
function onOffFromVal(val: string | null): boolean {
  if (val === null) return true;
  return !(val === "0" || val === "false" || val === "off");
}

/** Base for a properties element (w:rPr or w:pPr) with sequence-ordered children. */
abstract class PropsElm extends OxmlWrapper {
  protected abstract seq(): readonly NsTag[];

  child(localName: string): XmlElement | null {
    return this.el.find(W, localName);
  }

  getOrAddChild(tag: NsTag): XmlElement {
    return this.getOrAdd(tag, successorsAfter(this.seq(), tag));
  }

  removeChildTag(localName: string): void {
    const el = this.child(localName);
    if (el) this.el.removeChild(el);
  }

  // -- OnOff toggle child (w:b, w:i, w:caps, ...) ------------------------
  getOnOff(localName: string): boolean | undefined {
    const el = this.child(localName);
    if (el === null) return undefined;
    return onOffFromVal(el.getAttr("w:val"));
  }

  setOnOff(tag: NsTag, value: boolean | undefined): void {
    const localName = tag.slice(2);
    if (value === undefined) {
      this.removeChildTag(localName);
      return;
    }
    const el = this.getOrAddChild(tag);
    if (value) el.removeAttr("w:val");
    else el.setAttr("w:val", "0");
  }

  // -- @w:val string child (w:pStyle, w:color, w:u, w:highlight, ...) ----
  getVal(localName: string): string | undefined {
    return this.child(localName)?.getAttr("w:val") ?? undefined;
  }

  setVal(tag: NsTag, value: string | undefined): void {
    const localName = tag.slice(2);
    if (value === undefined) {
      this.removeChildTag(localName);
      return;
    }
    this.getOrAddChild(tag).setAttr("w:val", value);
  }
}

export class CT_RPr extends PropsElm {
  protected seq(): readonly NsTag[] {
    return RPR_TAG_SEQ;
  }
}

export class CT_PPr extends PropsElm {
  protected seq(): readonly NsTag[] {
    return PPR_TAG_SEQ;
  }
}
