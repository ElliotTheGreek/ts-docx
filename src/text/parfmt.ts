/**
 * ParagraphFormat — port of docx/text/parfmt.py. Paragraph-level formatting
 * held as w:pPr child elements (indents/spacing in twips). Reads never mutate.
 */
import { CT_PPr } from "../oxml/props.js";
import { WD_LINE_SPACING, WdAlignParagraph, WdLineSpacing } from "../enums/text.js";
import { TabStops } from "./tabstops.js";
import { Emu, Length, Twips } from "../util.js";

/** Lazy provider of the owning w:pPr (created only on write). */
export interface PPrHost {
  pPr(): CT_PPr | null;
  getOrAddPPr(): CT_PPr;
}

export class ParagraphFormat {
  constructor(private readonly host: PPrHost) {}

  // -- alignment ---------------------------------------------------------
  get alignment(): WdAlignParagraph | undefined {
    return this.host.pPr()?.getVal("jc") as WdAlignParagraph | undefined;
  }
  set alignment(value: WdAlignParagraph | undefined) {
    if (value === undefined) this.host.pPr()?.removeChildTag("jc");
    else this.host.getOrAddPPr().setVal("w:jc", value);
  }

  // -- indents (w:ind, twips) -------------------------------------------
  #indAttr(name: string): Emu | undefined {
    const v = this.host.pPr()?.child("ind")?.getAttr(name);
    return v == null ? undefined : Twips(parseInt(v, 10));
  }
  #setIndAttr(name: string, value: Emu | undefined): void {
    if (value === undefined) {
      const ind = this.host.pPr()?.child("ind");
      ind?.removeAttr(name);
      return;
    }
    this.host.getOrAddPPr().getOrAddChild("w:ind").setAttr(name, String(Length.twips(value)));
  }

  get leftIndent(): Emu | undefined {
    return this.#indAttr("w:left");
  }
  set leftIndent(value: Emu | undefined) {
    this.#setIndAttr("w:left", value);
  }
  get rightIndent(): Emu | undefined {
    return this.#indAttr("w:right");
  }
  set rightIndent(value: Emu | undefined) {
    this.#setIndAttr("w:right", value);
  }

  /** Positive = first-line indent (w:firstLine); negative = hanging (w:hanging). */
  get firstLineIndent(): Emu | undefined {
    const ind = this.host.pPr()?.child("ind");
    if (!ind) return undefined;
    const hanging = ind.getAttr("w:hanging");
    if (hanging != null) return Twips(-parseInt(hanging, 10));
    const firstLine = ind.getAttr("w:firstLine");
    return firstLine == null ? undefined : Twips(parseInt(firstLine, 10));
  }
  set firstLineIndent(value: Emu | undefined) {
    const pPr = this.host.pPr();
    if (value === undefined) {
      const ind = pPr?.child("ind");
      ind?.removeAttr("w:firstLine");
      ind?.removeAttr("w:hanging");
      return;
    }
    const ind = this.host.getOrAddPPr().getOrAddChild("w:ind");
    if (value < 0) {
      ind.removeAttr("w:firstLine");
      ind.setAttr("w:hanging", String(Length.twips(-value)));
    } else {
      ind.removeAttr("w:hanging");
      ind.setAttr("w:firstLine", String(Length.twips(value)));
    }
  }

  // -- spacing (w:spacing, twips) ---------------------------------------
  #spacingAttr(name: string): Emu | undefined {
    const v = this.host.pPr()?.child("spacing")?.getAttr(name);
    return v == null ? undefined : Twips(parseInt(v, 10));
  }
  #setSpacingAttr(name: string, value: Emu | undefined): void {
    if (value === undefined) {
      this.host.pPr()?.child("spacing")?.removeAttr(name);
      return;
    }
    this.host.getOrAddPPr().getOrAddChild("w:spacing").setAttr(name, String(Length.twips(value)));
  }

  get spaceBefore(): Emu | undefined {
    return this.#spacingAttr("w:before");
  }
  set spaceBefore(value: Emu | undefined) {
    this.#setSpacingAttr("w:before", value);
  }
  get spaceAfter(): Emu | undefined {
    return this.#spacingAttr("w:after");
  }
  set spaceAfter(value: Emu | undefined) {
    this.#setSpacingAttr("w:after", value);
  }

  // -- line spacing ------------------------------------------------------
  /** A multiple (number) when the rule is auto/multiple, else an EMU height. */
  get lineSpacing(): number | Emu | undefined {
    const spacing = this.host.pPr()?.child("spacing");
    const line = spacing?.getAttr("w:line");
    if (line == null) return undefined;
    const rule = spacing?.getAttr("w:lineRule");
    if (rule === "exact" || rule === "atLeast") return Twips(parseInt(line, 10));
    return parseInt(line, 10) / 240;
  }
  set lineSpacing(value: number | Emu | undefined) {
    const spacing = this.host.pPr()?.child("spacing");
    if (value === undefined) {
      spacing?.removeAttr("w:line");
      spacing?.removeAttr("w:lineRule");
      return;
    }
    const el = this.host.getOrAddPPr().getOrAddChild("w:spacing");
    if (isLength(value)) {
      el.setAttr("w:line", String(Length.twips(value)));
      el.setAttr("w:lineRule", "exact");
    } else {
      el.setAttr("w:line", String(Math.round(value * 240)));
      el.setAttr("w:lineRule", "auto");
    }
  }

  /** The line-spacing rule, or undefined when no line spacing is set. */
  get lineSpacingRule(): WdLineSpacing | undefined {
    const spacing = this.host.pPr()?.child("spacing");
    const line = spacing?.getAttr("w:line");
    if (line == null) return undefined;
    const rule = spacing?.getAttr("w:lineRule");
    if (rule === "exact") return WD_LINE_SPACING.EXACTLY;
    if (rule === "atLeast") return WD_LINE_SPACING.AT_LEAST;
    const n = parseInt(line, 10);
    if (n === 240) return WD_LINE_SPACING.SINGLE;
    if (n === 360) return WD_LINE_SPACING.ONE_POINT_FIVE;
    if (n === 480) return WD_LINE_SPACING.DOUBLE;
    return WD_LINE_SPACING.MULTIPLE;
  }
  set lineSpacingRule(value: WdLineSpacing | undefined) {
    if (value === undefined) return;
    const el = this.host.getOrAddPPr().getOrAddChild("w:spacing");
    if (value === WD_LINE_SPACING.EXACTLY) el.setAttr("w:lineRule", "exact");
    else if (value === WD_LINE_SPACING.AT_LEAST) el.setAttr("w:lineRule", "atLeast");
    else if (value === WD_LINE_SPACING.SINGLE) {
      el.setAttr("w:lineRule", "auto");
      el.setAttr("w:line", "240");
    } else if (value === WD_LINE_SPACING.ONE_POINT_FIVE) {
      el.setAttr("w:lineRule", "auto");
      el.setAttr("w:line", "360");
    } else if (value === WD_LINE_SPACING.DOUBLE) {
      el.setAttr("w:lineRule", "auto");
      el.setAttr("w:line", "480");
    } else el.setAttr("w:lineRule", "auto");
  }

  // -- boolean toggles ---------------------------------------------------
  get keepWithNext(): boolean | undefined {
    return this.host.pPr()?.getOnOff("keepNext");
  }
  set keepWithNext(value: boolean | undefined) {
    this.host.getOrAddPPr().setOnOff("w:keepNext", value);
  }
  get keepTogether(): boolean | undefined {
    return this.host.pPr()?.getOnOff("keepLines");
  }
  set keepTogether(value: boolean | undefined) {
    this.host.getOrAddPPr().setOnOff("w:keepLines", value);
  }
  get pageBreakBefore(): boolean | undefined {
    return this.host.pPr()?.getOnOff("pageBreakBefore");
  }
  set pageBreakBefore(value: boolean | undefined) {
    this.host.getOrAddPPr().setOnOff("w:pageBreakBefore", value);
  }
  get widowControl(): boolean | undefined {
    return this.host.pPr()?.getOnOff("widowControl");
  }
  set widowControl(value: boolean | undefined) {
    this.host.getOrAddPPr().setOnOff("w:widowControl", value);
  }

  // -- tab stops ---------------------------------------------------------
  get tabStops(): TabStops {
    return new TabStops(this.host.getOrAddPPr());
  }
}

/** Disambiguate a line-spacing MULTIPLE (small, e.g. 1.5) from an EMU HEIGHT
 * (>= 1 twip = 635). Word never uses a multiple anywhere near 635, nor a line
 * height below one twip, so the threshold is unambiguous in practice. */
function isLength(v: number | Emu): v is Emu {
  return v >= 635;
}
