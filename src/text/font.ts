/**
 * Font — port of docx/text/font.py. Character formatting held as w:rPr child
 * elements. Reads are non-mutating (w:rPr materializes only on write).
 */
import { CT_RPr } from "../oxml/props.js";
import { ColorFormat, RPrProvider } from "../dml/color.js";
import { WdUnderline } from "../enums/text.js";
import { Emu, HalfPoints, Length } from "../util.js";

/** Lazy provider of the owning w:rPr wrapper. */
export interface RPrHost {
  rPr(): CT_RPr | null;
  getOrAddRPr(): CT_RPr;
}

export class Font {
  constructor(private readonly host: RPrHost) {}

  #provider(): RPrProvider {
    const h = this.host;
    return { get: () => h.rPr(), getOrAdd: () => h.getOrAddRPr() };
  }

  // -- boolean toggles ---------------------------------------------------
  get bold(): boolean | undefined {
    return this.host.rPr()?.getOnOff("b");
  }
  set bold(value: boolean | undefined) {
    this.host.getOrAddRPr().setOnOff("w:b", value);
  }

  get italic(): boolean | undefined {
    return this.host.rPr()?.getOnOff("i");
  }
  set italic(value: boolean | undefined) {
    this.host.getOrAddRPr().setOnOff("w:i", value);
  }

  get strike(): boolean | undefined {
    return this.host.rPr()?.getOnOff("strike");
  }
  set strike(value: boolean | undefined) {
    this.host.getOrAddRPr().setOnOff("w:strike", value);
  }

  get allCaps(): boolean | undefined {
    return this.host.rPr()?.getOnOff("caps");
  }
  set allCaps(value: boolean | undefined) {
    this.host.getOrAddRPr().setOnOff("w:caps", value);
  }

  get smallCaps(): boolean | undefined {
    return this.host.rPr()?.getOnOff("smallCaps");
  }
  set smallCaps(value: boolean | undefined) {
    this.host.getOrAddRPr().setOnOff("w:smallCaps", value);
  }

  // -- underline ---------------------------------------------------------
  /** true = single, false = explicit none, a WD_UNDERLINE token, or undefined. */
  get underline(): boolean | WdUnderline | undefined {
    const val = this.host.rPr()?.getVal("u");
    if (val === undefined) return undefined;
    if (val === "single") return true;
    if (val === "none") return false;
    return val as WdUnderline;
  }
  set underline(value: boolean | WdUnderline | undefined) {
    if (value === undefined) {
      this.host.rPr()?.removeChildTag("u");
      return;
    }
    const token = value === true ? "single" : value === false ? "none" : value;
    this.host.getOrAddRPr().setVal("w:u", token);
  }

  // -- font name ---------------------------------------------------------
  get name(): string | undefined {
    return this.host.rPr()?.child("rFonts")?.getAttr("w:ascii") ?? undefined;
  }
  set name(value: string | undefined) {
    if (value === undefined) {
      const rFonts = this.host.rPr()?.child("rFonts");
      if (rFonts) {
        rFonts.removeAttr("w:ascii");
        rFonts.removeAttr("w:hAnsi");
      }
      return;
    }
    const rFonts = this.host.getOrAddRPr().getOrAddChild("w:rFonts");
    rFonts.setAttr("w:ascii", value);
    rFonts.setAttr("w:hAnsi", value);
  }

  // -- size (half-points) ------------------------------------------------
  get size(): Emu | undefined {
    const v = this.host.rPr()?.getVal("sz");
    return v === undefined ? undefined : HalfPoints(parseInt(v, 10));
  }
  set size(value: Emu | undefined) {
    if (value === undefined) {
      this.host.rPr()?.removeChildTag("sz");
      return;
    }
    this.host.getOrAddRPr().setVal("w:sz", String(Length.halfPoints(value)));
  }

  // -- color / highlight -------------------------------------------------
  get color(): ColorFormat {
    return new ColorFormat(this.#provider());
  }

  /** Highlight color (WD_COLOR_INDEX token, e.g. "yellow"), or undefined. */
  get highlightColor(): string | undefined {
    return this.host.rPr()?.getVal("highlight");
  }
  set highlightColor(value: string | undefined) {
    if (value === undefined) this.host.rPr()?.removeChildTag("highlight");
    else this.host.getOrAddRPr().setVal("w:highlight", value);
  }

  // -- vertical alignment ------------------------------------------------
  get subscript(): boolean | undefined {
    const v = this.host.rPr()?.getVal("vertAlign");
    if (v === undefined) return undefined;
    return v === "subscript";
  }
  set subscript(value: boolean | undefined) {
    this.#setVertAlign("subscript", value);
  }

  get superscript(): boolean | undefined {
    const v = this.host.rPr()?.getVal("vertAlign");
    if (v === undefined) return undefined;
    return v === "superscript";
  }
  set superscript(value: boolean | undefined) {
    this.#setVertAlign("superscript", value);
  }

  #setVertAlign(which: "subscript" | "superscript", value: boolean | undefined): void {
    if (value === undefined) {
      this.host.rPr()?.removeChildTag("vertAlign");
      return;
    }
    if (value) {
      this.host.getOrAddRPr().setVal("w:vertAlign", which);
    } else if (this.host.rPr()?.getVal("vertAlign") === which) {
      this.host.rPr()?.removeChildTag("vertAlign");
    }
  }
}
