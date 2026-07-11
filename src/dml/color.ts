/**
 * ColorFormat — port of docx/text/font.py ColorFormat (the w:rPr/w:color half).
 * Reads are non-mutating; writes materialize w:color. Color is either an
 * explicit RGB hex (@w:val) or a theme color (@w:themeColor).
 */
import { XmlElement } from "../xml/dom.js";
import type { CT_RPr } from "../oxml/props.js";

export type ColorType = "rgb" | "theme" | "auto" | undefined;

/** Lazy provider of the owning w:rPr (created only on write). */
export interface RPrProvider {
  get(): CT_RPr | null;
  getOrAdd(): CT_RPr;
}

export class ColorFormat {
  constructor(private readonly host: RPrProvider) {}

  #color(): XmlElement | null {
    return this.host.get()?.child("color") ?? null;
  }

  /** "rgb" (explicit hex), "theme", "auto", or undefined (inherited). */
  get type(): ColorType {
    const c = this.#color();
    if (c === null) return undefined;
    if (c.getAttr("w:themeColor") !== null) return "theme";
    const val = c.getAttr("w:val");
    if (val === "auto") return "auto";
    return val === null ? undefined : "rgb";
  }

  /** 6-hex RGB string, or undefined when not an explicit RGB color. */
  get rgb(): string | undefined {
    const val = this.#color()?.getAttr("w:val") ?? undefined;
    if (val === undefined || val === "auto") return undefined;
    return val.toUpperCase();
  }
  set rgb(value: string | undefined) {
    if (value === undefined) {
      this.host.get()?.removeChildTag("color");
      return;
    }
    const c = this.host.getOrAdd().getOrAddChild("w:color");
    c.removeAttr("w:themeColor");
    c.setAttr("w:val", value.toUpperCase());
  }

  /** Theme-color token (w:themeColor), or undefined. */
  get themeColor(): string | undefined {
    return this.#color()?.getAttr("w:themeColor") ?? undefined;
  }
  set themeColor(value: string | undefined) {
    if (value === undefined) {
      this.#color()?.removeAttr("w:themeColor");
      return;
    }
    const c = this.host.getOrAdd().getOrAddChild("w:color");
    if (c.getAttr("w:val") === null) c.setAttr("w:val", "auto");
    c.setAttr("w:themeColor", value);
  }
}
