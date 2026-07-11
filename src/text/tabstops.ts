/** TabStops — port of docx/text/tabstops.py. Tab stops live in w:pPr/w:tabs. */
import { XmlElement } from "../xml/dom.js";
import { CT_PPr } from "../oxml/props.js";
import { createElement } from "../oxml/base.js";
import { nsmap } from "../oxml/ns.js";
import { WdTabAlignment, WdTabLeader } from "../enums/text.js";
import { Emu, Length, Twips } from "../util.js";

const W = nsmap.w;

export class TabStop {
  constructor(readonly element: XmlElement) {}

  /** Position from the left margin (EMU, stored as twips). */
  get position(): Emu {
    return Twips(parseInt(this.element.getAttr("w:pos") ?? "0", 10));
  }
  get alignment(): WdTabAlignment {
    return (this.element.getAttr("w:val") as WdTabAlignment) ?? "left";
  }
  get leader(): WdTabLeader {
    return (this.element.getAttr("w:leader") as WdTabLeader) ?? "none";
  }
}

export class TabStops {
  constructor(private readonly pPr: CT_PPr) {}

  #tabs(): XmlElement | null {
    return this.pPr.child("tabs");
  }

  get length(): number {
    return this.#tabs()?.findAll(W, "tab").length ?? 0;
  }

  [Symbol.iterator](): Iterator<TabStop> {
    const tabs = this.#tabs()?.findAll(W, "tab") ?? [];
    return tabs.map((t) => new TabStop(t))[Symbol.iterator]();
  }

  /** Add a tab stop (kept sorted by position, python-docx behavior). */
  add(position: Emu, alignment: WdTabAlignment = "left", leader: WdTabLeader = "none"): TabStop {
    const tabs = this.pPr.getOrAddChild("w:tabs");
    // insert before the first existing tab with a greater position
    const pos = Length.twips(position);
    const tab = tabs.appendChild(createElement("w:tab", tabs));
    tab.setAttr("w:val", alignment);
    tab.setAttr("w:pos", String(pos));
    if (leader !== "none") tab.setAttr("w:leader", leader);
    const existing = tabs.findAll(W, "tab").filter((t) => t !== tab);
    const ref = existing.find((t) => parseInt(t.getAttr("w:pos") ?? "0", 10) > pos);
    if (ref) {
      tabs.removeChild(tab);
      tabs.insertBefore(tab, ref);
    }
    return new TabStop(tab);
  }

  clearAll(): void {
    const tabs = this.#tabs();
    if (tabs) this.pPr.el.removeChild(tabs);
  }
}
