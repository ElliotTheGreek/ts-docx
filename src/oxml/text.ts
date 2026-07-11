/**
 * WordprocessingML text element wrappers — port of docx/oxml/text/{paragraph,run}.py.
 *
 * Setter semantics verified against python-docx:
 *   - run text set: clears run content (w:rPr preserved), re-appends w:t/w:tab/
 *     w:br segments; `xml:space="preserve"` set when the text has leading/
 *     trailing whitespace (CT_Text). Fast path: a run holding a single w:t and
 *     break-free text edits that w:t IN PLACE, so only that w:t changes (the
 *     README's fidelity promise, matching ts-pptx's run.text).
 *   - paragraph text set: clears run-level content (w:pPr preserved), adds one
 *     run carrying the text (\t → w:tab, \n/\r → w:br).
 */
import { XmlElement } from "../xml/dom.js";
import { OxmlWrapper } from "./base.js";
import { NsTag, nsmap } from "./ns.js";

const W = nsmap.w;

/** Run-level content children of w:p (successors of w:pPr). */
export const PPR_SUCCESSORS: readonly NsTag[] = [
  "w:r",
  "w:hyperlink",
  "w:fldSimple",
  "w:smartTag",
  "w:ins",
  "w:del",
  "w:bookmarkStart",
  "w:bookmarkEnd",
  "w:proofErr",
  "w:sdt",
] as const;

/** Content children of w:r (successors of w:rPr). */
export const RPR_SUCCESSORS: readonly NsTag[] = [
  "w:t",
  "w:br",
  "w:tab",
  "w:cr",
  "w:drawing",
  "w:instrText",
  "w:noBreakHyphen",
  "w:softHyphen",
  "w:sym",
  "w:fldChar",
  "w:ptab",
] as const;

/** Set a w:t element's text, adding/removing xml:space="preserve" per the
 * python-docx rule (preserve when leading/trailing whitespace is significant). */
function setPreservingText(t: XmlElement, value: string): void {
  t.setText(value);
  if (value.trim().length !== value.length) t.setAttr("xml:space", "preserve");
  else t.removeAttr("xml:space");
}

/** `w:t` element. */
export class CT_Text extends OxmlWrapper {
  get text(): string {
    return this.el.text;
  }
  set(value: string): void {
    setPreservingText(this.el, value);
  }
}

/** `w:r` element. */
export class CT_R extends OxmlWrapper {
  get rPr(): XmlElement | null {
    return this.zeroOrOne("w:rPr");
  }

  getOrAddRPr(): XmlElement {
    return this.getOrAdd("w:rPr", RPR_SUCCESSORS);
  }

  /** Content children in document order (everything but w:rPr). */
  get contentChildren(): XmlElement[] {
    return this.el.childElements.filter((c) => !(c.nsUri === W && c.localName === "rPr"));
  }

  /** Concatenated text: w:t → text, w:tab → "\t", w:br/w:cr → "\n". */
  get text(): string {
    let out = "";
    for (const c of this.contentChildren) {
      if (c.nsUri !== W) continue;
      const ln = c.localName;
      if (ln === "t") out += c.text;
      else if (ln === "tab") out += "\t";
      else if (ln === "br" || ln === "cr") out += "\n";
    }
    return out;
  }

  /** THE formatting-preserving setter — w:rPr untouched. */
  setText(value: string): void {
    const content = this.contentChildren;
    if (
      !/[\t\r\n]/.test(value) &&
      content.length === 1 &&
      content[0]!.nsUri === W &&
      content[0]!.localName === "t"
    ) {
      // fast path: only the existing w:t changes
      setPreservingText(content[0]!, value);
      return;
    }
    this.clearContent();
    this.appendText(value);
  }

  /** Remove run content (w:t/w:tab/w:br/...); w:rPr survives. */
  clearContent(): void {
    for (const c of this.contentChildren) this.el.removeChild(c);
  }

  addT(text: string): XmlElement {
    const t = this.addChild("w:t");
    setPreservingText(t, text);
    return t;
  }

  addTab(): XmlElement {
    return this.addChild("w:tab");
  }

  /** w:br; `type` sets w:type (e.g. "page") when given. */
  addBr(type?: string): XmlElement {
    const br = this.addChild("w:br");
    if (type) br.setAttr("w:type", type);
    return br;
  }

  addCr(): XmlElement {
    return this.addChild("w:cr");
  }

  /** Append text as run content: \t → w:tab, \r/\n → w:br, else buffered w:t. */
  appendText(text: string): void {
    let buf = "";
    const flush = (): void => {
      if (buf) {
        this.addT(buf);
        buf = "";
      }
    };
    for (const ch of text) {
      if (ch === "\t") {
        flush();
        this.addTab();
      } else if (ch === "\r" || ch === "\n") {
        flush();
        this.addBr();
      } else {
        buf += ch;
      }
    }
    flush();
  }
}

/** `w:p` element. */
export class CT_P extends OxmlWrapper {
  get pPr(): XmlElement | null {
    return this.zeroOrOne("w:pPr");
  }

  getOrAddPPr(): XmlElement {
    return this.getOrAdd("w:pPr", PPR_SUCCESSORS);
  }

  /** Direct w:r children (classic python-docx Paragraph.runs). */
  get rLst(): CT_R[] {
    return this.zeroOrMore("w:r").map((e) => new CT_R(e));
  }

  /** Concatenated run text (each run yields its own \t/\n). */
  get text(): string {
    let out = "";
    for (const r of this.rLst) out += r.text;
    return out;
  }

  /** Append a new empty w:r (before w:sectPr-less end). */
  addR(): CT_R {
    return new CT_R(this.addChild("w:r"));
  }

  /** Remove run-level content (runs/hyperlinks/...); w:pPr survives. */
  clearContent(): void {
    for (const c of this.el.childElements) {
      if (c.nsUri === W && c.localName === "pPr") continue;
      this.el.removeChild(c);
    }
  }

  /** The style id from w:pPr/w:pStyle, or undefined. */
  get styleVal(): string | undefined {
    return this.pPr?.find(W, "pStyle")?.getAttr("w:val") ?? undefined;
  }
}
