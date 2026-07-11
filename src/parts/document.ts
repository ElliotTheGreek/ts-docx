/** Main document part (word/document.xml) — port of docx/parts/document.py. */
import { XmlPart } from "../opc/package.js";
import { CT_Document } from "../oxml/document.js";
import { Document } from "../document.js";

export class DocumentPart extends XmlPart {
  #document: Document | undefined;

  get document(): Document {
    if (this.#document === undefined) {
      this.#document = new Document(new CT_Document(this.root).el, this);
    }
    return this.#document;
  }
}
