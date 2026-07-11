/** Header/footer parts — port of docx/parts/hdrftr.py. */
import { OpcPackage, XmlPart } from "../opc/package.js";
import { CONTENT_TYPE as CT } from "../opc/constants.js";
import { nsdecls } from "../oxml/ns.js";

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

function blankXml(root: "hdr" | "ftr"): Uint8Array {
  // Empty container: the first addParagraph/unlink populates it, so no spurious
  // leading empty paragraph appears before authored content.
  return new TextEncoder().encode(`${XML_DECL}<w:${root} ${nsdecls("w", "r")}/>`);
}

export class HeaderPart extends XmlPart {
  static createNew(pkg: OpcPackage): HeaderPart {
    const partname = pkg.nextPartname("/word/header{n}.xml");
    const part = new HeaderPart(partname, CT.WML_HEADER, pkg, blankXml("hdr"));
    pkg.markStructureDirty();
    return part;
  }
}

export class FooterPart extends XmlPart {
  static createNew(pkg: OpcPackage): FooterPart {
    const partname = pkg.nextPartname("/word/footer{n}.xml");
    const part = new FooterPart(partname, CT.WML_FOOTER, pkg, blankXml("ftr"));
    pkg.markStructureDirty();
    return part;
  }
}
