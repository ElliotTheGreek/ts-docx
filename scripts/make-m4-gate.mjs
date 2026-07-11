/** M4 gate: landscape section with header + footer. */
import { mkdirSync } from "node:fs"; import { join, dirname } from "node:path"; import { fileURLToPath } from "node:url";
import { Document, WD_ORIENT } from "../dist/index.js";
const root = join(dirname(fileURLToPath(import.meta.url)), ".."); mkdirSync(join(root,"out"),{recursive:true});
const doc = await Document.open(join(root,"tests","assets","single-paragraph.docx"));
const s = doc.sections.get(0);
const w = s.pageWidth, h = s.pageHeight; s.orientation = WD_ORIENT.LANDSCAPE; s.pageWidth = h; s.pageHeight = w;
s.header.addParagraph("ts-docx — confidential header");
s.footer.addParagraph("Page footer added by ts-docx");
doc.addParagraph("This section is landscape with a header and footer.");
const out = join(root,"out","m4-sections.docx"); await doc.save(out); console.log("wrote", out);
