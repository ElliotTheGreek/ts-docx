/** M6 gate: inline image + core properties. */
import { mkdirSync } from "node:fs"; import { join, dirname } from "node:path"; import { fileURLToPath } from "node:url";
import { Document, Inches } from "../dist/index.js";
const root = join(dirname(fileURLToPath(import.meta.url)), ".."); mkdirSync(join(root,"out"),{recursive:true});
const doc = await Document.open(join(root,"tests","assets","single-paragraph.docx"));
doc.addHeading("Inline image", 2);
doc.addPicture(join(root,"tests","assets","images","png-4x2-300dpi.png"), Inches(2));
const cp = doc.coreProperties; cp.title = "ts-docx M6 Gate"; cp.author = "Elliot Mousseau"; cp.keywords = "docx, image";
const out = join(root,"out","m6-image.docx"); await doc.save(out); console.log("wrote", out);
