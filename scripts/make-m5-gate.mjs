/** M5 gate: read the style catalog and apply an existing style by name. */
import { mkdirSync } from "node:fs"; import { join, dirname } from "node:path"; import { fileURLToPath } from "node:url";
import { Document } from "../dist/index.js";
const root = join(dirname(fileURLToPath(import.meta.url)), ".."); mkdirSync(join(root,"out"),{recursive:true});
const doc = await Document.open(join(root,"tests","assets","simple-list.docx"));
console.log("styles:", [...doc.styles].map(s => `${s.styleId}(${s.type})`).join(", "));
const lp = doc.addParagraph("A paragraph styled with the List Paragraph style"); lp.style = "List Paragraph";
const n = doc.addParagraph("A paragraph left in the default (Normal) style");
console.log("applied:", lp.style?.name, "| default:", n.style?.name);
const out = join(root,"out","m5-styles.docx"); await doc.save(out); console.log("wrote", out);
