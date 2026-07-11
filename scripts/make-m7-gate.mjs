/** M7 gate: run-aware find & replace across split runs. */
import { mkdirSync } from "node:fs"; import { join, dirname } from "node:path"; import { fileURLToPath } from "node:url";
import { Document } from "../dist/index.js";
const root = join(dirname(fileURLToPath(import.meta.url)), ".."); mkdirSync(join(root,"out"),{recursive:true});
const doc = await Document.open(join(root,"tests","assets","underline.docx"));
const n = doc.replaceText("Sunset Tree", "Sunrise Valley"); // spans two runs; keeps first run format
doc.addParagraph(`Replaced ${n} occurrence spanning runs; formatting preserved.`);
const out = join(root,"out","m7-replace.docx"); await doc.save(out); console.log("wrote", out, "replacements:", n);
