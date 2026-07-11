/** M1 gate: formatting-preserving run edit + append heading/paragraph/page break.
 * Run: npm run build && node scripts/make-m1-gate.mjs → open out/m1-text.docx in Word. */
import { mkdirSync } from "node:fs";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Document } from "../dist/index.js";
const root = join(dirname(fileURLToPath(import.meta.url)), "..");
mkdirSync(join(root, "out"), { recursive: true });
const doc = await Document.open(join(root, "tests", "assets", "underline.docx"));
doc.paragraphs[0].runs[1].text = "Sunrise";           // in-place run edit (keeps bold+underline)
doc.addHeading("ts-docx M1 Gate", 1);
doc.addParagraph("A body paragraph appended before the section break.");
doc.addPageBreak();
doc.addParagraph("This paragraph is on page 2.");
const out = join(root, "out", "m1-text.docx");
await doc.save(out);
console.log("wrote", out);
