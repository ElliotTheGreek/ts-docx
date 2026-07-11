/** M2 gate: character + paragraph formatting. */
import { mkdirSync } from "node:fs"; import { join, dirname } from "node:path"; import { fileURLToPath } from "node:url";
import { Document, Pt, WD_ALIGN_PARAGRAPH } from "../dist/index.js";
const root = join(dirname(fileURLToPath(import.meta.url)), ".."); mkdirSync(join(root,"out"),{recursive:true});
const doc = await Document.open(join(root,"tests","assets","single-paragraph.docx"));
const p = doc.addParagraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraphFormat.spaceBefore = Pt(12);
const r = p.addRun("Bold red 20pt centered, highlighted");
r.bold = true; r.font.size = Pt(20); r.font.color.rgb = "CC0000"; r.font.highlightColor = "yellow"; r.font.name = "Georgia";
const p2 = doc.addParagraph(); p2.paragraphFormat.leftIndent = Pt(36); p2.paragraphFormat.lineSpacing = 1.5;
const r2 = p2.addRun("Indented, 1.5 line spacing, italic underlined"); r2.italic = true; r2.underline = true;
const out = join(root,"out","m2-formatting.docx"); await doc.save(out); console.log("wrote", out);
