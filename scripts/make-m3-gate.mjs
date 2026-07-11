/** M3 gate: build a table, merge cells. */
import { mkdirSync } from "node:fs"; import { join, dirname } from "node:path"; import { fileURLToPath } from "node:url";
import { Document, WD_CELL_VERTICAL_ALIGNMENT } from "../dist/index.js";
const root = join(dirname(fileURLToPath(import.meta.url)), ".."); mkdirSync(join(root,"out"),{recursive:true});
const doc = await Document.open(join(root,"tests","assets","single-paragraph.docx"));
doc.addHeading("Quarterly Table", 2);
const t = doc.addTable(3, 3); t.style = "TableGrid";
t.cell(0,0).text = "Header spanning all three columns";
t.cell(0,0).merge(t.cell(0,2));                 // horizontal merge
t.cell(1,0).text = "Merged down"; t.cell(1,0).merge(t.cell(2,0)); // vertical merge
t.cell(1,1).text = "B2"; t.cell(1,2).text = "C2"; t.cell(2,1).text = "B3"; t.cell(2,2).text = "C3";
t.cell(1,1).verticalAlignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER;
const out = join(root,"out","m3-tables.docx"); await doc.save(out); console.log("wrote", out);
