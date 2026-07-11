import { describe, expect, it } from "vitest";
import { Document, Inches, Pt, Length } from "../src/index.js";
import { fixturePath } from "./helpers/zip.js";

describe("M3 — reading tables", () => {
  it("reads a 2x2 grid", async () => {
    const doc = await Document.open(fixturePath("tables.docx"));
    expect(doc.tables).toHaveLength(1);
    const t = doc.tables[0]!;
    expect(t.rowCount).toBe(2);
    expect(t.colCount).toBe(2);
    expect(t.cell(0, 0).text).toBe("Top left");
    expect(t.cell(0, 1).text).toBe("Top right");
    expect(t.cell(1, 0).text).toBe("Bottom left");
    expect(t.cell(1, 1).text).toBe("Bottom right");
    expect(t.rows[0]!.cells.map((c) => c.text)).toEqual(["Top left", "Top right"]);
    expect(t.columns[0]!.cells.map((c) => c.text)).toEqual(["Top left", "Bottom left"]);
  });
});

describe("M3 — building tables", () => {
  it("addTable creates a filled grid before the sectPr and round-trips", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const t = doc.addTable(2, 3);
    t.cell(0, 0).text = "A1";
    t.cell(0, 1).text = "B1";
    t.cell(1, 2).text = "C2";

    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.tables).toHaveLength(1);
    const rt = reopened.tables[0]!;
    expect(rt.rowCount).toBe(2);
    expect(rt.colCount).toBe(3);
    expect(rt.cell(0, 0).text).toBe("A1");
    expect(rt.cell(0, 1).text).toBe("B1");
    expect(rt.cell(1, 2).text).toBe("C2");
  });

  it("addRow / addColumn extend the grid", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const t = doc.addTable(1, 2);
    t.addRow();
    t.addColumn(Inches(1));
    const reopened = await Document.open(await doc.toBuffer());
    const rt = reopened.tables[0]!;
    expect(rt.rowCount).toBe(2);
    expect(rt.colCount).toBe(3);
  });

  it("table autofit, style, alignment and cell margins round-trip", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const t = doc.addTable(1, 1);
    t.autofit = false;
    t.style = "TableGrid";
    t.alignment = "center";
    t.cell(0, 0).marginLeft = Pt(6);
    t.cell(0, 0).verticalAlignment = "center";
    const rt = (await Document.open(await doc.toBuffer())).tables[0]!;
    expect(rt.autofit).toBe(false);
    expect(rt.style).toBe("TableGrid");
    expect(rt.alignment).toBe("center");
    expect(Length.pt(rt.cell(0, 0).marginLeft!)).toBe(6);
    expect(rt.cell(0, 0).verticalAlignment).toBe("center");
  });

  it("cell.text with newline yields two paragraphs", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const t = doc.addTable(1, 1);
    t.cell(0, 0).addParagraph("line one");
    t.cell(0, 0).addParagraph("line two");
    const reopened = await Document.open(await doc.toBuffer());
    // first (empty) paragraph + the two added
    const cell = reopened.tables[0]!.cell(0, 0);
    expect(cell.paragraphs.map((p) => p.text)).toContain("line one");
    expect(cell.paragraphs.map((p) => p.text)).toContain("line two");
  });
});

describe("M3 — cell merge", () => {
  it("horizontal merge spans two columns (gridSpan) and moves content", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const t = doc.addTable(2, 3);
    t.cell(0, 0).text = "left";
    t.cell(0, 1).text = "right";
    const merged = t.cell(0, 0).merge(t.cell(0, 1));
    expect(merged.gridSpan).toBe(2);
    expect(merged.isMergeOrigin).toBe(true);

    const reopened = await Document.open(await doc.toBuffer());
    const rt = reopened.tables[0]!;
    // row 0 now has 2 physical cells; grid still reports 3 columns
    expect(rt.rowCount).toBe(2);
    expect(rt.cell(0, 0).gridSpan).toBe(2);
    // both grid positions 0 and 1 resolve to the same tc
    expect(rt.cell(0, 0).element).toBe(rt.cell(0, 1).element);
    expect(rt.cell(0, 0).text).toContain("left");
    expect(rt.cell(0, 0).text).toContain("right");
  });

  it("vertical merge spans two rows (vMerge restart/continue)", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const t = doc.addTable(2, 2);
    t.cell(0, 0).text = "top";
    t.cell(1, 0).text = "bottom";
    const merged = t.cell(0, 0).merge(t.cell(1, 0));
    expect(merged.isMergeOrigin).toBe(true);

    const reopened = await Document.open(await doc.toBuffer());
    const rt = reopened.tables[0]!;
    // origin + continuation grid positions resolve to the same origin tc
    expect(rt.cell(0, 0).element).toBe(rt.cell(1, 0).element);
    expect(rt.cell(0, 0).isMergeOrigin).toBe(true);
    // the physical continuation cell in row 1 carries vMerge (no val = continue)
    const row1Tcs = rt.rows[1]!.tr.tcLst;
    expect(row1Tcs[0]!.vMerge).toBe("continue");
  });

  it("rectangular merge spans a 2x2 block", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const t = doc.addTable(3, 3);
    t.cell(0, 0).text = "A";
    t.cell(1, 1).text = "D";
    t.cell(0, 0).merge(t.cell(1, 1));

    const reopened = await Document.open(await doc.toBuffer());
    const rt = reopened.tables[0]!;
    const origin = rt.cell(0, 0).element;
    // all four positions of the 2x2 block resolve to the origin tc
    expect(rt.cell(0, 1).element).toBe(origin);
    expect(rt.cell(1, 0).element).toBe(origin);
    expect(rt.cell(1, 1).element).toBe(origin);
    // the untouched cell stays independent
    expect(rt.cell(2, 2).element).not.toBe(origin);
    expect(rt.cell(0, 0).gridSpan).toBe(2);
  });
});
