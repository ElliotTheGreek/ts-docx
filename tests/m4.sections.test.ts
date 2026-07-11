import { describe, expect, it } from "vitest";
import { Document, Inches, Length, WD_ORIENT, WD_SECTION } from "../src/index.js";
import { fixturePath, zipEntries, zipEntriesOf } from "./helpers/zip.js";

const dec = new TextDecoder();
async function entries(bytes: Uint8Array): Promise<Map<string, string>> {
  const raw = await zipEntries(bytes);
  const out = new Map<string, string>();
  for (const [k, v] of raw) if (/\.(xml|rels)$/i.test(k)) out.set(k, dec.decode(v));
  return out;
}

describe("M4 — reading sections", () => {
  it("reads page size and margins of the body section", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    expect(doc.sections.length).toBe(1);
    const s = doc.sections.get(0);
    expect(Length.twips(s.pageWidth!)).toBe(11906); // A4 width
    expect(Length.twips(s.pageHeight!)).toBe(16838);
    expect(Length.inches(s.leftMargin!)).toBeCloseTo(1, 5); // 1440 twips
    expect(s.orientation).toBe("portrait");
    expect(s.startType).toBe("nextPage");
  });

  it("reads never mutate — no header part created by reading", async () => {
    const path = fixturePath("single-paragraph.docx");
    const before = dec.decode((await zipEntriesOf(path)).get("word/document.xml")!);
    const doc = await Document.open(path);
    const s = doc.sections.get(0);
    expect(s.header.isLinkedToPrevious).toBe(true);
    expect(s.header.paragraphs).toEqual([]);
    expect(s.footer.isLinkedToPrevious).toBe(true);
    const out = await entries(await doc.toBuffer());
    expect(out.get("word/document.xml")).toBe(before);
    expect(out.has("word/header1.xml")).toBe(false);
  });
});

describe("M4 — writing section geometry", () => {
  it("landscape orientation + swapped dimensions round-trip", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const s = doc.sections.get(0);
    const w = s.pageWidth!;
    const h = s.pageHeight!;
    s.orientation = WD_ORIENT.LANDSCAPE;
    s.pageWidth = h;
    s.pageHeight = w;
    s.leftMargin = Inches(0.5);

    const rs = (await Document.open(await doc.toBuffer())).sections.get(0);
    expect(rs.orientation).toBe("landscape");
    expect(rs.pageWidth).toBe(h);
    expect(rs.pageHeight).toBe(w);
    expect(Length.inches(rs.leftMargin!)).toBeCloseTo(0.5, 5);
  });

  it("addSection creates a second section", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.addSection(WD_SECTION.NEW_PAGE);
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.sections.length).toBe(2);
  });
});

describe("M4 — headers & footers", () => {
  it("adding a header creates the part, content-type, and relationship", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.sections.get(0).header.addParagraph("Confidential");
    const bytes = await doc.toBuffer();
    const out = await entries(bytes);

    // new part present
    expect(out.has("word/header1.xml")).toBe(true);
    expect(out.get("word/header1.xml")).toContain("Confidential");
    // content type Override registered
    expect(out.get("[Content_Types].xml")).toContain("wordprocessingml.header+xml");
    // relationship from document part
    expect(out.get("word/_rels/document.xml.rels")).toContain("header1.xml");
    // reference in the sectPr
    expect(out.get("word/document.xml")).toContain("w:headerReference");

    // round-trips
    const s = (await Document.open(bytes)).sections.get(0);
    expect(s.header.isLinkedToPrevious).toBe(false);
    expect(s.header.paragraphs[0]!.text).toBe("Confidential");
  });

  it("adding a footer round-trips its text", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.sections.get(0).footer.addParagraph("Page footer");
    const s = (await Document.open(await doc.toBuffer())).sections.get(0);
    expect(s.footer.isLinkedToPrevious).toBe(false);
    expect(s.footer.paragraphs[0]!.text).toBe("Page footer");
  });

  it("relinking to previous removes the header reference", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const s = doc.sections.get(0);
    s.header.addParagraph("temp");
    expect(s.header.isLinkedToPrevious).toBe(false);
    s.header.isLinkedToPrevious = true;
    const xml = dec.decode((await zipEntries(await doc.toBuffer())).get("word/document.xml")!);
    expect(xml).not.toContain("w:headerReference");
  });
});
