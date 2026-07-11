import { describe, expect, it } from "vitest";
import { Document } from "../src/index.js";
import { fixturePath, zipEntries, zipEntriesOf } from "./helpers/zip.js";

const dec = new TextDecoder();
async function docXml(bytes: Uint8Array): Promise<string> {
  return dec.decode((await zipEntries(bytes)).get("word/document.xml")!);
}

describe("M1 — read paragraphs & runs", () => {
  it("reads paragraph text and split runs", async () => {
    const doc = await Document.open(fixturePath("underline.docx"));
    expect(doc.paragraphs).toHaveLength(1);
    expect(doc.paragraphs[0]!.text).toBe("The Sunset Tree");
    const runs = doc.paragraphs[0]!.runs;
    expect(runs.map((r) => r.text)).toEqual(["The ", "Sunset", " Tree"]);
  });

  it("reads body block order for a real Word document", async () => {
    const doc = await Document.open(fixturePath("word-resume.docx"));
    expect(doc.paragraphs.length).toBeGreaterThan(3);
    expect(doc.paragraphs[0]!.text.length).toBeGreaterThan(0);
  });
});

describe("M1 — formatting-preserving run edit", () => {
  it("edits only the run's w:t; rPr and every other part untouched", async () => {
    const path = fixturePath("underline.docx");
    const before = await zipEntriesOf(path);
    const beforeXml = dec.decode(before.get("word/document.xml")!);

    const doc = await Document.open(path);
    doc.paragraphs[0]!.runs[1]!.text = "Sunrise"; // "Sunset" → "Sunrise"
    const out = await doc.toBuffer();
    const afterXml = await docXml(out);

    // exact fidelity: document.xml differs ONLY at that one w:t
    expect(afterXml).toBe(beforeXml.replace("<w:t>Sunset</w:t>", "<w:t>Sunrise</w:t>"));
    // the underlined run's rPr survives verbatim
    expect(afterXml).toContain('<w:rPr><w:b/><w:u w:val="single"/></w:rPr><w:t>Sunrise</w:t>');

    // every OTHER package entry is byte-identical
    const after = await zipEntries(out);
    for (const [name, bytes] of before) {
      if (name === "word/document.xml") continue;
      expect(Buffer.compare(Buffer.from(after.get(name)!), Buffer.from(bytes))).toBe(0);
    }

    // reopen round-trips the new text
    const reopened = await Document.open(out);
    expect(reopened.paragraphs[0]!.text).toBe("The Sunrise Tree");
  });

  it("adds xml:space=preserve when whitespace is significant, removes it otherwise", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.paragraphs[0]!.runs[0]!.text = "  spaced  ";
    let xml = await docXml(await doc.toBuffer());
    expect(xml).toContain('<w:t xml:space="preserve">  spaced  </w:t>');

    doc.paragraphs[0]!.runs[0]!.text = "trimmed";
    xml = await docXml(await doc.toBuffer());
    expect(xml).toContain("<w:t>trimmed</w:t>");
    expect(xml).not.toContain("xml:space");

    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.paragraphs[0]!.text).toBe("trimmed");
  });

  it("expands \\t → w:tab and \\n → w:br inside a run", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.paragraphs[0]!.runs[0]!.text = "a\tb\nc";
    const xml = await docXml(await doc.toBuffer());
    expect(xml).toContain("<w:tab/>");
    expect(xml).toContain("<w:br/>");
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.paragraphs[0]!.text).toBe("a\tb\nc");
  });
});

describe("M1 — paragraph & document editing", () => {
  it("paragraph.text replaces runs but keeps w:pPr", async () => {
    const doc = await Document.open(fixturePath("underline.docx"));
    doc.paragraphs[0]!.text = "Replaced";
    const xml = await docXml(await doc.toBuffer());
    expect(xml).toContain("<w:pPr><w:rPr><w:b/></w:rPr></w:pPr>"); // pPr survives
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.paragraphs[0]!.runs).toHaveLength(1);
    expect(reopened.paragraphs[0]!.text).toBe("Replaced");
  });

  it("addParagraph inserts before the body w:sectPr", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.addParagraph("Appended body text");
    const xml = await docXml(await doc.toBuffer());
    expect(xml.indexOf("Appended body text")).toBeLessThan(xml.indexOf("<w:sectPr"));
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.paragraphs).toHaveLength(2);
    expect(reopened.paragraphs[1]!.text).toBe("Appended body text");
  });

  it("addHeading applies the heading style id", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const h = doc.addHeading("A Heading", 2);
    expect(h.styleId).toBe("Heading2");
    const reopened = await Document.open(await doc.toBuffer());
    const last = reopened.paragraphs.at(-1)!;
    expect(last.text).toBe("A Heading");
    expect(last.styleId).toBe("Heading2");
  });

  it("addPageBreak emits a page-break run", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.addPageBreak();
    const xml = await docXml(await doc.toBuffer());
    expect(xml).toContain('<w:br w:type="page"/>');
  });

  it("insertParagraphBefore places a paragraph ahead of the target", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.paragraphs[0]!.insertParagraphBefore("Intro line");
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.paragraphs.map((p) => p.text)).toEqual([
      "Intro line",
      "Walking on imported air",
    ]);
  });
});
