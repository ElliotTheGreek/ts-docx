import { describe, expect, it } from "vitest";
import { Document } from "../src/index.js";
import { fixturePath, zipEntries, zipEntriesOf } from "./helpers/zip.js";

const dec = new TextDecoder();

describe("M5 — styles collection", () => {
  it("reads styles by id and name", async () => {
    const doc = await Document.open(fixturePath("simple-list.docx"));
    expect(doc.styles.length).toBeGreaterThan(3);

    const normal = doc.styles.getByName("Normal");
    expect(normal).toBeDefined();
    expect(normal!.type).toBe("paragraph");
    expect(normal!.isDefault).toBe(true);

    const lp = doc.styles.getById("ListParagraph");
    expect(lp).toBeDefined();
    expect(lp!.name).toBe("List Paragraph");
    expect(lp!.type).toBe("paragraph");
    // ListParagraph is based on Normal
    expect(lp!.baseStyle?.styleId).toBe("Normal");
  });

  it("default paragraph style resolves", async () => {
    const doc = await Document.open(fixturePath("simple-list.docx"));
    expect(doc.styles.defaultFor("paragraph")?.styleId).toBe("Normal");
  });

  it("reading styles never mutates styles.xml", async () => {
    const path = fixturePath("simple-list.docx");
    const before = dec.decode((await zipEntriesOf(path)).get("word/styles.xml")!);
    const doc = await Document.open(path);
    for (const s of doc.styles) {
      void s.name;
      void s.baseStyle;
      void s.font.bold;
      void s.font.size;
      void s.paragraphFormat.alignment;
    }
    const after = dec.decode((await zipEntries(await doc.toBuffer())).get("word/styles.xml")!);
    expect(after).toBe(before);
  });
});

describe("M5 — paragraph style resolution & lists", () => {
  it("resolves a paragraph's applied style", async () => {
    const doc = await Document.open(fixturePath("simple-list.docx"));
    const listPara = doc.paragraphs.find((p) => p.styleId === "ListParagraph");
    expect(listPara).toBeDefined();
    expect(listPara!.style?.name).toBe("List Paragraph");
  });

  it("reads list numId and level", async () => {
    const doc = await Document.open(fixturePath("simple-list.docx"));
    const listPara = doc.paragraphs.find((p) => p.numId !== undefined);
    expect(listPara).toBeDefined();
    expect(listPara!.numId).toBe(1);
    expect(listPara!.listLevel).toBe(0);
    // the numbering part round-trips
    expect((await zipEntries(await doc.toBuffer())).has("word/numbering.xml")).toBe(true);
  });
});

describe("M5 — applying styles", () => {
  it("applies a style by name (resolves to its id) and round-trips", async () => {
    const doc = await Document.open(fixturePath("simple-list.docx"));
    const p = doc.addParagraph("styled");
    p.style = "List Paragraph";
    expect(p.styleId).toBe("ListParagraph");

    const reopened = await Document.open(await doc.toBuffer());
    const last = reopened.paragraphs.at(-1)!;
    expect(last.text).toBe("styled");
    expect(last.styleId).toBe("ListParagraph");
    expect(last.style?.name).toBe("List Paragraph");
  });

  it("applies a Style object", async () => {
    const doc = await Document.open(fixturePath("simple-list.docx"));
    const normal = doc.styles.getByName("Normal")!;
    const p = doc.addParagraph("plain");
    p.style = normal;
    expect(p.styleId).toBe("Normal");
  });
});
