import { describe, expect, it } from "vitest";
import { Document } from "../src/index.js";
import { fixturePath, zipEntries, zipEntriesOf } from "./helpers/zip.js";

const dec = new TextDecoder();

describe("M7 — run-aware find & replace", () => {
  it("replaces a phrase that spans two runs, keeping the first run's format", async () => {
    // underline.docx runs: "The " (b) | "Sunset" (b+u) | " Tree" (b)
    const doc = await Document.open(fixturePath("underline.docx"));
    const n = doc.replaceText("Sunset Tree", "Sunrise Valley");
    expect(n).toBe(1);
    expect(doc.paragraphs[0]!.text).toBe("The Sunrise Valley");

    const reopened = await Document.open(await doc.toBuffer());
    const runs = reopened.paragraphs[0]!.runs;
    const carrier = runs.find((r) => r.text.includes("Sunrise Valley"))!;
    // replacement inherited the matched (Sunset) run's bold + underline
    expect(carrier.bold).toBe(true);
    expect(carrier.underline).toBe(true);
  });

  it("replaces text within a single run", async () => {
    const doc = await Document.open(fixturePath("underline.docx"));
    expect(doc.replaceText("Sunset", "Sunrise")).toBe(1);
    expect(doc.paragraphs[0]!.text).toBe("The Sunrise Tree");
  });

  it("replaces a phrase spanning the first two runs", async () => {
    const doc = await Document.open(fixturePath("underline.docx"));
    expect(doc.replaceText("The Sunset", "A Sunset")).toBe(1);
    expect(doc.paragraphs[0]!.text).toBe("A Sunset Tree");
  });

  it("replaces all occurrences by default and reports the count", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.paragraphs[0]!.text = "foo bar foo baz foo";
    expect(doc.replaceText("foo", "X")).toBe(3);
    expect(doc.paragraphs[0]!.text).toBe("X bar X baz X");
  });

  it("all:false replaces only the first occurrence", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.paragraphs[0]!.text = "foo foo foo";
    expect(doc.replaceText("foo", "X", { all: false })).toBe(1);
    expect(doc.paragraphs[0]!.text).toBe("X foo foo");
  });

  it("replaces text inside table cells", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const t = doc.addTable(1, 1);
    t.cell(0, 0).text = "hello world";
    expect(doc.replaceText("world", "docx")).toBe(1);
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.tables[0]!.cell(0, 0).text).toBe("hello docx");
  });
});

describe("M7 — tracked changes & comments preservation", () => {
  it("a document with comments round-trips byte-identically (no edits)", async () => {
    const path = fixturePath("comments.docx");
    const original = await zipEntriesOf(path);
    const doc = await Document.open(path);
    const saved = await zipEntries(await doc.toBuffer());
    for (const [name, bytes] of original) {
      expect(
        Buffer.compare(Buffer.from(saved.get(name)!), Buffer.from(bytes)),
        `${name} changed`,
      ).toBe(0);
    }
  });

  it("editing text preserves surrounding comment markup", async () => {
    const path = fixturePath("comments.docx");
    const before = dec.decode((await zipEntriesOf(path)).get("word/document.xml")!);
    // count comment anchors before
    const commentMarkers = (before.match(/w:commentRangeStart|w:commentReference/g) || []).length;
    expect(commentMarkers).toBeGreaterThan(0);

    const doc = await Document.open(path);
    // append a paragraph (a real edit) then confirm comment markup survives
    doc.addParagraph("appended");
    const after = dec.decode((await zipEntries(await doc.toBuffer())).get("word/document.xml")!);
    const afterMarkers = (after.match(/w:commentRangeStart|w:commentReference/g) || []).length;
    expect(afterMarkers).toBe(commentMarkers);
    expect(after).toContain("appended");
  });
});
