import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { Document, Inches, Length } from "../src/index.js";
import { fixturePath, zipEntries } from "./helpers/zip.js";

const PNG = fixturePath("images/png-4x2-300dpi.png");
const JPG = fixturePath("images/jpeg-7x9-96dpi.jpg");
const pngBytes = new Uint8Array(readFileSync(PNG));

async function mediaEntries(bytes: Uint8Array): Promise<string[]> {
  return [...(await zipEntries(bytes)).keys()].filter((k) => k.includes("word/media/"));
}

describe("M6 — inline images", () => {
  it("addPicture embeds the image and round-trips", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const shape = doc.addPicture(PNG);
    expect(shape.type).toBe("picture");

    const bytes = await doc.toBuffer();
    const media = await mediaEntries(bytes);
    expect(media).toHaveLength(1);
    expect(media[0]).toMatch(/word\/media\/image1\.png$/);

    const reopened = await Document.open(bytes);
    expect(reopened.inlineShapes.length).toBe(1);
    const img = reopened.inlineShapes.get(0).image!;
    expect(img.contentType).toBe("image/png");
    expect(Buffer.compare(Buffer.from(img.blob), Buffer.from(pngBytes))).toBe(0);
  });

  it("native size derives from pixels + dpi; one dimension keeps aspect ratio", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const native = doc.addPicture(PNG); // 4x2 px @ 300dpi
    expect(Length.emu(native.width!)).toBe(12192);
    expect(Length.emu(native.height!)).toBe(6096);

    const scaled = doc.addPicture(PNG, Inches(1));
    expect(Length.inches(scaled.width!)).toBeCloseTo(1, 5);
    // aspect ratio 2:1 preserved
    expect(scaled.width! / scaled.height!).toBeCloseTo(2, 5);
  });

  it("identical images are deduped to one media part", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.addPicture(PNG);
    doc.addPicture(pngBytes); // same bytes
    expect(await mediaEntries(await doc.toBuffer())).toHaveLength(1);
  });

  it("replaceImage swaps the blob, keeps the shape", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const shape = doc.addPicture(PNG);
    const w = shape.width;
    shape.replaceImage(new Uint8Array(readFileSync(JPG)));
    expect(shape.width).toBe(w); // size preserved

    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.inlineShapes.get(0).image!.contentType).toBe("image/jpeg");
  });

  it("reads an existing embedded picture", async () => {
    const doc = await Document.open(fixturePath("tiny-picture.docx"));
    expect(doc.inlineShapes.length).toBeGreaterThan(0);
    const img = doc.inlineShapes.get(0).image;
    if (img) expect(img.contentType).toMatch(/^image\//);
  });
});

describe("M6 — core properties", () => {
  it("reads core properties", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const cp = doc.coreProperties;
    expect(typeof cp.author).toBe("string");
    expect(typeof cp.revision).toBe("number");
  });

  it("writes and round-trips core properties", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const cp = doc.coreProperties;
    cp.title = "ts-docx test";
    cp.author = "Elliot";
    cp.keywords = "docx, port";
    const when = new Date("2026-07-10T12:00:00Z");
    cp.modified = when;

    const cp2 = (await Document.open(await doc.toBuffer())).coreProperties;
    expect(cp2.title).toBe("ts-docx test");
    expect(cp2.author).toBe("Elliot");
    expect(cp2.keywords).toBe("docx, port");
    expect(cp2.modified?.toISOString()).toBe(when.toISOString());
  });
});
