import { describe, expect, it } from "vitest";
import { Document, Pt, Length, WD_ALIGN_PARAGRAPH, WD_UNDERLINE } from "../src/index.js";
import { fixturePath, zipEntries, zipEntriesOf } from "./helpers/zip.js";

const dec = new TextDecoder();
async function docXml(bytes: Uint8Array): Promise<string> {
  return dec.decode((await zipEntries(bytes)).get("word/document.xml")!);
}

describe("M2 — reading character formatting", () => {
  it("reads bold + underline off a real run", async () => {
    const doc = await Document.open(fixturePath("underline.docx"));
    const runs = doc.paragraphs[0]!.runs; // "The " | "Sunset"(b+u) | " Tree"
    expect(runs[0]!.bold).toBe(true);
    expect(runs[0]!.underline).toBeUndefined();
    expect(runs[1]!.bold).toBe(true);
    expect(runs[1]!.underline).toBe(true);
  });

  it("reads never mutate — document.xml unchanged after reading props", async () => {
    const path = fixturePath("word-resume.docx");
    const before = dec.decode((await zipEntriesOf(path)).get("word/document.xml")!);
    const doc = await Document.open(path);
    for (const p of doc.paragraphs) {
      void p.alignment;
      void p.paragraphFormat.spaceBefore;
      void p.paragraphFormat.lineSpacing;
      for (const r of p.runs) {
        void r.bold;
        void r.italic;
        void r.underline;
        void r.font.name;
        void r.font.size;
        void r.font.color.rgb;
        void r.font.color.type;
        void r.font.highlightColor;
      }
    }
    expect(await docXml(await doc.toBuffer())).toBe(before);
  });
});

describe("M2 — writing character formatting", () => {
  it("sets bold/italic as w:b/w:i toggles and round-trips", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const r = doc.paragraphs[0]!.runs[0]!;
    r.bold = true;
    r.italic = true;
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.paragraphs[0]!.runs[0]!.bold).toBe(true);
    expect(reopened.paragraphs[0]!.runs[0]!.italic).toBe(true);
  });

  it("false toggle writes w:val=0 and reads back false", async () => {
    const doc = await Document.open(fixturePath("underline.docx"));
    doc.paragraphs[0]!.runs[0]!.bold = false;
    const xml = await docXml(await doc.toBuffer());
    expect(xml).toContain('<w:b w:val="0"/>');
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.paragraphs[0]!.runs[0]!.bold).toBe(false);
  });

  it("font.size uses half-points (Pt(18) → w:sz 36)", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.paragraphs[0]!.runs[0]!.font.size = Pt(18);
    const xml = await docXml(await doc.toBuffer());
    expect(xml).toContain('<w:sz w:val="36"/>');
    const reopened = await Document.open(await doc.toBuffer());
    expect(Length.pt(reopened.paragraphs[0]!.runs[0]!.font.size!)).toBe(18);
  });

  it("font.color.rgb sets w:color and reports type rgb", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.paragraphs[0]!.runs[0]!.font.color.rgb = "cc0000";
    const xml = await docXml(await doc.toBuffer());
    expect(xml).toContain('<w:color w:val="CC0000"/>');
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.paragraphs[0]!.runs[0]!.font.color.rgb).toBe("CC0000");
    expect(reopened.paragraphs[0]!.runs[0]!.font.color.type).toBe("rgb");
  });

  it("font.name sets ascii + hAnsi", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.paragraphs[0]!.runs[0]!.font.name = "Georgia";
    const xml = await docXml(await doc.toBuffer());
    expect(xml).toContain('<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>');
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.paragraphs[0]!.runs[0]!.font.name).toBe("Georgia");
  });

  it("highlight, strike, caps, superscript round-trip", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const f = doc.paragraphs[0]!.runs[0]!.font;
    f.highlightColor = "yellow";
    f.strike = true;
    f.allCaps = true;
    f.superscript = true;
    const reopened = await Document.open(await doc.toBuffer());
    const g = reopened.paragraphs[0]!.runs[0]!.font;
    expect(g.highlightColor).toBe("yellow");
    expect(g.strike).toBe(true);
    expect(g.allCaps).toBe(true);
    expect(g.superscript).toBe(true);
    expect(g.subscript).toBe(false);
  });

  it("underline accepts a WD_UNDERLINE token", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.paragraphs[0]!.runs[0]!.font.underline = WD_UNDERLINE.DOUBLE;
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.paragraphs[0]!.runs[0]!.font.underline).toBe("double");
  });

  it("emits w:rPr children in schema order regardless of set order", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const f = doc.paragraphs[0]!.runs[0]!.font;
    // set out of schema order: sz, color, bold, rFonts
    f.size = Pt(12);
    f.color.rgb = "112233";
    f.bold = true;
    f.name = "Arial";
    const xml = await docXml(await doc.toBuffer());
    // schema order: rFonts, b, color, sz
    const iRFonts = xml.indexOf("<w:rFonts");
    const iB = xml.indexOf("<w:b/>");
    const iColor = xml.indexOf("<w:color");
    const iSz = xml.indexOf("<w:sz");
    expect(iRFonts).toBeGreaterThan(-1);
    expect(iRFonts).toBeLessThan(iB);
    expect(iB).toBeLessThan(iColor);
    expect(iColor).toBeLessThan(iSz);
  });
});

describe("M2 — paragraph formatting", () => {
  it("alignment sets w:jc and round-trips", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.paragraphs[0]!.alignment = WD_ALIGN_PARAGRAPH.CENTER;
    const xml = await docXml(await doc.toBuffer());
    expect(xml).toContain('<w:jc w:val="center"/>');
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.paragraphs[0]!.alignment).toBe("center");
  });

  it("indents and spacing use twips and round-trip", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    const pf = doc.paragraphs[0]!.paragraphFormat;
    pf.leftIndent = Pt(36); // 0.5" = 720 twips
    pf.spaceBefore = Pt(6); // 120 twips
    pf.firstLineIndent = Pt(-18); // hanging 360 twips
    const xml = await docXml(await doc.toBuffer());
    expect(xml).toContain('w:left="720"');
    expect(xml).toContain('w:before="120"');
    expect(xml).toContain('w:hanging="360"');
    const reopened = await Document.open(await doc.toBuffer());
    const g = reopened.paragraphs[0]!.paragraphFormat;
    expect(Length.pt(g.leftIndent!)).toBeCloseTo(36, 5);
    expect(Length.pt(g.firstLineIndent!)).toBeCloseTo(-18, 5);
  });

  it("line spacing: multiple vs exact height", async () => {
    const doc = await Document.open(fixturePath("single-paragraph.docx"));
    doc.paragraphs[0]!.paragraphFormat.lineSpacing = 1.5;
    let reopened = await Document.open(await doc.toBuffer());
    expect(reopened.paragraphs[0]!.paragraphFormat.lineSpacing).toBeCloseTo(1.5, 5);
    expect(reopened.paragraphs[0]!.paragraphFormat.lineSpacingRule).toBe("onePointFive");

    doc.paragraphs[0]!.paragraphFormat.lineSpacing = Pt(18);
    reopened = await Document.open(await doc.toBuffer());
    expect(Length.pt(reopened.paragraphs[0]!.paragraphFormat.lineSpacing as number)).toBeCloseTo(
      18,
      5,
    );
    expect(reopened.paragraphs[0]!.paragraphFormat.lineSpacingRule).toBe("exactly");
  });
});
