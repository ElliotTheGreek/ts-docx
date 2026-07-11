/**
 * Run-aware find & replace — the headline capability python-docx lacks.
 *
 * Word constantly splits a logical string across many `w:r` runs (rsid /
 * spellcheck boundaries), so a naive per-run or raw-XML regex replace misses
 * matches that straddle runs. This builds a paragraph's logical string from its
 * runs (each run's text includes \t for w:tab and \n for w:br), matches on that
 * string, and rewrites only the runs a match touches — the replacement text
 * inherits the FIRST matched run's formatting (its w:rPr is preserved).
 */
import { Paragraph } from "./text/paragraph.js";

/** Replace occurrences of `search` across `paragraphs`. Returns the count. */
export function replaceInParagraphs(
  paragraphs: Paragraph[],
  search: string,
  replace: string,
  all: boolean,
): number {
  if (search === "") return 0;
  let total = 0;
  for (const para of paragraphs) {
    total += replaceInParagraph(para, search, replace, all);
    if (!all && total > 0) break;
  }
  return total;
}

function replaceInParagraph(para: Paragraph, search: string, replace: string, all: boolean): number {
  const runs = para.runs;
  if (runs.length === 0) return 0;
  const texts = runs.map((r) => r.text);
  const original = [...texts];
  const logical = texts.join("");

  // collect (non-overlapping, left-to-right) match ranges
  const ranges: Array<[number, number]> = [];
  let from = 0;
  for (;;) {
    const i = logical.indexOf(search, from);
    if (i < 0) break;
    ranges.push([i, i + search.length]);
    from = i + search.length;
    if (!all) break;
  }
  if (ranges.length === 0) return 0;

  // cumulative run start offsets in the logical string
  const starts: number[] = [];
  let acc = 0;
  for (const t of texts) {
    starts.push(acc);
    acc += t.length;
  }
  const loc = (g: number): { i: number; local: number } => {
    for (let i = texts.length - 1; i >= 0; i--) {
      if (g >= starts[i]!) return { i, local: g - starts[i]! };
    }
    return { i: 0, local: 0 };
  };

  // apply right-to-left so earlier offsets stay valid
  for (let k = ranges.length - 1; k >= 0; k--) {
    const [s, e] = ranges[k]!;
    const a = loc(s);
    const b = loc(e);
    if (a.i === b.i) {
      texts[a.i] = texts[a.i]!.slice(0, a.local) + replace + texts[a.i]!.slice(b.local);
    } else {
      texts[a.i] = texts[a.i]!.slice(0, a.local) + replace;
      for (let i = a.i + 1; i < b.i; i++) texts[i] = "";
      texts[b.i] = texts[b.i]!.slice(b.local);
    }
  }

  // write back only the runs whose text changed (formatting-preserving)
  for (let i = 0; i < runs.length; i++) {
    if (texts[i] !== original[i]) runs[i]!.text = texts[i]!;
  }
  return ranges.length;
}
