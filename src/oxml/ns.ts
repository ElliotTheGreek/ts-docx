/**
 * Namespace registry — port of docx/oxml/ns.py.
 *
 * Prefixes here are the *canonical* ones used when ts-docx creates elements.
 * Parsed documents keep whatever prefixes they were written with; matching is
 * always by namespace URI + local name, never by prefix string.
 */
export const nsmap = {
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  cp: "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
  ct: "http://schemas.openxmlformats.org/package/2006/content-types",
  dc: "http://purl.org/dc/elements/1.1/",
  dcmitype: "http://purl.org/dc/dcmitype/",
  dcterms: "http://purl.org/dc/terms/",
  m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  pr: "http://schemas.openxmlformats.org/package/2006/relationships",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  w14: "http://schemas.microsoft.com/office/word/2010/wordml",
  w15: "http://schemas.microsoft.com/office/word/2012/wordml",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  wps: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
  wpg: "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
  ve: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  xml: "http://www.w3.org/XML/1998/namespace",
  xsi: "http://www.w3.org/2001/XMLSchema-instance",
} as const;

export type NsPrefix = keyof typeof nsmap;

/** A canonical namespace-prefixed tag like "w:sectPr" or "Relationship"
 * (no prefix = no namespace... which never occurs in OOXML; unprefixed tags
 * in .rels / [Content_Types].xml are addressed via their default-ns URI). */
export type NsTag = `${NsPrefix}:${string}`;

export function nsUriOf(prefix: NsPrefix): string {
  return nsmap[prefix];
}

/** Split "w:sectPr" into { nsUri, localName, prefix }. */
export function splitNsTag(tag: NsTag): { nsUri: string; localName: string; prefix: NsPrefix } {
  const c = tag.indexOf(":");
  const prefix = tag.slice(0, c) as NsPrefix;
  const uri = nsmap[prefix];
  if (uri === undefined) throw new Error(`unknown canonical namespace prefix: ${tag}`);
  return { nsUri: uri, localName: tag.slice(c + 1), prefix };
}

/** `nsdecls("w", "r")` → `xmlns:w="…" xmlns:r="…"` (port of ns.py nsdecls). */
export function nsdecls(...prefixes: NsPrefix[]): string {
  return prefixes.map((p) => `xmlns:${p}="${nsmap[p]}"`).join(" ");
}
