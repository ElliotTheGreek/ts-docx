/**
 * Inline-picture element helpers — port of docx/oxml/shape.py (CT_Inline).
 * Builds the w:drawing/wp:inline/a:graphic/pic:pic tree used for inline images.
 */
import { XmlElement } from "../xml/dom.js";
import { xmlFragment } from "./base.js";
import { nsdecls, nsmap } from "./ns.js";

const PIC_URI = "http://schemas.openxmlformats.org/drawingml/2006/picture";

function escAttr(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/** Build a `w:drawing` inline-picture element referencing image `rId`. */
export function newInlinePicture(
  rId: string,
  cx: number,
  cy: number,
  shapeId: number,
  name: string,
): XmlElement {
  const n = escAttr(name);
  const xml =
    `<w:drawing ${nsdecls("w", "wp", "a", "pic", "r")}>` +
    `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${shapeId}" name="${n}"/>` +
    `<wp:cNvGraphicFramePr>` +
    `<a:graphicFrameLocks noChangeAspect="1"/>` +
    `</wp:cNvGraphicFramePr>` +
    `<a:graphic>` +
    `<a:graphicData uri="${PIC_URI}">` +
    `<pic:pic>` +
    `<pic:nvPicPr>` +
    `<pic:cNvPr id="${shapeId}" name="${n}"/>` +
    `<pic:cNvPicPr/>` +
    `</pic:nvPicPr>` +
    `<pic:blipFill>` +
    `<a:blip r:embed="${rId}"/>` +
    `<a:stretch><a:fillRect/></a:stretch>` +
    `</pic:blipFill>` +
    `<pic:spPr>` +
    `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `</pic:spPr>` +
    `</pic:pic>` +
    `</a:graphicData>` +
    `</a:graphic>` +
    `</wp:inline>` +
    `</w:drawing>`;
  return xmlFragment(xml);
}

/** Next available wp:docPr @id across a part's root element (max + 1). */
export function nextDrawingId(root: XmlElement): number {
  let max = 0;
  for (const dp of root.findAllDeep(nsmap.wp, "docPr")) {
    const v = parseInt(dp.getAttr("id") ?? "0", 10);
    if (Number.isFinite(v) && v > max) max = v;
  }
  return max + 1;
}
