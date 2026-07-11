/** Port of docx/opc/spec.py — ISO/IEC 29500 default content-type mappings. */
import { CONTENT_TYPE as CT } from "./constants.js";

/** (extension, content type) pairs eligible for a <Default> entry when
 * [Content_Types].xml is regenerated. */
export const defaultContentTypes: ReadonlyArray<readonly [string, string]> = [
  ["bin", CT.WML_PRINTER_SETTINGS],
  ["bmp", CT.BMP],
  ["emf", CT.X_EMF],
  ["fntdata", CT.X_FONTDATA],
  ["gif", CT.GIF],
  ["jpe", CT.JPEG],
  ["jpeg", CT.JPEG],
  ["jpg", CT.JPEG],
  ["png", CT.PNG],
  ["rels", CT.OPC_RELATIONSHIPS],
  ["tif", CT.TIFF],
  ["tiff", CT.TIFF],
  ["wdp", CT.MS_PHOTO],
  ["wmf", CT.X_WMF],
  ["xml", CT.XML],
];

export const imageContentTypes: Readonly<Record<string, string>> = {
  bmp: CT.BMP,
  emf: CT.X_EMF,
  gif: CT.GIF,
  jpe: CT.JPEG,
  jpeg: CT.JPEG,
  jpg: CT.JPEG,
  png: CT.PNG,
  tif: CT.TIFF,
  tiff: CT.TIFF,
  wdp: CT.MS_PHOTO,
  wmf: CT.X_WMF,
};
