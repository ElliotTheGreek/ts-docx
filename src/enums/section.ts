/** WordprocessingML section enumerations — port of docx/enum/section.py. */

/** Page orientation → w:sectPr/w:pgSz/@w:orient. */
export const WD_ORIENT = {
  PORTRAIT: "portrait",
  LANDSCAPE: "landscape",
} as const;
export type WdOrient = (typeof WD_ORIENT)[keyof typeof WD_ORIENT];

/** Section start type → w:sectPr/w:type/@w:val. */
export const WD_SECTION = {
  CONTINUOUS: "continuous",
  NEW_COLUMN: "nextColumn",
  NEW_PAGE: "nextPage",
  EVEN_PAGE: "evenPage",
  ODD_PAGE: "oddPage",
} as const;
export type WdSectionStart = (typeof WD_SECTION)[keyof typeof WD_SECTION];

/** Header/footer definition kind (w:type on w:headerReference/w:footerReference). */
export const WD_HEADER_FOOTER = {
  PRIMARY: "default",
  FIRST_PAGE: "first",
  EVEN_PAGE: "even",
} as const;
export type WdHeaderFooterType = (typeof WD_HEADER_FOOTER)[keyof typeof WD_HEADER_FOOTER];
