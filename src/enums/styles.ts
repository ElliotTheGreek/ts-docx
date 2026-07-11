/** Style-type enumeration — port of docx/enum/style.py WD_STYLE_TYPE. */
export const WD_STYLE_TYPE = {
  PARAGRAPH: "paragraph",
  CHARACTER: "character",
  TABLE: "table",
  LIST: "numbering",
} as const;
export type WdStyleType = (typeof WD_STYLE_TYPE)[keyof typeof WD_STYLE_TYPE];
