/** WordprocessingML table enumerations — port of docx/enum/table.py. */

/** Table alignment → w:tblPr/w:jc/@w:val. */
export const WD_TABLE_ALIGNMENT = {
  LEFT: "left",
  CENTER: "center",
  RIGHT: "right",
} as const;
export type WdTableAlignment = (typeof WD_TABLE_ALIGNMENT)[keyof typeof WD_TABLE_ALIGNMENT];

/** Cell vertical alignment → w:tcPr/w:vAlign/@w:val. */
export const WD_CELL_VERTICAL_ALIGNMENT = {
  TOP: "top",
  CENTER: "center",
  BOTTOM: "bottom",
  BOTH: "both",
} as const;
export type WdCellVerticalAlignment =
  (typeof WD_CELL_VERTICAL_ALIGNMENT)[keyof typeof WD_CELL_VERTICAL_ALIGNMENT];

/** Table layout (autofit vs fixed) → w:tblPr/w:tblLayout/@w:type. */
export const WD_TABLE_DIRECTION = {
  LTR: "lr",
  RTL: "rl",
} as const;
export type WdTableDirection = (typeof WD_TABLE_DIRECTION)[keyof typeof WD_TABLE_DIRECTION];
