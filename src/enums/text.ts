/** WordprocessingML text enumerations — port of docx/enum/text.py. */

/** Paragraph alignment → w:jc/@w:val. */
export const WD_ALIGN_PARAGRAPH = {
  LEFT: "left",
  CENTER: "center",
  RIGHT: "right",
  JUSTIFY: "both",
  DISTRIBUTE: "distribute",
  JUSTIFY_MED: "mediumKashida",
  JUSTIFY_HI: "highKashida",
  JUSTIFY_LOW: "lowKashida",
  THAI_JUSTIFY: "thaiDistribute",
} as const;
export type WdAlignParagraph = (typeof WD_ALIGN_PARAGRAPH)[keyof typeof WD_ALIGN_PARAGRAPH];

/** Underline style → w:u/@w:val (subset; any ST_Underline token is accepted). */
export const WD_UNDERLINE = {
  NONE: "none",
  SINGLE: "single",
  WORDS: "words",
  DOUBLE: "double",
  DOTTED: "dotted",
  THICK: "thick",
  DASH: "dash",
  WAVY: "wave",
} as const;
export type WdUnderline = (typeof WD_UNDERLINE)[keyof typeof WD_UNDERLINE];

/** Highlight color → w:highlight/@w:val. */
export const WD_COLOR_INDEX = {
  AUTO: "default",
  BLACK: "black",
  BLUE: "blue",
  BRIGHT_GREEN: "green",
  DARK_BLUE: "darkBlue",
  DARK_RED: "darkRed",
  DARK_YELLOW: "darkYellow",
  GRAY_25: "lightGray",
  GRAY_50: "darkGray",
  GREEN: "darkGreen",
  PINK: "magenta",
  RED: "red",
  TEAL: "darkCyan",
  TURQUOISE: "cyan",
  VIOLET: "darkMagenta",
  WHITE: "white",
  YELLOW: "yellow",
} as const;
export type WdColorIndex = (typeof WD_COLOR_INDEX)[keyof typeof WD_COLOR_INDEX];

/** Line-spacing rule (maps to w:spacing/@w:lineRule + @w:line). */
export const WD_LINE_SPACING = {
  SINGLE: "single",
  ONE_POINT_FIVE: "onePointFive",
  DOUBLE: "double",
  AT_LEAST: "atLeast",
  EXACTLY: "exactly",
  MULTIPLE: "multiple",
} as const;
export type WdLineSpacing = (typeof WD_LINE_SPACING)[keyof typeof WD_LINE_SPACING];

/** Tab-stop alignment → w:tab/@w:val. */
export const WD_TAB_ALIGNMENT = {
  LEFT: "left",
  CENTER: "center",
  RIGHT: "right",
  DECIMAL: "decimal",
  BAR: "bar",
  LIST: "list",
  CLEAR: "clear",
  START: "start",
  END: "end",
  NUM: "num",
} as const;
export type WdTabAlignment = (typeof WD_TAB_ALIGNMENT)[keyof typeof WD_TAB_ALIGNMENT];

/** Tab leader → w:tab/@w:leader. */
export const WD_TAB_LEADER = {
  SPACES: "none",
  DOTS: "dot",
  DASHES: "hyphen",
  LINES: "underscore",
  HEAVY: "heavy",
  MIDDLE_DOT: "middleDot",
} as const;
export type WdTabLeader = (typeof WD_TAB_LEADER)[keyof typeof WD_TAB_LEADER];
