// -- M0: fidelity backbone (lossless XML + OPC package) ------------------
export * from "./exc.js";
export * from "./xml/index.js";
export { nsmap, nsdecls, splitNsTag, nsUriOf } from "./oxml/ns.js";
export type { NsTag, NsPrefix } from "./oxml/ns.js";
export * from "./oxml/simpletypes.js";
export { OxmlWrapper, createElement, countAttrValues, xmlFragment, pfxmap } from "./oxml/base.js";
export { PackURI, PACKAGE_URI, CONTENT_TYPES_URI } from "./opc/packuri.js";
export {
  CONTENT_TYPE,
  RELATIONSHIP_TYPE,
  OPC_NAMESPACE,
  RELATIONSHIP_TARGET_MODE,
} from "./opc/constants.js";
export { defaultContentTypes, imageContentTypes } from "./opc/spec.js";
export {
  CT_Default,
  CT_Override,
  CT_Relationship,
  CT_Relationships,
  CT_Types,
  serializePartXml,
  XML_DECL,
} from "./opc/oxml.js";
export { PackageReader, PackageWriter } from "./opc/serialized.js";
export type { PackageItem } from "./opc/serialized.js";
export { ContentTypeMap } from "./opc/content-types.js";
export { Relationship, Relationships } from "./opc/rels.js";
export { OpcPackage, Part, XmlPart, PartFactory } from "./opc/package.js";
export type { PartConstructor } from "./opc/package.js";

// -- units --------------------------------------------------------------
export { Emu, Inches, Pt, Cm, Mm, Twips, Centipoints, HalfPoints, Length } from "./util.js";

// -- M1: document, block model, paragraphs & runs -----------------------
export {
  CT_Document,
  CT_Body,
  BlockContainerElm,
} from "./oxml/document.js";
export { CT_P, CT_R, CT_Text } from "./oxml/text.js";
export { BlockItemContainer } from "./blkcntnr.js";
export { Paragraph } from "./text/paragraph.js";
export { Run } from "./text/run.js";
export type { BreakType } from "./text/run.js";
export { DocumentPart } from "./parts/document.js";
export { Document } from "./document.js";

// -- part-type registry (mirrors docx/__init__.py) ----------------------
import { PartFactory as _PartFactory } from "./opc/package.js";
import { CONTENT_TYPE as _CT } from "./opc/constants.js";
import { DocumentPart as _DocumentPart } from "./parts/document.js";
import { HeaderPart as _HeaderPart, FooterPart as _FooterPart } from "./parts/hdrftr.js";
import { StylesPart as _StylesPart } from "./parts/styles.js";
import { NumberingPart as _NumberingPart } from "./parts/numbering.js";
import { CorePropertiesPart as _CorePropertiesPart } from "./parts/coreprops.js";
import { ImagePart as _ImagePart } from "./parts/image.js";
import { imageContentTypes as _imageContentTypes } from "./opc/spec.js";

_PartFactory.partTypeFor.set(_CT.WML_DOCUMENT_MAIN, _DocumentPart);
_PartFactory.partTypeFor.set(_CT.WML_TEMPLATE_MAIN, _DocumentPart);
_PartFactory.partTypeFor.set(_CT.WML_HEADER, _HeaderPart);
_PartFactory.partTypeFor.set(_CT.WML_FOOTER, _FooterPart);
_PartFactory.partTypeFor.set(_CT.WML_STYLES, _StylesPart);
_PartFactory.partTypeFor.set(_CT.WML_NUMBERING, _NumberingPart);
_PartFactory.partTypeFor.set(_CT.OPC_CORE_PROPERTIES, _CorePropertiesPart);
for (const ct of new Set(Object.values(_imageContentTypes))) {
  _PartFactory.partTypeFor.set(ct, _ImagePart);
}
_PartFactory.partTypeFor.set("image/jpg", _ImagePart);

// -- M2: run & paragraph formatting -------------------------------------
export {
  WD_ALIGN_PARAGRAPH,
  WD_UNDERLINE,
  WD_COLOR_INDEX,
  WD_LINE_SPACING,
  WD_TAB_ALIGNMENT,
  WD_TAB_LEADER,
} from "./enums/text.js";
export type {
  WdAlignParagraph,
  WdUnderline,
  WdColorIndex,
  WdLineSpacing,
  WdTabAlignment,
  WdTabLeader,
} from "./enums/text.js";
export { CT_RPr, CT_PPr, RPR_TAG_SEQ, PPR_TAG_SEQ, successorsAfter } from "./oxml/props.js";
export { Font } from "./text/font.js";
export type { RPrHost } from "./text/font.js";
export { ColorFormat } from "./dml/color.js";
export type { RPrProvider, ColorType } from "./dml/color.js";
export { ParagraphFormat } from "./text/parfmt.js";
export type { PPrHost } from "./text/parfmt.js";
export { TabStops, TabStop } from "./text/tabstops.js";

// -- M3: tables ---------------------------------------------------------
export {
  WD_TABLE_ALIGNMENT,
  WD_CELL_VERTICAL_ALIGNMENT,
  WD_TABLE_DIRECTION,
} from "./enums/table.js";
export type {
  WdTableAlignment,
  WdCellVerticalAlignment,
  WdTableDirection,
} from "./enums/table.js";
export { CT_Tbl, CT_Tr, CT_Tc, CT_TblGrid, CT_TblGridCol, newTblElement } from "./oxml/table.js";
export { Table, Row, Column, Cell } from "./table.js";

// -- M4: sections, headers & footers ------------------------------------
export { WD_ORIENT, WD_SECTION, WD_HEADER_FOOTER } from "./enums/section.js";
export type { WdOrient, WdSectionStart, WdHeaderFooterType } from "./enums/section.js";
export { CT_SectPr } from "./oxml/section.js";
export { Section, Sections, Header, Footer } from "./section.js";
export { HeaderPart, FooterPart } from "./parts/hdrftr.js";

// -- M5: styles & numbering ---------------------------------------------
export { WD_STYLE_TYPE } from "./enums/styles.js";
export type { WdStyleType } from "./enums/styles.js";
export { CT_Styles, CT_Style } from "./oxml/styles.js";
export { CT_Numbering } from "./oxml/numbering.js";
export { Style } from "./styles/style.js";
export { Styles, documentStyles } from "./styles/styles.js";
export { StylesPart } from "./parts/styles.js";
export { NumberingPart } from "./parts/numbering.js";

// -- M6: inline images + core properties --------------------------------
export { probeImage } from "./image/probe.js";
export type { ImageProbe } from "./image/probe.js";
export { Image, ImagePart, getOrAddImagePart } from "./parts/image.js";
export { newInlinePicture, nextDrawingId } from "./oxml/shape.js";
export { InlineShape, InlineShapes } from "./shape.js";
export type { InlineShapeType } from "./shape.js";
export { CoreProperties, CorePropertiesPart } from "./parts/coreprops.js";

// -- M7: run-aware find & replace ---------------------------------------
export { replaceInParagraphs } from "./replace.js";
