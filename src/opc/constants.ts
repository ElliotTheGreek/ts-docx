/**
 * OPC constants — port of docx/opc/constants.py (the members ts-docx uses;
 * values verified against the python-docx source verbatim).
 */

export const CONTENT_TYPE = {
  BMP: "image/bmp",
  GIF: "image/gif",
  JPEG: "image/jpeg",
  MS_PHOTO: "image/vnd.ms-photo",
  PNG: "image/png",
  TIFF: "image/tiff",
  X_EMF: "image/x-emf",
  X_WMF: "image/x-wmf",

  OPC_CORE_PROPERTIES: "application/vnd.openxmlformats-package.core-properties+xml",
  OPC_RELATIONSHIPS: "application/vnd.openxmlformats-package.relationships+xml",
  OFC_EXTENDED_PROPERTIES:
    "application/vnd.openxmlformats-officedocument.extended-properties+xml",
  OFC_THEME: "application/vnd.openxmlformats-officedocument.theme+xml",

  WML_COMMENTS: "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
  WML_DOCUMENT_MAIN:
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
  WML_DOCUMENT_GLOSSARY:
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml",
  WML_TEMPLATE_MAIN:
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
  WML_ENDNOTES: "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
  WML_FONT_TABLE: "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml",
  WML_FOOTER: "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml",
  WML_FOOTNOTES: "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
  WML_HEADER: "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
  WML_NUMBERING: "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
  WML_PRINTER_SETTINGS:
    "application/vnd.openxmlformats-officedocument.wordprocessingml.printerSettings",
  WML_SETTINGS: "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
  WML_STYLES: "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
  WML_WEB_SETTINGS:
    "application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml",

  XML: "application/xml",
  X_FONTDATA: "application/x-fontdata",
} as const;

export const RELATIONSHIP_TYPE = {
  COMMENTS: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
  CORE_PROPERTIES:
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
  CUSTOM_XML: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml",
  ENDNOTES: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes",
  EXTENDED_PROPERTIES:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
  FONT_TABLE: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable",
  FOOTER: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
  FOOTNOTES: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes",
  HEADER: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
  HYPERLINK: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
  IMAGE: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
  NUMBERING: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
  OFFICE_DOCUMENT:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
  SETTINGS: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings",
  STYLES: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
  THEME: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
  WEB_SETTINGS: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings",
} as const;

/** Namespace of the OPC relationships and content-types XML vocabularies. */
export const OPC_NAMESPACE = {
  RELATIONSHIPS: "http://schemas.openxmlformats.org/package/2006/relationships",
  CONTENT_TYPES: "http://schemas.openxmlformats.org/package/2006/content-types",
} as const;

export const RELATIONSHIP_TARGET_MODE = {
  INTERNAL: "Internal",
  EXTERNAL: "External",
} as const;
