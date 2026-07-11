/** Base class for all ts-docx errors. */
export class DocxError extends Error {
  constructor(message: string) {
    super(message);
    this.name = new.target.name;
  }
}

/** Raised when the source is not a valid OPC/zip package. */
export class PackageNotFoundError extends DocxError {}

/** Raised when XML content violates an OOXML schema expectation. */
export class InvalidXmlError extends DocxError {}

/** Raised when a part's XML is not well-formed. Carries the character offset. */
export class XmlParseError extends DocxError {
  readonly offset: number;
  constructor(message: string, offset: number) {
    super(`${message} (at offset ${offset})`);
    this.offset = offset;
  }
}

/** Raised when a lookup (rId, reltype, partname, style id...) finds nothing. */
export class KeyLookupError extends DocxError {}
