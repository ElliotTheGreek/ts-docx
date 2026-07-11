/**
 * ImagePart + Image — port of pptx/parts/image.py, with the Pillow-based
 * property probe replaced by src/image/probe.ts. Also hosts the package-wide
 * sha1 image-part dedup ported from pptx/package.py (_ImageParts).
 */
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import path from "node:path";
import { RELATIONSHIP_TYPE as RT } from "../opc/constants.js";
import { OpcPackage, Part } from "../opc/package.js";
import { PackURI } from "../opc/packuri.js";
import { Emu } from "../util.js";
import { ImageProbe, probeImage } from "../image/probe.js";

const EMU_PER_INCH = 914400;

/** python round(): half-to-even. Only differs from Math.round at exact .5. */
function pyRound(x: number): number {
  const floor = Math.floor(x);
  if (x - floor === 0.5) return floor % 2 === 0 ? floor : floor + 1;
  return Math.round(x);
}

/** Immutable value object representing an image such as a JPEG, PNG, or GIF
 * (parts/image.py Image). Header properties parse lazily on first access. */
export class Image {
  #blob: Uint8Array;
  #filename: string | undefined;
  #probe: ImageProbe | undefined;
  #sha1: string | undefined;

  constructor(blob: Uint8Array, filename?: string) {
    this.#blob = blob;
    this.#filename = filename;
  }

  /** Port of Image.from_blob. */
  static fromBlob(blob: Uint8Array, filename?: string): Image {
    return new Image(blob, filename);
  }

  /** Port of Image.from_file (path form): reads the file and keeps its
   * basename as the image's filename. */
  static fromFile(imagePath: string): Image {
    return new Image(new Uint8Array(readFileSync(imagePath)), path.basename(imagePath));
  }

  /** The binary image bytestream of this image. */
  get blob(): Uint8Array {
    return this.#blob;
  }

  /** MIME-type of this image, e.g. "image/jpeg". */
  get contentType(): string {
    return this.probe.contentType;
  }

  /** (horzDpi, vertDpi) resolution pair, 72 where unspecified/invalid
   * (probe applies Image.dpi's int_dpi rounding + 1..2048 clamp). */
  get dpi(): [number, number] {
    return [this.probe.horzDpi, this.probe.vertDpi];
  }

  /** Canonical lowercase extension for this image's format, e.g. "png" —
   * regardless of any extension in its filename (Image.ext). */
  get ext(): string {
    return this.probe.ext;
  }

  /** Filename from the path used to load this image; undefined when loaded
   * from an in-memory blob. */
  get filename(): string | undefined {
    return this.#filename;
  }

  /** 40-character SHA1 hex digest of the image blob. */
  get sha1(): string {
    if (this.#sha1 === undefined) {
      this.#sha1 = createHash("sha1").update(this.#blob).digest("hex");
    }
    return this.#sha1;
  }

  /** (width, height) dimensions of this image in pixels. */
  get size(): [number, number] {
    return [this.probe.pxWidth, this.probe.pxHeight];
  }

  /** Throws DocxError for an unrecognized image format (Image.ext raises). */
  private get probe(): ImageProbe {
    if (this.#probe === undefined) this.#probe = probeImage(this.#blob);
    return this.#probe;
  }
}

/** An image part: binary blob at a partname like /ppt/media/image1.png
 * (parts/image.py ImagePart). */
export class ImagePart extends Part {
  #filename: string | undefined;
  #sha1: string | undefined;

  constructor(
    partname: PackURI,
    contentType: string,
    pkg: OpcPackage,
    blob: Uint8Array,
    filename?: string,
  ) {
    super(partname, contentType, pkg, blob);
    this.#filename = filename;
  }

  /** New ImagePart containing `image` at the next available media partname
   * (ImagePart.new + Package.next_image_partname). */
  static newImagePart(pkg: OpcPackage, image: Image): ImagePart {
    return new ImagePart(
      pkg.nextPartname(`/word/media/image{n}.${image.ext}`),
      image.contentType,
      pkg,
      image.blob,
      image.filename,
    );
  }

  /** The filename associated with this image: the original filename, else
   * a generic "image.{ext}" (ImagePart.desc). */
  get desc(): string {
    return this.#filename ?? `image.${this.ext}`;
  }

  /** File-name extension from the partname, e.g. "png". */
  get ext(): string {
    return this.partname.ext;
  }

  /** An |Image| object containing the image in this part. */
  get image(): Image {
    return new Image(this.blob, this.desc);
  }

  /**
   * Scaled dimensions in EMU — exact port of ImagePart.scale
   * (parts/image.py:80-104, python truthiness included: 0 behaves like
   * None). Both omitted → native size; one given → the other preserves the
   * image's aspect ratio; both given → returned unchanged.
   */
  scaledDimensions(scaledCx?: Emu, scaledCy?: Emu): [Emu, Emu] {
    const [imageCx, imageCy] = this.nativeSize();

    if (scaledCx && scaledCy) return [scaledCx, scaledCy];
    if (scaledCx && !scaledCy) {
      return [scaledCx, Emu(pyRound(imageCy * (scaledCx / imageCx)))];
    }
    if (!scaledCx && scaledCy) {
      return [Emu(pyRound(imageCx * (scaledCy / imageCy))), scaledCy];
    }
    return [imageCx, imageCy];
  }

  /** SHA1 hex digest of this part's image binary (ImagePart.sha1). */
  get sha1(): string {
    if (this.#sha1 === undefined) {
      this.#sha1 = createHash("sha1").update(this.blob).digest("hex");
    }
    return this.#sha1;
  }

  /** Native (width, height) in EMU: px * 914400 / dpi, truncated to int
   * (ImagePart._native_size). */
  private nativeSize(): [Emu, Emu] {
    const img = this.image;
    const [horzDpi, vertDpi] = img.dpi;
    const [widthPx, heightPx] = img.size;
    return [Emu((EMU_PER_INCH * widthPx) / horzDpi), Emu((EMU_PER_INCH * heightPx) / vertDpi)];
  }
}

/**
 * Return an ImagePart for `image`, reusing an existing package part with a
 * matching blob sha1 when one exists — port of
 * _ImageParts.get_or_add_image_part + _find_by_sha1 (package.py:146-169).
 * A newly created part marks the package structure dirty; the caller must
 * relate it to a slide for it to become reachable (and thus saved).
 */
export function getOrAddImagePart(pkg: OpcPackage, image: Image | Uint8Array): ImagePart {
  const img = image instanceof Image ? image : Image.fromBlob(image);
  const existing = findImagePartBySha1(pkg, img.sha1);
  if (existing !== null) return existing;
  const part = ImagePart.newImagePart(pkg, img);
  pkg.markStructureDirty();
  return part;
}

/** Iterate the package's RT.IMAGE rels and return the first ImagePart whose
 * sha1 matches (parts of unsupported image types — python's "like SVG" —
 * are skipped, mirroring the hasattr(sha1) check). */
function findImagePartBySha1(pkg: OpcPackage, sha1: string): ImagePart | null {
  const seen = new Set<Part>();
  for (const rel of pkg.iterRels()) {
    if (rel.isExternal || rel.reltype !== RT.IMAGE) continue;
    const part = rel.targetPart;
    if (seen.has(part)) continue;
    seen.add(part);
    if (!(part instanceof ImagePart)) continue;
    if (part.sha1 === sha1) return part;
  }
  return null;
}
