/**
 * Length units — port of docx/shared.py (Length family).
 *
 * python-docx subclasses int (Length / Emu / Twips / Pt / ...). ts-docx uses a
 * branded number: EMU is the canonical unit everywhere; constructors convert
 * into EMU and `Length.*` converts out. Plain numbers are assignable (the brand
 * is advisory). WordprocessingML stores lengths in several internal units —
 * twips (page size / margins), half-points (font size), EMU (drawing / images).
 * Callers always work in real units; the oxml wrappers convert per property.
 */
export type Emu = number & { readonly __emu?: unique symbol };

/** 1 inch = 914400 EMU; 1 twip = 635 EMU; 1 pt = 12700 EMU; 1 half-pt = 6350. */
export const Emu = (n: number): Emu => Math.trunc(n) as Emu;
export const Inches = (n: number): Emu => Emu(n * 914400);
export const Pt = (n: number): Emu => Emu(n * 12700);
export const Cm = (n: number): Emu => Emu(n * 360000);
export const Mm = (n: number): Emu => Emu(n * 36000);
export const Twips = (n: number): Emu => Emu(n * 635);
export const Centipoints = (n: number): Emu => Emu(n * 127);
/** Half-points — the WML font-size unit (w:sz/@w:val). 1 half-point = 6350 EMU. */
export const HalfPoints = (n: number): Emu => Emu(n * 6350);

/** Converters out of EMU (python's Length properties). */
export const Length = {
  inches: (v: Emu): number => v / 914400,
  pt: (v: Emu): number => v / 12700,
  cm: (v: Emu): number => v / 360000,
  mm: (v: Emu): number => v / 36000,
  twips: (v: Emu): number => Math.round(v / 635),
  emu: (v: Emu): number => v,
  centipoints: (v: Emu): number => Math.trunc(v / 127),
  halfPoints: (v: Emu): number => Math.round(v / 6350),
};
