/**
 * Conversões de unidade para layout do documento.
 *
 * Referência: 1 polegada = 1440 twips = 96px (CSS) = 2.54 cm = 72 pt
 * = 914400 EMU (unidade do DrawingML, ex. wp:extent de imagens; 1px = 9525 EMU).
 * O OOXML (Word) usa twips para margens e recuos (w:ind), então a régua
 * converte a posição em px do usuário para twips ao exportar.
 */

export const TWIPS_PER_INCH = 1440;
export const PX_PER_INCH = 96;
export const CM_PER_INCH = 2.54;
export const POINTS_PER_INCH = 72;

export function pxToTwips(px: number): number {
  return Math.round((px / PX_PER_INCH) * TWIPS_PER_INCH);
}

export function twipsToPx(twips: number): number {
  return (twips / TWIPS_PER_INCH) * PX_PER_INCH;
}

export function cmToTwips(cm: number): number {
  return Math.round((cm / CM_PER_INCH) * TWIPS_PER_INCH);
}

export function twipsToCm(twips: number): number {
  return (twips / TWIPS_PER_INCH) * CM_PER_INCH;
}

export function inchesToTwips(inches: number): number {
  return Math.round(inches * TWIPS_PER_INCH);
}

export function pointsToTwips(points: number): number {
  return Math.round((points / POINTS_PER_INCH) * TWIPS_PER_INCH);
}

export const EMU_PER_INCH = 914400;

export function emuToPx(emu: number): number {
  return Math.round((emu / EMU_PER_INCH) * PX_PER_INCH);
}
