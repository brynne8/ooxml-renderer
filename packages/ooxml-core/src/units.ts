/**
 * OOXML unit conversion & boolean parsing utilities shared across DOCX and PPTX.
 */

export function emuToPx(emu: number): number {
  return (emu / 914400) * 96;
}

export function emuToPt(emu: number): number {
  return emu / 12700;
}

export function twipToPt(twip: number): number {
  return twip / 20;
}

export function twipToPx(twip: number): number {
  return (twip / 1440) * 96;
}

export function halfPtToPt(halfPt: number): number {
  return halfPt / 2;
}

export function eighthPtToPt(eighthPt: number): number {
  return eighthPt / 8;
}

export function hundredthPtToPt(val: number): number {
  return val / 100;
}

export function ptToPx(pt: number): number {
  return (pt * 96) / 72;
}

export function angleToDeg(angle: number): number {
  return angle / 60000;
}

export function pctToDecimal(pct: number): number {
  return pct / 100000;
}

const TRUE_VALUES = new Set(['1', 'true', 't', 'on', 'yes']);
const FALSE_VALUES = new Set(['0', 'false', 'f', 'off', 'no']);

/** Parse xsd:boolean / ST_OnOff values (1/0/true/false/t/f/on/off). */
export function parseOoxmlBool(value: string | undefined, defaultValue = false): boolean {
  if (value === undefined) return defaultValue;
  const normalized = value.trim().toLowerCase();
  if (TRUE_VALUES.has(normalized)) return true;
  if (FALSE_VALUES.has(normalized)) return false;
  return defaultValue;
}
