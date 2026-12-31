/**
 * Font metrics measured from the native sunzi-review.pdf reference.
 *
 * PowerPoint single line spacing is 1.2em (measured on DengXian and LiSu).
 * LiSu's glyph box is shorter (≈0.84em ink height vs DengXian ≈0.94em), and the
 * macOS Baoli SC substitute needs a small baseline correction calibrated against
 * that PDF. Glyphs themselves are never scaled.
 */

export const DEFAULT_PPTX_LINE_HEIGHT_EM = 1.2;

const BASELINE_SHIFT_EM: Readonly<Record<string, number>> = {
  隶书: 0.03,
  lisu: 0.03,
  simli: 0.03,
  stliti: 0.03,
};

function normalizeName(name: string): string {
  return name
    .trim()
    .replace(/^["']|["']$/g, '')
    .toLowerCase()
    .replace(/[-_]+/g, ' ')
    .replace(/\s+/g, ' ');
}

/** Calibrated baseline shift in em for a declared font family (0 when none needed). */
export function pptxBaselineShiftEm(fontFamily: string | undefined): number {
  if (!fontFamily) return 0;
  return BASELINE_SHIFT_EM[normalizeName(fontFamily)] ?? 0;
}
