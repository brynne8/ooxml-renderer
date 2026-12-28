/**
 * Word GDI-compatible line height & calibrated CJK/Japanese cell height table.
 * Ported directly from docx-renderer (src/rendering/dom/styles/gdi-line-height.ts)
 * to preserve empirical Word page-break and vertical-spacing accuracy.
 */

const PROBE_PX = 1024;
const CEIL_EPSILON = 1e-4;

type WordCellEm = number | { normal: number; bold: number };

const WORD_CELL_EM: Record<string, WordCellEm> = {
  黑体: 1.293,
  simhei: 1.293,
  宋体: 1.295,
  simsun: 1.295,
  等线: 1.32,
  dengxian: 1.32,
  新宋体: 1.295,
  nsimsun: 1.295,
  方正小标宋简体: 1.153,
  'fzxbsjw--gb1-0': 1.153,
  fzxiaobiaosong_b05s: 1.153,
  微软雅黑: { normal: 1.32, bold: 1.6 },
  'microsoft yahei': { normal: 1.32, bold: 1.6 },
  msyh: { normal: 1.32, bold: 1.6 },
  メイリオ: 22 / 14,
  meiryo: 22 / 14,
};

export const GENERIC_EAST_ASIA_FONTS = ['宋体', 'SimSun'];

const CJK_TEXT =
  /[\u2E80-\u9FFF\u3000-\u303F\u31C0-\u31EF\u3200-\u32FF\uFE10-\uFE4F\uFF00-\uFFEF\u{20000}-\u{2FA1F}]/u;

function cellEmPerEm(name: string, bold: boolean): number | undefined {
  const cell = WORD_CELL_EM[name.trim().replace(/^["']|["']$/g, '').toLowerCase()];
  if (cell === undefined) return undefined;
  return typeof cell === 'number' ? cell : bold ? cell.bold : cell.normal;
}

function isGenericEastAsiaFont(name: string): boolean {
  const lower = name.trim().replace(/^["']|["']$/g, '').toLowerCase();
  return GENERIC_EAST_ASIA_FONTS.some((f) => f.toLowerCase() === lower);
}

/** Word's cell height in em for the first non-generic family in a CSS stack. */
export function wordCellEmPerEm(fontFamily: string | undefined, weight?: string): number | undefined {
  if (!fontFamily) return undefined;
  const bold = weight === 'bold' || Number(weight) >= 700;
  for (const declared of fontFamily.split(',')) {
    if (isGenericEastAsiaFont(declared)) continue;
    const cell = cellEmPerEm(declared, bold);
    if (cell !== undefined) return cell;
  }
  return undefined;
}

/** Word's cell height in em for a run's explicitly declared w:rFonts/eastAsia family. */
export function eastAsiaCellEmPerEm(
  fontFamily: string | undefined,
  weight?: string,
): number | undefined {
  if (!fontFamily) return undefined;
  const bold = weight === 'bold' || Number(weight) >= 700;
  for (const declared of fontFamily.split(',')) {
    const cell = cellEmPerEm(declared, bold);
    if (cell !== undefined) return cell;
  }
  return undefined;
}

export function hasEastAsianText(text: string): boolean {
  return CJK_TEXT.test(text);
}

export interface FontMetricRatios {
  ascent: number;
  descent: number;
}

/** GDI rounds scaled ascent and descent separately upward before summing. */
export function gdiLineHeightPx(ratios: FontMetricRatios, fontSizePx: number): number {
  const ascent = Math.ceil(ratios.ascent * fontSizePx - CEIL_EPSILON);
  const descent = Math.ceil(ratios.descent * fontSizePx - CEIL_EPSILON);
  return ascent + descent;
}

const ratioCache = new Map<string, FontMetricRatios | null>();
let probeContext: CanvasRenderingContext2D | null = null;
let probeInitialized = false;

function measureFontRatios(probeFont: string): FontMetricRatios | null {
  const cached = ratioCache.get(probeFont);
  if (cached !== undefined) return cached;

  if (!probeInitialized && typeof document !== 'undefined') {
    probeInitialized = true;
    const isJsdom = typeof navigator !== 'undefined' && /jsdom/i.test(navigator.userAgent);
    if (!isJsdom) {
      const canvas = document.createElement('canvas');
      probeContext = canvas.getContext ? canvas.getContext('2d') : null;
    }
  }

  let ratios: FontMetricRatios | null = null;
  if (probeContext) {
    probeContext.font = probeFont;
    const metrics = probeContext.measureText('Hg');
    if (
      typeof metrics.fontBoundingBoxAscent === 'number' &&
      typeof metrics.fontBoundingBoxDescent === 'number'
    ) {
      ratios = {
        ascent: metrics.fontBoundingBoxAscent / PROBE_PX,
        descent: metrics.fontBoundingBoxDescent / PROBE_PX,
      };
    }
  }
  ratioCache.set(probeFont, ratios);
  return ratios;
}

/** Compute Word-compatible line height in px for a run/paragraph without an exact override. */
export function computeWordLineHeightPx(params: {
  fontFamily?: string;
  eastAsiaFont?: string;
  fontSizePx: number;
  fontWeight?: string;
  fontStyle?: string;
  multiple?: number;
  text?: string;
}): number | null {
  const { fontFamily, eastAsiaFont, fontSizePx, fontWeight, fontStyle, text } = params;
  const multiple = params.multiple && params.multiple > 0 ? params.multiple : 1;
  if (!Number.isFinite(fontSizePx) || fontSizePx <= 0) return null;

  const cellEm =
    wordCellEmPerEm(fontFamily, fontWeight) ??
    (text && hasEastAsianText(text) ? eastAsiaCellEmPerEm(eastAsiaFont, fontWeight) : undefined);

  if (cellEm !== undefined) {
    return cellEm * fontSizePx * multiple;
  }

  if (!fontFamily) return null;
  const probeFont = `${fontStyle ?? 'normal'} ${fontWeight ?? 'normal'} ${PROBE_PX}px ${fontFamily}`;
  const ratios = measureFontRatios(probeFont);
  if (!ratios) return null;

  const scaleMetrics = multiple > 1 && !Number.isInteger(multiple);
  return scaleMetrics
    ? gdiLineHeightPx(ratios, fontSizePx * multiple)
    : gdiLineHeightPx(ratios, fontSizePx) * multiple;
}
