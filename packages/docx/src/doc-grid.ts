/**
 * Word document grid snapping & HTML-style automatic paragraph spacing.
 * Ported directly from docx-renderer (src/rendering/dom/styles/paragraph-spacing.ts).
 */

import { hasEastAsianText } from '@ooxml-renderer/drawingml';

export type DocGridType = 'default' | 'lines' | 'linesAndChars' | 'snapToChars';

export interface DocGridProps {
  type: DocGridType;
  linePitchTwip: number;
  charSpace?: number;
}

const PX_PER_PT = 4 / 3;
const CEIL_EPSILON = 1e-4;

/**
 * Compute snapped line height (px) for a paragraph on a Word document grid.
 * Preserves the exact Word distinction between `lines` and `linesAndChars`/`snapToChars`
 * grids for Latin text with fractional line multiples.
 */
export function computeDocGridLineHeightPx(params: {
  docGrid: DocGridProps | undefined;
  snapToGrid: boolean;
  lineRule: 'auto' | 'exact' | 'atLeast' | undefined;
  multiple: number;
  hasOwnLineRule: boolean;
  naturalLineHeightPx: number;
  text: string;
}): number | null {
  const { docGrid, snapToGrid, lineRule, multiple, hasOwnLineRule, naturalLineHeightPx, text } =
    params;
  if (!docGrid || !snapToGrid) return null;
  if (lineRule !== undefined && lineRule !== 'auto') return null;
  if (
    docGrid.type !== 'lines' &&
    docGrid.type !== 'linesAndChars' &&
    docGrid.type !== 'snapToChars'
  ) {
    return null;
  }

  const gridPitchPx = (docGrid.linePitchTwip / 20) * PX_PER_PT;
  if (!(gridPitchPx > 0)) return null;

  if (
    docGrid.type === 'lines' &&
    hasOwnLineRule &&
    multiple > 1 &&
    !Number.isInteger(multiple) &&
    !hasEastAsianText(text)
  ) {
    return null;
  }

  const singlePx = Math.max(naturalLineHeightPx, gridPitchPx);
  if (hasOwnLineRule) {
    const proportionalPx = singlePx * multiple;
    return proportionalPx > naturalLineHeightPx ? proportionalPx : null;
  }

  const snappedPx =
    multiple === 1
      ? Math.max(1, Math.ceil(naturalLineHeightPx / gridPitchPx - CEIL_EPSILON)) * gridPitchPx
      : gridPitchPx * multiple;
  return snappedPx > naturalLineHeightPx ? snappedPx : null;
}

/** Word's HTML-style automatic paragraph spacing (1em collapsible vertical margins). */
export function computeAutoParagraphMarginsPt(params: {
  beforeAutospacing?: boolean;
  afterAutospacing?: boolean;
  fontSizePt?: number;
}): { marginTopPt?: number; marginBottomPt?: number } {
  if (!params.fontSizePt) return {};
  return {
    marginTopPt: params.beforeAutospacing ? params.fontSizePt : undefined,
    marginBottomPt: params.afterAutospacing ? params.fontSizePt : undefined,
  };
}
