/**
 * Shared DrawingML text body properties (a:bodyPr).
 */

import { emuToPx, type SafeXmlNode } from '@ooxml-renderer/core';

export interface TextBodyProps {
  wrap: 'square' | 'none';
  anchor: 't' | 'ctr' | 'b';
  insetLeftPx: number;
  insetTopPx: number;
  insetRightPx: number;
  insetBottomPx: number;
  vertical?: string;
}

// OOXML defaults: 0.1in horizontal (91440 EMU), 0.05in vertical (45720 EMU)
const DEFAULT_H_INSET = 91440;
const DEFAULT_V_INSET = 45720;

export function parseTextBodyProps(bodyPr: SafeXmlNode): TextBodyProps {
  const wrapAttr = bodyPr.attr('wrap');
  const anchorAttr = bodyPr.attr('anchor');
  const anchor: 't' | 'ctr' | 'b' =
    anchorAttr === 'ctr' ? 'ctr' : anchorAttr === 'b' ? 'b' : 't';

  return {
    wrap: wrapAttr === 'none' ? 'none' : 'square',
    anchor,
    insetLeftPx: emuToPx(bodyPr.numAttr('lIns') ?? DEFAULT_H_INSET),
    insetTopPx: emuToPx(bodyPr.numAttr('tIns') ?? DEFAULT_V_INSET),
    insetRightPx: emuToPx(bodyPr.numAttr('rIns') ?? DEFAULT_H_INSET),
    insetBottomPx: emuToPx(bodyPr.numAttr('bIns') ?? DEFAULT_V_INSET),
    vertical: bodyPr.attr('vert'),
  };
}
