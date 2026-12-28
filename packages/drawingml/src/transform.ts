/**
 * Shared DrawingML 2D transform parsing and CSS transform formatting.
 */

import { angleToDeg, emuToPx, type SafeXmlNode } from '@ooxml-renderer/core';

export interface BoxTransform2D {
  x: number; // CSS px
  y: number; // CSS px
  width: number; // CSS px
  height: number; // CSS px
  rotationDeg: number;
  flipH: boolean;
  flipV: boolean;
  childX?: number;
  childY?: number;
  childWidth?: number;
  childHeight?: number;
}

export function parseTransform2D(xfrm: SafeXmlNode): BoxTransform2D | null {
  if (!xfrm.exists) return null;
  const off = xfrm.child('off');
  const ext = xfrm.child('ext');
  const chOff = xfrm.child('chOff');
  const chExt = xfrm.child('chExt');

  const x = emuToPx(off.numAttr('x') ?? 0);
  const y = emuToPx(off.numAttr('y') ?? 0);
  const width = emuToPx(ext.numAttr('cx') ?? 0);
  const height = emuToPx(ext.numAttr('cy') ?? 0);
  const rotRaw = xfrm.numAttr('rot') ?? 0;

  return {
    x,
    y,
    width,
    height,
    rotationDeg: angleToDeg(rotRaw),
    flipH: xfrm.boolAttr('flipH'),
    flipV: xfrm.boolAttr('flipV'),
    childX: chOff.exists ? emuToPx(chOff.numAttr('x') ?? 0) : undefined,
    childY: chOff.exists ? emuToPx(chOff.numAttr('y') ?? 0) : undefined,
    childWidth: chExt.exists ? emuToPx(chExt.numAttr('cx') ?? 0) : undefined,
    childHeight: chExt.exists ? emuToPx(chExt.numAttr('cy') ?? 0) : undefined,
  };
}

export function formatCssTransform(tx: Pick<BoxTransform2D, 'rotationDeg' | 'flipH' | 'flipV'>): string {
  const parts: string[] = [];
  if (tx.rotationDeg) parts.push(`rotate(${tx.rotationDeg}deg)`);
  if (tx.flipH || tx.flipV) {
    parts.push(`scale(${tx.flipH ? -1 : 1}, ${tx.flipV ? -1 : 1})`);
  }
  return parts.join(' ');
}
