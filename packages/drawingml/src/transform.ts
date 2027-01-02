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

export function formatCssTransform(tx: {
  rotationDeg?: number;
  flipH?: boolean;
  flipV?: boolean;
}): string {
  const parts: string[] = [];
  if (tx.rotationDeg) parts.push(`rotate(${tx.rotationDeg}deg)`);
  if (tx.flipH || tx.flipV) {
    parts.push(`scale(${tx.flipH ? -1 : 1}, ${tx.flipV ? -1 : 1})`);
  }
  return parts.join(' ');
}

/**
 * CSS/SVG affine coefficients: x' = a*x + c*y + e, y' = b*x + d*y + f.
 * Adopted from aiden0z/pptx-renderer (src/renderer/coordinateTransform.ts).
 */
export type AffineMatrix = readonly [number, number, number, number, number, number];
export const IDENTITY_AFFINE: AffineMatrix = [1, 0, 0, 1, 0, 0];

export function composeTransforms(
  parent: AffineMatrix = IDENTITY_AFFINE,
  child: AffineMatrix,
): AffineMatrix {
  const [a, b, c, d, e, f] = parent;
  const [g, h, i, j, k, l] = child;
  return [
    a * g + c * h,
    b * g + d * h,
    a * i + c * j,
    b * i + d * j,
    a * k + c * l + e,
    b * k + d * l + f,
  ];
}

/** Matches renderer translate + centre-origin rotate/flip order. */
export function boxToAffineMatrix(box: BoxTransform2D, includeFlips = true): AffineMatrix {
  const angle = (box.rotationDeg * Math.PI) / 180;
  const sx = includeFlips && box.flipH ? -1 : 1;
  const sy = includeFlips && box.flipV ? -1 : 1;
  const a = Math.cos(angle) * sx;
  const b = Math.sin(angle) * sx;
  const c = -Math.sin(angle) * sy;
  const d = Math.cos(angle) * sy;
  const cx = box.width / 2;
  const cy = box.height / 2;
  return [
    a,
    b,
    c,
    d,
    box.x + cx - a * cx - c * cy,
    box.y + cy - b * cx - d * cy,
  ];
}

export function invertTransform(matrix: AffineMatrix): AffineMatrix {
  const [a, b, c, d, e, f] = matrix;
  const determinant = a * d - b * c;
  return [
    d / determinant,
    -b / determinant,
    -c / determinant,
    a / determinant,
    (c * f - d * e) / determinant,
    (b * e - a * f) / determinant,
  ];
}

/**
 * Convert OOXML clockwise arc specification to an SVG path command.
 * Adopted from aiden0z/pptx-renderer (src/shapes/shapeArc.ts).
 */
export function shapeArc(
  cx: number,
  cy: number,
  rx: number,
  ry: number,
  startAngleDeg: number,
  endAngleDeg: number,
  isClose = false,
): string {
  const startRad = (startAngleDeg * Math.PI) / 180;
  const endRad = (endAngleDeg * Math.PI) / 180;
  const x1 = cx + rx * Math.cos(startRad);
  const y1 = cy + ry * Math.sin(startRad);
  const x2 = cx + rx * Math.cos(endRad);
  const y2 = cy + ry * Math.sin(endRad);

  let sweepDeg = (((endAngleDeg - startAngleDeg) % 360) + 360) % 360;
  if (sweepDeg === 0 && startAngleDeg !== endAngleDeg) sweepDeg = 360;
  const largeArc = sweepDeg > 180 ? 1 : 0;

  let d = `M${x1},${y1} A${rx},${ry} 0 ${largeArc},1 ${x2},${y2}`;
  if (isClose) d += ' Z';
  return d;
}
