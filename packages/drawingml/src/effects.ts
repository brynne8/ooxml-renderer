/**
 * Shared DrawingML outer shadow parsing & SVG/CSS conversion.
 */

import { angleToDeg, emuToPx, type SafeXmlNode } from '@ooxml-renderer/core';
import { resolveDrawingColorCss, type ColorThemeContext, type RgbaColor } from './color';

export interface OuterShadowEffect {
  blurPx: number;
  distancePx: number;
  directionDeg: number;
  color: string;
}

export function parseOuterShadow(
  effectLst: SafeXmlNode,
  theme?: ColorThemeContext,
  phColor?: RgbaColor,
): OuterShadowEffect | null {
  const shdw = effectLst.child('outerShdw');
  if (!shdw.exists) return null;
  const color = resolveDrawingColorCss(shdw, theme, phColor) ?? 'rgba(0, 0, 0, 0.35)';
  return {
    blurPx: emuToPx(shdw.numAttr('blurRad') ?? 0),
    distancePx: emuToPx(shdw.numAttr('dist') ?? 0),
    directionDeg: angleToDeg(shdw.numAttr('dir') ?? 0),
    color,
  };
}

export function outerShadowToCssDropShadow(effect: OuterShadowEffect): string {
  const rad = (effect.directionDeg * Math.PI) / 180;
  const dx = Math.round(Math.cos(rad) * effect.distancePx * 100) / 100;
  const dy = Math.round(Math.sin(rad) * effect.distancePx * 100) / 100;
  const blur = Math.round(effect.blurPx * 100) / 100;
  return `drop-shadow(${dx}px ${dy}px ${blur}px ${effect.color})`;
}
