/**
 * Shared DrawingML fill & stroke parsers (solid, linear/radial gradient, picture blip, outline).
 */

import { angleToDeg, emuToPx, pctToDecimal, type SafeXmlNode } from '@ooxml-renderer/core';
import { resolveDrawingColorCss, type ColorThemeContext, type RgbaColor } from './color';

export interface GradientStop {
  position: number; // 0..1
  color: string;
}

export type DrawingFill =
  | { kind: 'none' }
  | { kind: 'solid'; color: string }
  | { kind: 'gradient'; stops: GradientStop[]; angleDeg: number; radial: boolean }
  | { kind: 'picture'; relId: string; srcRect?: { l: number; t: number; r: number; b: number } };

export interface LineEndMarker {
  type: 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow';
  width: 'sm' | 'med' | 'lg';
  length: 'sm' | 'med' | 'lg';
}

export interface DrawingStroke {
  widthPx: number;
  color: string;
  dashStyle?: string;
  headEnd?: LineEndMarker;
  tailEnd?: LineEndMarker;
}

export function parseDrawingFill(
  container: SafeXmlNode,
  theme?: ColorThemeContext,
  phColor?: RgbaColor,
): DrawingFill | null {
  if (!container.exists) return null;
  if (container.child('noFill').exists) return { kind: 'none' };

  const solid = container.child('solidFill');
  if (solid.exists) {
    const color = resolveDrawingColorCss(solid, theme, phColor);
    return color ? { kind: 'solid', color } : null;
  }

  const grad = container.child('gradFill');
  if (grad.exists) {
    const stops: GradientStop[] = [];
    for (const gs of grad.child('gsLst').children('gs')) {
      const color = resolveDrawingColorCss(gs, theme, phColor);
      if (color) {
        stops.push({
          position: Math.max(0, Math.min(1, pctToDecimal(gs.numAttr('pos') ?? 0))),
          color,
        });
      }
    }
    stops.sort((a, b) => a.position - b.position);
    const lin = grad.child('lin');
    const path = grad.child('path');
    return {
      kind: 'gradient',
      stops,
      angleDeg: lin.exists ? angleToDeg(lin.numAttr('ang') ?? 0) : 90,
      radial: path.exists && (path.attr('path') === 'circle' || path.attr('path') === 'rect'),
    };
  }

  const blipFill = container.child('blipFill');
  if (blipFill.exists) {
    const blip = blipFill.child('blip');
    const relId = blip.attr('r:embed') ?? blip.attr('r:link');
    if (relId) {
      const sr = blipFill.child('srcRect');
      return {
        kind: 'picture',
        relId,
        srcRect: sr.exists
          ? {
              l: pctToDecimal(sr.numAttr('l') ?? 0),
              t: pctToDecimal(sr.numAttr('t') ?? 0),
              r: pctToDecimal(sr.numAttr('r') ?? 0),
              b: pctToDecimal(sr.numAttr('b') ?? 0),
            }
          : undefined,
      };
    }
  }

  return null;
}

export function fillToCssBackground(fill: DrawingFill | null): string | null {
  if (!fill || fill.kind === 'none') return 'none';
  if (fill.kind === 'solid') return fill.color;
  if (fill.kind === 'gradient' && fill.stops.length > 0) {
    const stopList = fill.stops
      .map((s) => `${s.color} ${Math.round(s.position * 1000) / 10}%`)
      .join(', ');
    if (fill.radial) {
      return `radial-gradient(circle, ${stopList})`;
    }
    // OOXML linear gradient angle 0 = left->right (CSS 90deg)
    return `linear-gradient(${fill.angleDeg + 90}deg, ${stopList})`;
  }
  return null;
}

function parseLineEnd(node: SafeXmlNode): LineEndMarker | undefined {
  if (!node.exists) return undefined;
  const type = node.attr('type');
  if (!type || type === 'none') return undefined;
  const mapped: LineEndMarker['type'] =
    type === 'stealth' || type === 'diamond' || type === 'oval' || type === 'arrow'
      ? type
      : 'triangle';
  const w = node.attr('w');
  const len = node.attr('len');
  return {
    type: mapped,
    width: w === 'sm' || w === 'lg' ? w : 'med',
    length: len === 'sm' || len === 'lg' ? len : 'med',
  };
}

export function parseDrawingStroke(
  ln: SafeXmlNode,
  theme?: ColorThemeContext,
  phColor?: RgbaColor,
): DrawingStroke | null {
  if (!ln.exists || ln.child('noFill').exists) return null;
  const fill = parseDrawingFill(ln, theme, phColor);
  if (!fill || fill.kind !== 'solid') return null;
  const widthEmu = ln.numAttr('w') ?? 12700; // default 1pt
  const dash = ln.child('prstDash').attr('val');
  return {
    widthPx: Math.max(0.5, emuToPx(widthEmu)),
    color: fill.color,
    dashStyle: dash && dash !== 'solid' ? dash : undefined,
    headEnd: parseLineEnd(ln.child('headEnd')),
    tailEnd: parseLineEnd(ln.child('tailEnd')),
  };
}
