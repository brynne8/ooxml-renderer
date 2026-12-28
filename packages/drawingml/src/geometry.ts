/**
 * Shared DrawingML preset & custom geometry SVG path builders.
 */

import type { SafeXmlNode } from '@ooxml-renderer/core';

export type PresetAdjustments = Record<string, number>;

function fmt(n: number): string {
  return (Math.round(n * 100) / 100).toString();
}

function regularPolygonPath(w: number, h: number, sides: number, startAngleDeg = -90): string {
  const cx = w / 2;
  const cy = h / 2;
  const rx = w / 2;
  const ry = h / 2;
  const pts: string[] = [];
  for (let i = 0; i < sides; i++) {
    const rad = ((startAngleDeg + (i * 360) / sides) * Math.PI) / 180;
    pts.push(`${i === 0 ? 'M' : 'L'}${fmt(cx + rx * Math.cos(rad))},${fmt(cy + ry * Math.sin(rad))}`);
  }
  return `${pts.join(' ')} Z`;
}

function starPath(w: number, h: number, points: number, innerRatio = 0.382): string {
  const cx = w / 2;
  const cy = h / 2;
  const rx = w / 2;
  const ry = h / 2;
  const pts: string[] = [];
  for (let i = 0; i < points * 2; i++) {
    const ratio = i % 2 === 0 ? 1 : innerRatio;
    const rad = ((-90 + (i * 180) / points) * Math.PI) / 180;
    pts.push(
      `${i === 0 ? 'M' : 'L'}${fmt(cx + rx * ratio * Math.cos(rad))},${fmt(cy + ry * ratio * Math.sin(rad))}`,
    );
  }
  return `${pts.join(' ')} Z`;
}

export function presetGeometryToSvgPath(
  preset: string,
  w: number,
  h: number,
  adjustments: PresetAdjustments = {},
): string {
  const minDim = Math.min(w, h);
  switch (preset) {
    case 'roundRect': {
      const adj = adjustments.adj ?? 16667;
      const r = Math.min(w / 2, h / 2, (minDim * adj) / 100000);
      return `M${fmt(r)},0 H${fmt(w - r)} A${fmt(r)},${fmt(r)} 0 0 1 ${fmt(w)},${fmt(r)} V${fmt(h - r)} A${fmt(r)},${fmt(r)} 0 0 1 ${fmt(w - r)},${fmt(h)} H${fmt(r)} A${fmt(r)},${fmt(r)} 0 0 1 0,${fmt(h - r)} V${fmt(r)} A${fmt(r)},${fmt(r)} 0 0 1 ${fmt(r)},0 Z`;
    }
    case 'ellipse': {
      const rx = w / 2;
      const ry = h / 2;
      return `M${fmt(rx)},0 A${fmt(rx)},${fmt(ry)} 0 1 1 ${fmt(rx)},${fmt(h)} A${fmt(rx)},${fmt(ry)} 0 1 1 ${fmt(rx)},0 Z`;
    }
    case 'donut': {
      const adj = Math.max(0, Math.min(50000, adjustments.adj ?? 25000));
      const dr = (minDim * adj) / 100000;
      const rx = w / 2;
      const ry = h / 2;
      const irx = Math.max(0, rx - dr);
      const iry = Math.max(0, ry - dr);
      return (
        `M${fmt(rx)},0 A${fmt(rx)},${fmt(ry)} 0 1 1 ${fmt(rx)},${fmt(h)} A${fmt(rx)},${fmt(ry)} 0 1 1 ${fmt(rx)},0 Z ` +
        `M${fmt(rx)},${fmt(ry - iry)} A${fmt(irx)},${fmt(iry)} 0 1 0 ${fmt(rx)},${fmt(ry + iry)} A${fmt(irx)},${fmt(iry)} 0 1 0 ${fmt(rx)},${fmt(ry - iry)} Z`
      );
    }
    case 'triangle': {
      const adj = adjustments.adj ?? 50000;
      const topX = (w * adj) / 100000;
      return `M${fmt(topX)},0 L${fmt(w)},${fmt(h)} L0,${fmt(h)} Z`;
    }
    case 'rtTriangle':
      return `M0,0 L${fmt(w)},${fmt(h)} L0,${fmt(h)} Z`;
    case 'diamond':
      return `M${fmt(w / 2)},0 L${fmt(w)},${fmt(h / 2)} L${fmt(w / 2)},${fmt(h)} L0,${fmt(h / 2)} Z`;
    case 'parallelogram': {
      const dx = Math.min(w, (minDim * (adjustments.adj ?? 25000)) / 100000);
      return `M${fmt(dx)},0 L${fmt(w)},0 L${fmt(w - dx)},${fmt(h)} L0,${fmt(h)} Z`;
    }
    case 'trapezoid': {
      const dx = Math.min(w / 2, (minDim * (adjustments.adj ?? 25000)) / 100000);
      return `M${fmt(dx)},0 L${fmt(w - dx)},0 L${fmt(w)},${fmt(h)} L0,${fmt(h)} Z`;
    }
    case 'pentagon':
      return regularPolygonPath(w, h, 5);
    case 'hexagon':
      return regularPolygonPath(w, h, 6, 0);
    case 'heptagon':
      return regularPolygonPath(w, h, 7);
    case 'octagon':
      return regularPolygonPath(w, h, 8, 22.5);
    case 'star4':
      return starPath(w, h, 4);
    case 'star5':
      return starPath(w, h, 5);
    case 'star6':
      return starPath(w, h, 6, 0.5);
    case 'rightArrow': {
      const adj1 = (adjustments.adj1 ?? 50000) / 100000;
      const adj2 = (adjustments.adj2 ?? 50000) / 100000;
      const shaftHalf = (h * adj1) / 2;
      const headW = Math.min(w, minDim * adj2);
      const y1 = h / 2 - shaftHalf;
      const y2 = h / 2 + shaftHalf;
      const xHead = w - headW;
      return `M0,${fmt(y1)} L${fmt(xHead)},${fmt(y1)} L${fmt(xHead)},0 L${fmt(w)},${fmt(h / 2)} L${fmt(xHead)},${fmt(h)} L${fmt(xHead)},${fmt(y2)} L0,${fmt(y2)} Z`;
    }
    case 'leftArrow': {
      const adj1 = (adjustments.adj1 ?? 50000) / 100000;
      const adj2 = (adjustments.adj2 ?? 50000) / 100000;
      const shaftHalf = (h * adj1) / 2;
      const headW = Math.min(w, minDim * adj2);
      const y1 = h / 2 - shaftHalf;
      const y2 = h / 2 + shaftHalf;
      return `M0,${fmt(h / 2)} L${fmt(headW)},0 L${fmt(headW)},${fmt(y1)} L${fmt(w)},${fmt(y1)} L${fmt(w)},${fmt(y2)} L${fmt(headW)},${fmt(y2)} L${fmt(headW)},${fmt(h)} Z`;
    }
    case 'upArrow': {
      const adj1 = (adjustments.adj1 ?? 50000) / 100000;
      const adj2 = (adjustments.adj2 ?? 50000) / 100000;
      const shaftHalf = (w * adj1) / 2;
      const headH = Math.min(h, minDim * adj2);
      const x1 = w / 2 - shaftHalf;
      const x2 = w / 2 + shaftHalf;
      return `M${fmt(w / 2)},0 L${fmt(w)},${fmt(headH)} L${fmt(x2)},${fmt(headH)} L${fmt(x2)},${fmt(h)} L${fmt(x1)},${fmt(h)} L${fmt(x1)},${fmt(headH)} L0,${fmt(headH)} Z`;
    }
    case 'downArrow': {
      const adj1 = (adjustments.adj1 ?? 50000) / 100000;
      const adj2 = (adjustments.adj2 ?? 50000) / 100000;
      const shaftHalf = (w * adj1) / 2;
      const headH = Math.min(h, minDim * adj2);
      const x1 = w / 2 - shaftHalf;
      const x2 = w / 2 + shaftHalf;
      const yHead = h - headH;
      return `M${fmt(x1)},0 L${fmt(x2)},0 L${fmt(x2)},${fmt(yHead)} L${fmt(w)},${fmt(yHead)} L${fmt(w / 2)},${fmt(h)} L0,${fmt(yHead)} L${fmt(x1)},${fmt(yHead)} Z`;
    }
    case 'plus': {
      const thick = (minDim * (adjustments.adj ?? 25000)) / 100000;
      const x1 = (w - thick) / 2;
      const x2 = x1 + thick;
      const y1 = (h - thick) / 2;
      const y2 = y1 + thick;
      return `M0,${fmt(y1)} H${fmt(x1)} V0 H${fmt(x2)} V${fmt(y1)} H${fmt(w)} V${fmt(y2)} H${fmt(x2)} V${fmt(h)} H${fmt(x1)} V${fmt(y2)} H0 Z`;
    }
    case 'line':
    case 'straightConnector1':
      return `M0,0 L${fmt(w)},${fmt(h)}`;
    case 'rect':
    default:
      return `M0,0 H${fmt(w)} V${fmt(h)} H0 Z`;
  }
}

export function parsePresetAdjustments(prstGeom: SafeXmlNode): PresetAdjustments {
  const out: PresetAdjustments = {};
  for (const gd of prstGeom.child('avLst').children('gd')) {
    const name = gd.attr('name');
    const fmla = gd.attr('fmla') ?? '';
    const match = /^val\s+(-?\d+)$/.exec(fmla.trim());
    if (name && match) {
      out[name] = Number.parseInt(match[1], 10);
    }
  }
  return out;
}

/** Convert numeric DrawingML a:custGeom/a:pathLst into SVG path strings. */
export function customGeometryToSvgPaths(custGeom: SafeXmlNode, w: number, h: number): string[] {
  const paths: string[] = [];
  for (const pathNode of custGeom.child('pathLst').children('path')) {
    const pw = pathNode.numAttr('w') ?? (w || 1);
    const ph = pathNode.numAttr('h') ?? (h || 1);
    const sx = pw > 0 ? w / pw : 1;
    const sy = ph > 0 ? h / ph : 1;
    const cmds: string[] = [];
    for (const cmd of pathNode.children()) {
      switch (cmd.localName) {
        case 'moveTo': {
          const pt = cmd.child('pt');
          cmds.push(`M${fmt((pt.numAttr('x') ?? 0) * sx)},${fmt((pt.numAttr('y') ?? 0) * sy)}`);
          break;
        }
        case 'lnTo': {
          const pt = cmd.child('pt');
          cmds.push(`L${fmt((pt.numAttr('x') ?? 0) * sx)},${fmt((pt.numAttr('y') ?? 0) * sy)}`);
          break;
        }
        case 'quadBezTo': {
          const pts = cmd.children('pt');
          if (pts.length >= 2) {
            cmds.push(
              `Q${fmt((pts[0].numAttr('x') ?? 0) * sx)},${fmt((pts[0].numAttr('y') ?? 0) * sy)} ${fmt((pts[1].numAttr('x') ?? 0) * sx)},${fmt((pts[1].numAttr('y') ?? 0) * sy)}`,
            );
          }
          break;
        }
        case 'cubicBezTo': {
          const pts = cmd.children('pt');
          if (pts.length >= 3) {
            cmds.push(
              `C${fmt((pts[0].numAttr('x') ?? 0) * sx)},${fmt((pts[0].numAttr('y') ?? 0) * sy)} ${fmt((pts[1].numAttr('x') ?? 0) * sx)},${fmt((pts[1].numAttr('y') ?? 0) * sy)} ${fmt((pts[2].numAttr('x') ?? 0) * sx)},${fmt((pts[2].numAttr('y') ?? 0) * sy)}`,
            );
          }
          break;
        }
        case 'close':
          cmds.push('Z');
          break;
        default:
          break;
      }
    }
    if (cmds.length > 0) paths.push(cmds.join(' '));
  }
  return paths;
}
