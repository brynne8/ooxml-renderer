/**
 * Shared DrawingML preset & custom geometry SVG path builders.
 * Supports single-path and compound multi-path presets (e.g. donut, noSmoking)
 * as well as numeric custom geometry including moveTo/lnTo/quadBezTo/cubicBezTo/arcTo/close.
 */

import { angleToDeg, type SafeXmlNode } from '@ooxml-renderer/core';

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

/**
 * Returns one or more SVG path strings for a DrawingML preset geometry.
 * Compound shapes (donut, noSmoking, flowChartInternalStorage, etc.) return multiple
 * paths or subpaths intended to be rendered with `fill-rule="evenodd"`.
 */
export function presetGeometryToSvgPaths(
  preset: string,
  w: number,
  h: number,
  adjustments: PresetAdjustments = {},
): string[] {
  const minDim = Math.min(w, h);
  switch (preset) {
    case 'roundRect':
    case 'flowChartAlternateProcess': {
      const adj = adjustments.adj ?? (preset === 'flowChartAlternateProcess' ? 16667 : 16667);
      const r = Math.min(w / 2, h / 2, (minDim * adj) / 100000);
      return [
        `M${fmt(r)},0 H${fmt(w - r)} A${fmt(r)},${fmt(r)} 0 0 1 ${fmt(w)},${fmt(r)} V${fmt(h - r)} A${fmt(r)},${fmt(r)} 0 0 1 ${fmt(w - r)},${fmt(h)} H${fmt(r)} A${fmt(r)},${fmt(r)} 0 0 1 0,${fmt(h - r)} V${fmt(r)} A${fmt(r)},${fmt(r)} 0 0 1 ${fmt(r)},0 Z`,
      ];
    }
    case 'flowChartTerminator': {
      const rx = Math.min(w / 2, h / 2);
      const ry = h / 2;
      return [
        `M${fmt(rx)},0 H${fmt(w - rx)} A${fmt(rx)},${fmt(ry)} 0 0 1 ${fmt(w)},${fmt(ry)} A${fmt(rx)},${fmt(ry)} 0 0 1 ${fmt(w - rx)},${fmt(h)} H${fmt(rx)} A${fmt(rx)},${fmt(ry)} 0 0 1 0,${fmt(ry)} A${fmt(rx)},${fmt(ry)} 0 0 1 ${fmt(rx)},0 Z`,
      ];
    }
    case 'ellipse':
    case 'flowChartConnector': {
      const rx = w / 2;
      const ry = h / 2;
      return [
        `M${fmt(rx)},0 A${fmt(rx)},${fmt(ry)} 0 1 1 ${fmt(rx)},${fmt(h)} A${fmt(rx)},${fmt(ry)} 0 1 1 ${fmt(rx)},0 Z`,
      ];
    }
    case 'donut': {
      const adj = Math.max(0, Math.min(50000, adjustments.adj ?? 25000));
      const dr = (minDim * adj) / 100000;
      const rx = w / 2;
      const ry = h / 2;
      const irx = Math.max(0, rx - dr);
      const iry = Math.max(0, ry - dr);
      return [
        `M${fmt(rx)},0 A${fmt(rx)},${fmt(ry)} 0 1 1 ${fmt(rx)},${fmt(h)} A${fmt(rx)},${fmt(ry)} 0 1 1 ${fmt(rx)},0 Z ` +
          `M${fmt(rx)},${fmt(ry - iry)} A${fmt(irx)},${fmt(iry)} 0 1 0 ${fmt(rx)},${fmt(ry + iry)} A${fmt(irx)},${fmt(iry)} 0 1 0 ${fmt(rx)},${fmt(ry - iry)} Z`,
      ];
    }
    case 'noSmoking': {
      // Exact Word ring + diagonal bar geometry (from docx-renderer preset-geometry.ts)
      // scaled from 21600x21600 normalized space.
      const sx = w / 21600;
      const sy = h / 21600;
      const p = (x: number, y: number): string => `${fmt(x * sx)},${fmt(y * sy)}`;
      return [
        `M${p(0, 10800)} A${fmt(10800 * sx)},${fmt(10800 * sy)} 0 1,0 ${p(21600, 10800)} A${fmt(10800 * sx)},${fmt(10800 * sy)} 0 1,0 ${p(0, 10800)} Z ` +
          `M${p(2160, 10800)} A${fmt(8640 * sx)},${fmt(6480 * sy)} 0 1,0 ${p(19440, 10800)} A${fmt(8640 * sx)},${fmt(6480 * sy)} 0 1,0 ${p(2160, 10800)} Z`,
        `M${p(4545, 1995)} L${p(19605, 17055)} L${p(17055, 19605)} L${p(1995, 4545)} Z`,
      ];
    }
    case 'triangle':
      return [`M${fmt((w * (adjustments.adj ?? 50000)) / 100000)},0 L${fmt(w)},${fmt(h)} L0,${fmt(h)} Z`];
    case 'rtTriangle':
      return [`M0,0 L${fmt(w)},${fmt(h)} L0,${fmt(h)} Z`];
    case 'diamond':
    case 'flowChartDecision':
      return [`M${fmt(w / 2)},0 L${fmt(w)},${fmt(h / 2)} L${fmt(w / 2)},${fmt(h)} L0,${fmt(h / 2)} Z`];
    case 'parallelogram':
    case 'flowChartInputOutput': {
      const dx = Math.min(w, (minDim * (adjustments.adj ?? 25000)) / 100000);
      return [`M${fmt(dx)},0 L${fmt(w)},0 L${fmt(w - dx)},${fmt(h)} L0,${fmt(h)} Z`];
    }
    case 'trapezoid':
    case 'flowChartManualOperation': {
      const dx = Math.min(w / 2, (minDim * (adjustments.adj ?? 25000)) / 100000);
      return preset === 'flowChartManualOperation'
        ? [`M0,0 H${fmt(w)} L${fmt(w - dx)},${fmt(h)} H${fmt(dx)} Z`]
        : [`M${fmt(dx)},0 L${fmt(w - dx)},0 L${fmt(w)},${fmt(h)} L0,${fmt(h)} Z`];
    }
    case 'flowChartPreparation': {
      const dx = Math.min(w / 4, h / 2);
      return [`M${fmt(dx)},0 H${fmt(w - dx)} L${fmt(w)},${fmt(h / 2)} L${fmt(w - dx)},${fmt(h)} H${fmt(dx)} L0,${fmt(h / 2)} Z`];
    }
    case 'flowChartPredefinedProcess': {
      const dx = w * 0.125;
      return [
        `M0,0 H${fmt(w)} V${fmt(h)} H0 Z`,
        `M${fmt(dx)},0 V${fmt(h)} M${fmt(w - dx)},0 V${fmt(h)}`,
      ];
    }
    case 'flowChartInternalStorage': {
      const dx = w * 0.125;
      const dy = h * 0.125;
      return [
        `M0,0 H${fmt(w)} V${fmt(h)} H0 Z`,
        `M${fmt(dx)},0 V${fmt(h)} M0,${fmt(dy)} H${fmt(w)}`,
      ];
    }
    case 'flowChartDocument': {
      const wave = h * 0.14;
      return [
        `M0,0 H${fmt(w)} V${fmt(h - wave)} Q${fmt(w * 0.75)},${fmt(h - wave * 2.2)} ${fmt(w / 2)},${fmt(h - wave)} T0,${fmt(h - wave)} Z`,
      ];
    }
    case 'flowChartManualInput':
      return [`M0,${fmt(h * 0.2)} L${fmt(w)},0 V${fmt(h)} H0 Z`];
    case 'flowChartOffpageConnector':
      return [`M0,0 H${fmt(w)} V${fmt(h * 0.8)} L${fmt(w / 2)},${fmt(h)} L0,${fmt(h * 0.8)} Z`];
    case 'flowChartMerge':
      return [`M0,0 H${fmt(w)} L${fmt(w / 2)},${fmt(h)} Z`];
    case 'flowChartExtract':
      return [`M${fmt(w / 2)},0 L${fmt(w)},${fmt(h)} H0 Z`];
    case 'flowChartDelay': {
      const rx = w / 2;
      const ry = h / 2;
      return [`M0,0 H${fmt(w / 2)} A${fmt(rx)},${fmt(ry)} 0 0 1 ${fmt(w / 2)},${fmt(h)} H0 Z`];
    }
    case 'flowChartDisplay': {
      const dx = w * 0.16;
      return [`M0,${fmt(h / 2)} L${fmt(dx)},0 H${fmt(w - dx)} Q${fmt(w)},${fmt(h / 2)} ${fmt(w - dx)},${fmt(h)} H${fmt(dx)} Z`];
    }
    case 'homePlate': {
      const dx = Math.min(w, (minDim * (adjustments.adj ?? 50000)) / 100000);
      return [`M0,0 H${fmt(w - dx)} L${fmt(w)},${fmt(h / 2)} L${fmt(w - dx)},${fmt(h)} H0 Z`];
    }
    case 'chevron': {
      const dx = Math.min(w / 2, (minDim * (adjustments.adj ?? 50000)) / 100000);
      return [`M0,0 H${fmt(w - dx)} L${fmt(w)},${fmt(h / 2)} L${fmt(w - dx)},${fmt(h)} H0 L${fmt(dx)},${fmt(h / 2)} Z`];
    }
    case 'pentagon':
      return [regularPolygonPath(w, h, 5)];
    case 'hexagon':
      return [regularPolygonPath(w, h, 6, 0)];
    case 'heptagon':
      return [regularPolygonPath(w, h, 7)];
    case 'octagon':
      return [regularPolygonPath(w, h, 8, 22.5)];
    case 'star4':
      return [starPath(w, h, 4)];
    case 'star5':
      return [starPath(w, h, 5)];
    case 'star6':
      return [starPath(w, h, 6, 0.5)];
    case 'rightArrow': {
      const shaftHalf = (h * (adjustments.adj1 ?? 50000)) / 200000;
      const headW = Math.min(w, (minDim * (adjustments.adj2 ?? 50000)) / 100000);
      const y1 = h / 2 - shaftHalf;
      const y2 = h / 2 + shaftHalf;
      const xHead = w - headW;
      return [`M0,${fmt(y1)} L${fmt(xHead)},${fmt(y1)} L${fmt(xHead)},0 L${fmt(w)},${fmt(h / 2)} L${fmt(xHead)},${fmt(h)} L${fmt(xHead)},${fmt(y2)} L0,${fmt(y2)} Z`];
    }
    case 'leftArrow': {
      const shaftHalf = (h * (adjustments.adj1 ?? 50000)) / 200000;
      const headW = Math.min(w, (minDim * (adjustments.adj2 ?? 50000)) / 100000);
      const y1 = h / 2 - shaftHalf;
      const y2 = h / 2 + shaftHalf;
      return [`M0,${fmt(h / 2)} L${fmt(headW)},0 L${fmt(headW)},${fmt(y1)} L${fmt(w)},${fmt(y1)} L${fmt(w)},${fmt(y2)} L${fmt(headW)},${fmt(y2)} L${fmt(headW)},${fmt(h)} Z`];
    }
    case 'upArrow': {
      const shaftHalf = (w * (adjustments.adj1 ?? 50000)) / 200000;
      const headH = Math.min(h, (minDim * (adjustments.adj2 ?? 50000)) / 100000);
      const x1 = w / 2 - shaftHalf;
      const x2 = w / 2 + shaftHalf;
      return [`M${fmt(w / 2)},0 L${fmt(w)},${fmt(headH)} L${fmt(x2)},${fmt(headH)} L${fmt(x2)},${fmt(h)} L${fmt(x1)},${fmt(h)} L${fmt(x1)},${fmt(headH)} L0,${fmt(headH)} Z`];
    }
    case 'downArrow': {
      const shaftHalf = (w * (adjustments.adj1 ?? 50000)) / 200000;
      const headH = Math.min(h, (minDim * (adjustments.adj2 ?? 50000)) / 100000);
      const x1 = w / 2 - shaftHalf;
      const x2 = w / 2 + shaftHalf;
      const yHead = h - headH;
      return [`M${fmt(x1)},0 L${fmt(x2)},0 L${fmt(x2)},${fmt(yHead)} L${fmt(w)},${fmt(yHead)} L${fmt(w / 2)},${fmt(h)} L0,${fmt(yHead)} L${fmt(x1)},${fmt(yHead)} Z`];
    }
    case 'plus': {
      const thick = (minDim * (adjustments.adj ?? 25000)) / 100000;
      const x1 = (w - thick) / 2;
      const x2 = x1 + thick;
      const y1 = (h - thick) / 2;
      const y2 = y1 + thick;
      return [`M0,${fmt(y1)} H${fmt(x1)} V0 H${fmt(x2)} V${fmt(y1)} H${fmt(w)} V${fmt(y2)} H${fmt(x2)} V${fmt(h)} H${fmt(x1)} V${fmt(y2)} H0 Z`];
    }
    case 'wedgeRectCallout':
      return [`M0,0 H${fmt(w)} V${fmt(h * 0.78)} H${fmt(w * 0.45)} L${fmt(w * 0.25)},${fmt(h)} L${fmt(w * 0.28)},${fmt(h * 0.78)} H0 Z`];
    case 'heart':
      return [
        `M${fmt(w / 2)},${fmt(h * 0.28)} C${fmt(w * 0.5)},${fmt(h * 0.05)} ${fmt(w * 0.1)},${fmt(h * 0.02)} ${fmt(w * 0.1)},${fmt(h * 0.35)} C${fmt(w * 0.1)},${fmt(h * 0.62)} ${fmt(w * 0.5)},${fmt(h * 0.92)} ${fmt(w / 2)},${fmt(h)} C${fmt(w / 2)},${fmt(h * 0.92)} ${fmt(w * 0.9)},${fmt(h * 0.62)} ${fmt(w * 0.9)},${fmt(h * 0.35)} C${fmt(w * 0.9)},${fmt(h * 0.02)} ${fmt(w * 0.5)},${fmt(h * 0.05)} ${fmt(w / 2)},${fmt(h * 0.28)} Z`,
      ];
    case 'curvedConnector3': {
      const adj1 = (adjustments.adj1 ?? 50000) / 100000;
      const mx = w * adj1;
      return [`M0,0 C${fmt(mx)},0 ${fmt(mx)},${fmt(h)} ${fmt(w)},${fmt(h)}`];
    }
    case 'curvedConnector2':
      return [`M0,0 Q${fmt(w)},0 ${fmt(w)},${fmt(h)}`];
    case 'bentConnector3': {
      const adj1 = (adjustments.adj1 ?? 50000) / 100000;
      const mx = w * adj1;
      return [`M0,0 H${fmt(mx)} V${fmt(h)} H${fmt(w)}`];
    }
    case 'bentConnector2':
      return [`M0,0 H${fmt(w)} V${fmt(h)}`];
    case 'line':
    case 'straightConnector1':
      return [`M0,0 L${fmt(w)},${fmt(h)}`];
    case 'flowChartProcess':
    case 'rect':
    default:
      return [`M0,0 H${fmt(w)} V${fmt(h)} H0 Z`];
  }
}

export function presetGeometryToSvgPath(
  preset: string,
  w: number,
  h: number,
  adjustments: PresetAdjustments = {},
): string {
  return presetGeometryToSvgPaths(preset, w, h, adjustments).join(' ');
}

export function isCompoundPreset(preset: string): boolean {
  return (
    preset === 'donut' ||
    preset === 'noSmoking' ||
    preset === 'flowChartPredefinedProcess' ||
    preset === 'flowChartInternalStorage'
  );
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

/** Convert numeric DrawingML a:custGeom/a:pathLst into SVG path strings (including arcTo). */
export function customGeometryToSvgPaths(custGeom: SafeXmlNode, w: number, h: number): string[] {
  const paths: string[] = [];
  for (const pathNode of custGeom.child('pathLst').children('path')) {
    const pw = pathNode.numAttr('w') ?? (w || 1);
    const ph = pathNode.numAttr('h') ?? (h || 1);
    const sx = pw > 0 ? w / pw : 1;
    const sy = ph > 0 ? h / ph : 1;
    const cmds: string[] = [];
    let curX = 0;
    let curY = 0;

    for (const cmd of pathNode.children()) {
      switch (cmd.localName) {
        case 'moveTo': {
          const pt = cmd.child('pt');
          curX = (pt.numAttr('x') ?? 0) * sx;
          curY = (pt.numAttr('y') ?? 0) * sy;
          cmds.push(`M${fmt(curX)},${fmt(curY)}`);
          break;
        }
        case 'lnTo': {
          const pt = cmd.child('pt');
          curX = (pt.numAttr('x') ?? 0) * sx;
          curY = (pt.numAttr('y') ?? 0) * sy;
          cmds.push(`L${fmt(curX)},${fmt(curY)}`);
          break;
        }
        case 'quadBezTo': {
          const pts = cmd.children('pt');
          if (pts.length >= 2) {
            const x1 = (pts[0].numAttr('x') ?? 0) * sx;
            const y1 = (pts[0].numAttr('y') ?? 0) * sy;
            curX = (pts[1].numAttr('x') ?? 0) * sx;
            curY = (pts[1].numAttr('y') ?? 0) * sy;
            cmds.push(`Q${fmt(x1)},${fmt(y1)} ${fmt(curX)},${fmt(curY)}`);
          }
          break;
        }
        case 'cubicBezTo': {
          const pts = cmd.children('pt');
          if (pts.length >= 3) {
            const x1 = (pts[0].numAttr('x') ?? 0) * sx;
            const y1 = (pts[0].numAttr('y') ?? 0) * sy;
            const x2 = (pts[1].numAttr('x') ?? 0) * sx;
            const y2 = (pts[1].numAttr('y') ?? 0) * sy;
            curX = (pts[2].numAttr('x') ?? 0) * sx;
            curY = (pts[2].numAttr('y') ?? 0) * sy;
            cmds.push(`C${fmt(x1)},${fmt(y1)} ${fmt(x2)},${fmt(y2)} ${fmt(curX)},${fmt(curY)}`);
          }
          break;
        }
        case 'arcTo': {
          const rx = Math.abs((cmd.numAttr('wR') ?? 0) * sx);
          const ry = Math.abs((cmd.numAttr('hR') ?? 0) * sy);
          const stAng = angleToDeg(cmd.numAttr('stAng') ?? 0);
          const swAng = angleToDeg(cmd.numAttr('swAng') ?? 0);
          if (rx > 0 && ry > 0) {
            const stRad = (stAng * Math.PI) / 180;
            const endRad = ((stAng + swAng) * Math.PI) / 180;
            const cx = curX - rx * Math.cos(stRad);
            const cy = curY - ry * Math.sin(stRad);
            const endX = cx + rx * Math.cos(endRad);
            const endY = cy + ry * Math.sin(endRad);
            const largeArc = Math.abs(swAng) >= 180 ? 1 : 0;
            const sweep = swAng >= 0 ? 1 : 0;
            cmds.push(`A${fmt(rx)},${fmt(ry)} 0 ${largeArc} ${sweep} ${fmt(endX)},${fmt(endY)}`);
            curX = endX;
            curY = endY;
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
