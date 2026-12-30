/**
 * Shared DrawingML SVG shape renderer used by both @ooxml-renderer/docx and @ooxml-renderer/pptx.
 * Handles gradients (linear/radial), compound even-odd paths, dash styles, arrow markers, and outer shadows.
 */

import type { OuterShadowEffect } from './effects';
import { outerShadowToCssDropShadow } from './effects';
import type { DrawingFill, DrawingStroke, LineEndMarker } from './fill';
import {
  isCompoundPreset,
  presetGeometryToSvgPaths,
  type PresetAdjustments,
} from './geometry';
import {
  getOoxmlPresetShapePaths,
  type OoxmlPresetPathFill,
} from './ooxml-geometry-runtime';

const SVG_NS = 'http://www.w3.org/2000/svg';

export interface RenderShapeSvgOptions {
  id: string;
  preset: string;
  widthPx: number;
  heightPx: number;
  adjustments?: PresetAdjustments;
  customPaths?: readonly string[];
  fill: DrawingFill | null;
  stroke: DrawingStroke | null;
  shadow?: OuterShadowEffect | null;
}

function dashArrayFor(style: string | undefined): string | null {
  switch (style) {
    case 'dot':
    case 'sysDot':
      return '2 3';
    case 'dash':
    case 'sysDash':
      return '6 4';
    case 'lgDash':
      return '10 4';
    case 'dashDot':
    case 'sysDashDot':
      return '6 3 2 3';
    case 'lgDashDot':
      return '10 3 2 3';
    case 'lgDashDotDot':
      return '10 3 2 3 2 3';
    default:
      return null;
  }
}

function markerScale(size: LineEndMarker['width']): number {
  return size === 'sm' ? 3 : size === 'lg' ? 6 : 4;
}

function createLineEndMarker(
  defs: SVGDefsElement,
  markerId: string,
  spec: LineEndMarker,
  color: string,
  isHead: boolean,
): void {
  const s = markerScale(spec.width);
  const len = markerScale(spec.length) * 1.4;
  const marker = document.createElementNS(SVG_NS, 'marker');
  marker.setAttribute('id', markerId);
  marker.setAttribute('viewBox', `0 0 ${len} ${s * 2}`);
  marker.setAttribute('refX', isHead ? '0' : String(len));
  marker.setAttribute('refY', String(s));
  marker.setAttribute('markerWidth', String(len));
  marker.setAttribute('markerHeight', String(s * 2));
  marker.setAttribute('orient', 'auto');

  const shape = document.createElementNS(
    SVG_NS,
    spec.type === 'oval' ? 'circle' : 'path',
  );
  if (spec.type === 'oval') {
    shape.setAttribute('cx', String(len / 2));
    shape.setAttribute('cy', String(s));
    shape.setAttribute('r', String(Math.min(len, s * 2) / 2));
  } else if (spec.type === 'diamond') {
    shape.setAttribute('d', `M0,${s} L${len / 2},0 L${len},${s} L${len / 2},${s * 2} Z`);
  } else if (spec.type === 'stealth') {
    shape.setAttribute(
      'd',
      isHead
        ? `M${len},0 L0,${s} L${len},${s * 2} L${len * 0.72},${s} Z`
        : `M0,0 L${len},${s} L0,${s * 2} L${len * 0.28},${s} Z`,
    );
  } else if (spec.type === 'arrow') {
    shape.setAttribute(
      'd',
      isHead ? `M${len},0 L0,${s} L${len},${s * 2}` : `M0,0 L${len},${s} L0,${s * 2}`,
    );
    shape.setAttribute('fill', 'none');
    shape.setAttribute('stroke', color);
    shape.setAttribute('stroke-width', '1.2');
  } else {
    shape.setAttribute(
      'd',
      isHead ? `M${len},0 L0,${s} L${len},${s * 2} Z` : `M0,0 L${len},${s} L0,${s * 2} Z`,
    );
  }
  if (spec.type !== 'arrow') {
    shape.setAttribute('fill', color);
  }
  marker.appendChild(shape);
  defs.appendChild(marker);
}

export function renderDrawingShapeSvg(options: RenderShapeSvgOptions): SVGSVGElement {
  const w = Math.max(1, options.widthPx);
  const h = Math.max(1, options.heightPx);
  const safeId = options.id.replace(/[^a-zA-Z0-9_-]/g, '_');

  const svg = document.createElementNS(SVG_NS, 'svg');
  svg.setAttribute('viewBox', `0 0 ${w} ${h}`);
  svg.setAttribute('width', String(w));
  svg.setAttribute('height', String(h));
  svg.style.position = 'absolute';
  svg.style.inset = '0';
  svg.style.overflow = 'visible';

  if (options.shadow) {
    svg.style.filter = outerShadowToCssDropShadow(options.shadow);
  }

  let defs: SVGDefsElement | null = null;
  const ensureDefs = (): SVGDefsElement => {
    if (!defs) {
      defs = document.createElementNS(SVG_NS, 'defs');
      svg.appendChild(defs);
    }
    return defs;
  };

  let fillAttr = 'none';
  if (options.fill?.kind === 'solid') {
    fillAttr = options.fill.color;
  } else if (options.fill?.kind === 'gradient' && options.fill.stops.length > 0) {
    const gradId = `ooxml-grad-${safeId}`;
    const grad = document.createElementNS(
      SVG_NS,
      options.fill.radial ? 'radialGradient' : 'linearGradient',
    );
    grad.setAttribute('id', gradId);
    if (!options.fill.radial) {
      const rad = (options.fill.angleDeg * Math.PI) / 180;
      grad.setAttribute('x1', `${50 - Math.cos(rad) * 50}%`);
      grad.setAttribute('y1', `${50 - Math.sin(rad) * 50}%`);
      grad.setAttribute('x2', `${50 + Math.cos(rad) * 50}%`);
      grad.setAttribute('y2', `${50 + Math.sin(rad) * 50}%`);
    }
    for (const stop of options.fill.stops) {
      const s = document.createElementNS(SVG_NS, 'stop');
      s.setAttribute('offset', `${Math.round(stop.position * 1000) / 10}%`);
      s.setAttribute('stop-color', stop.color);
      grad.appendChild(s);
    }
    ensureDefs().appendChild(grad);
    fillAttr = `url(#${gradId})`;
  }

  let headMarkerId: string | undefined;
  let tailMarkerId: string | undefined;
  if (options.stroke?.headEnd) {
    headMarkerId = `ooxml-head-${safeId}`;
    createLineEndMarker(
      ensureDefs(),
      headMarkerId,
      options.stroke.headEnd,
      options.stroke.color,
      true,
    );
  }
  if (options.stroke?.tailEnd) {
    tailMarkerId = `ooxml-tail-${safeId}`;
    createLineEndMarker(
      ensureDefs(),
      tailMarkerId,
      options.stroke.tailEnd,
      options.stroke.color,
      false,
    );
  }

  const isLine =
    options.preset === 'line' ||
    options.preset === 'straightConnector1' ||
    options.preset === 'curvedConnector2' ||
    options.preset === 'curvedConnector3' ||
    options.preset === 'bentConnector2' ||
    options.preset === 'bentConnector3';
  const compound = isCompoundPreset(options.preset);

  // Prefer the compiled ECMA-376 preset geometry runtime (28 flowcharts + donut)
  // before falling back to handwritten preset paths.
  const compiledPaths = !options.customPaths?.length
    ? getOoxmlPresetShapePaths(
        options.preset,
        w,
        h,
        options.adjustments ? new Map(Object.entries(options.adjustments)) : undefined,
      )
    : null;

  if (compiledPaths && compiledPaths.length > 0) {
    const shadeFill = (mode: OoxmlPresetPathFill): string => {
      if (mode === 'none') return 'none';
      if (fillAttr === 'none' || fillAttr.startsWith('url(')) return fillAttr;
      return fillAttr;
    };
    compiledPaths.forEach((rec, idx) => {
      const pathEl = document.createElementNS(SVG_NS, 'path');
      pathEl.setAttribute('d', rec.d);
      pathEl.setAttribute('fill', shadeFill(rec.fill));
      if (options.preset === 'donut') {
        pathEl.setAttribute('fill-rule', 'evenodd');
      }
      if (rec.stroke && options.stroke) {
        pathEl.setAttribute('stroke', options.stroke.color);
        pathEl.setAttribute('stroke-width', String(options.stroke.widthPx));
        const dash = dashArrayFor(options.stroke.dashStyle);
        if (dash) pathEl.setAttribute('stroke-dasharray', dash);
        if (headMarkerId && idx === 0) pathEl.setAttribute('marker-start', `url(#${headMarkerId})`);
        if (tailMarkerId && idx === compiledPaths.length - 1) {
          pathEl.setAttribute('marker-end', `url(#${tailMarkerId})`);
        }
      }
      svg.appendChild(pathEl);
    });
    return svg;
  }

  const paths = options.customPaths?.length
    ? options.customPaths
    : presetGeometryToSvgPaths(options.preset, w, h, options.adjustments);

  paths.forEach((d, idx) => {
    const pathEl = document.createElementNS(SVG_NS, 'path');
    pathEl.setAttribute('d', d);
    // Secondary decoration paths on flowcharts (e.g. inner bars) stay unfilled.
    const isAccentStrokeOnly =
      idx > 0 &&
      (options.preset === 'flowChartPredefinedProcess' ||
        options.preset === 'flowChartInternalStorage');
    pathEl.setAttribute('fill', isLine || isAccentStrokeOnly ? 'none' : fillAttr);
    if (compound && !isAccentStrokeOnly) {
      pathEl.setAttribute('fill-rule', 'evenodd');
    }
    if (options.stroke) {
      pathEl.setAttribute('stroke', options.stroke.color);
      pathEl.setAttribute('stroke-width', String(options.stroke.widthPx));
      const dash = dashArrayFor(options.stroke.dashStyle);
      if (dash) pathEl.setAttribute('stroke-dasharray', dash);
      if (headMarkerId && idx === 0) pathEl.setAttribute('marker-start', `url(#${headMarkerId})`);
      if (tailMarkerId && idx === paths.length - 1) {
        pathEl.setAttribute('marker-end', `url(#${tailMarkerId})`);
      }
    }
    svg.appendChild(pathEl);
  });

  return svg;
}
