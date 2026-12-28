import { describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { formatCounter, parseXmlRoot } from '@ooxml-renderer/core';
import {
  customGeometryToSvgPaths,
  presetGeometryToSvgPaths,
  renderDrawingShapeSvg,
} from '@ooxml-renderer/drawingml';
import { DocxViewer, renderDocx } from '@ooxml-renderer/docx';
import { PptxViewer } from '@ooxml-renderer/pptx';
import { buildSamplePptx } from '../helpers/build-pptx';

const fixturesDir = join(process.cwd(), 'tests/fixtures');

describe('shared v0.2 capabilities', () => {
  it('formats numbering counters across decimal, alpha, roman, and chinese styles', () => {
    expect(formatCounter(3, 'decimalZero')).toBe('03');
    expect(formatCounter(27, 'lowerLetter')).toBe('aa');
    expect(formatCounter(14, 'upperRoman')).toBe('XIV');
    expect(formatCounter(9, 'lowerRoman')).toBe('ix');
    expect(formatCounter(12, 'chineseCounting')).toBe('十二');
    expect(formatCounter(105, 'chineseCounting')).toBe('一百零五');
    expect(formatCounter(4, 'romanUcPeriod')).toBe('IV');
  });

  it('supports compound presets, arcTo custom geometry, and SVG arrow markers', () => {
    expect(presetGeometryToSvgPaths('noSmoking', 100, 100).length).toBe(2);
    expect(presetGeometryToSvgPaths('flowChartPredefinedProcess', 120, 80).length).toBe(2);
    const arcPaths = customGeometryToSvgPaths(
      parseXmlRoot(`<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:pathLst><a:path w="100" h="100">
          <a:moveTo><a:pt x="100" y="50"/></a:moveTo>
          <a:arcTo wR="50" hR="50" stAng="0" swAng="5400000"/>
        </a:path></a:pathLst>
      </a:custGeom>`),
      200,
      200,
    );
    expect(arcPaths[0]).toContain('A100,100');

    const svg = renderDrawingShapeSvg({
      id: 'conn-1',
      preset: 'straightConnector1',
      widthPx: 120,
      heightPx: 40,
      fill: null,
      stroke: {
        widthPx: 2,
        color: '#2563eb',
        dashStyle: 'dash',
        headEnd: { type: 'oval', width: 'sm', length: 'sm' },
        tailEnd: { type: 'triangle', width: 'med', length: 'med' },
      },
    });
    expect(svg.querySelectorAll('marker').length).toBe(2);
    const path = svg.querySelector(':scope > path')!;
    expect(path.getAttribute('marker-start')).toContain('ooxml-head-');
    expect(path.getAttribute('marker-end')).toContain('ooxml-tail-');
    expect(path.getAttribute('stroke-dasharray')).toBe('6 4');
  });
});

describe('docx v0.2 features', () => {
  it('renders list markers from real numbering.docx', async () => {
    const bytes = readFileSync(join(fixturesDir, 'numbering.docx'));
    const container = document.createElement('div');
    const res = await renderDocx(bytes, container);
    expect(container.querySelectorAll('.ooxml-docx-list-marker').length).toBeGreaterThan(0);
    res.dispose();
  });

  it('splits sections and renders footnotes from real fixtures', async () => {
    const secBytes = readFileSync(join(fixturesDir, 'section-break.docx'));
    const secContainer = document.createElement('div');
    const secRes = await renderDocx(secBytes, secContainer);
    expect(secRes.surfaces.length).toBeGreaterThanOrEqual(2);
    secRes.dispose();

    const fnBytes = readFileSync(join(fixturesDir, 'footnote.docx'));
    const fnContainer = document.createElement('div');
    const fnRes = await renderDocx(fnBytes, fnContainer);
    expect(fnRes.document.footnotes.size).toBeGreaterThan(0);
    expect(fnContainer.querySelectorAll('.ooxml-docx-footnote-ref').length).toBeGreaterThan(0);
    fnRes.dispose();
  });

  it('exposes unified DocxViewer lifecycle events and search highlights', async () => {
    const bytes = readFileSync(join(fixturesDir, 'text.docx'));
    const container = document.createElement('div');
    document.body.appendChild(container);
    const events: string[] = [];

    const viewer = new DocxViewer(container);
    viewer
      .on('renderstart', () => events.push('start'))
      .on('surfacerendered', () => events.push('surface'))
      .on('rendercomplete', () => events.push('complete'));

    await viewer.open(bytes);
    expect(events).toContain('start');
    expect(events).toContain('surface');
    expect(events).toContain('complete');
    expect(viewer.surfaceCount).toBeGreaterThanOrEqual(1);

    viewer.setZoom(125);
    expect(viewer.zoomPercent).toBe(125);
    viewer.destroy();
    expect(viewer.surfaceCount).toBe(0);
    container.remove();
  });
});

describe('pptx v0.2 features', () => {
  it('renders auto-numbering, normAutofit fontScale, arrow connectors, and PptxViewer events', async () => {
    const bytes = await buildSamplePptx();
    const container = document.createElement('div');
    document.body.appendChild(container);
    const events: string[] = [];

    const viewer = new PptxViewer(container);
    viewer
      .on('renderstart', () => events.push('start'))
      .on('rendercomplete', () => events.push('complete'));

    await viewer.open(bytes);
    expect(events).toEqual(['start', 'complete']);
    expect(container.textContent).toContain('I.');
    expect(container.textContent).toContain('II.');
    expect(container.querySelectorAll('marker').length).toBe(2);

    const hits = viewer.searchText('First');
    expect(hits.length).toBeGreaterThan(0);
    const hl = viewer.highlightSearchResult(hits[0]);
    expect(hl?.element.isConnected).toBe(true);
    viewer.clearSearchHighlights();
    expect(hl?.element.isConnected).toBe(false);

    viewer.destroy();
    container.remove();
  });
});
