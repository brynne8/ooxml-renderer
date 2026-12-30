import { renderDocx } from '@ooxml-renderer/docx';
import { renderPptx } from '@ooxml-renderer/pptx';
import { buildSamplePptx } from '../helpers/build-pptx';

declare global {
  interface Window {
    ooxmlHarness: {
      renderDocxUrl(url: string): Promise<{
        format: string;
        surfaceCount: number;
        tableCount: number;
        mathCount: number;
        imgCount: number;
        markerCount: number;
        footnoteCount: number;
        hasSourceMap: boolean;
      }>;
      renderSamplePptx(): Promise<{
        format: string;
        surfaceCount: number;
        svgPathCount: number;
        markerCount: number;
        mathCount: number;
        searchHits: number;
        hasRomanAutoNum: boolean;
        overlayConnected: boolean;
        hiddenAbsent: boolean;
      }>;
      renderPptxUrl(url: string): Promise<{
        format: string;
        surfaceCount: number;
        svgPathCount: number;
        imgCount: number;
      }>;
    };
  }
}

window.ooxmlHarness = {
  async renderDocxUrl(url: string) {
    const resp = await fetch(url);
    const buf = await resp.arrayBuffer();
    const container = document.getElementById('root')!;
    const result = await renderDocx(buf, container);
    const firstPath = result.surfaces[0]?.paths[0];
    const hasSourceMap = firstPath ? result.sourceMap.elementsFor(firstPath).length > 0 : false;
    const summary = {
      format: result.format,
      surfaceCount: result.surfaces.length,
      tableCount: container.querySelectorAll('table').length,
      mathCount: container.querySelectorAll('math').length,
      imgCount: container.querySelectorAll('img').length,
      markerCount: container.querySelectorAll('.ooxml-docx-list-marker').length,
      footnoteCount: container.querySelectorAll('.ooxml-docx-footnotes').length,
      hasSourceMap,
    };
    return summary;
  },

  async renderSamplePptx() {
    const bytes = await buildSamplePptx({ includeExternalImage: true });
    const container = document.getElementById('root')!;
    const result = await renderPptx(bytes, container, { externalMedia: 'block' });
    const hits = result.searchText('Universal OOXML');
    const anchor = hits[0] ? result.sourceMap.elementsFor(hits[0].path)[0] : undefined;
    let overlayConnected = false;
    if (anchor) {
      const badge = document.createElement('div');
      badge.textContent = 'WebKit Overlay';
      const handle = result.overlay.attach(anchor, badge, { placement: 'right' });
      overlayConnected = handle.element.isConnected;
    }
    return {
      format: result.format,
      surfaceCount: result.surfaces.length,
      svgPathCount: container.querySelectorAll('svg path').length,
      markerCount: container.querySelectorAll('svg marker').length,
      mathCount: container.querySelectorAll('math').length,
      searchHits: hits.length,
      hasRomanAutoNum: Boolean(container.textContent?.includes('I.') && container.textContent?.includes('II.')),
      overlayConnected,
      hiddenAbsent: !container.textContent?.includes('SECRET_HIDDEN_SHAPE'),
    };
  },

  async renderPptxUrl(url: string) {
    const resp = await fetch(url);
    const buf = await resp.arrayBuffer();
    const container = document.getElementById('root')!;
    const result = await renderPptx(buf, container, { externalMedia: 'block' });
    document.querySelectorAll<HTMLElement>('.ooxml-overlay-layer').forEach((el) => {
      el.style.display = 'none';
      el.innerHTML = '';
    });
    return {
      format: result.format,
      surfaceCount: result.surfaces.length,
      svgPathCount: container.querySelectorAll('svg path').length,
      imgCount: container.querySelectorAll('img').length,
    };
  },
};
