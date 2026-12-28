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
        hasSourceMap: boolean;
      }>;
      renderSamplePptx(): Promise<{
        format: string;
        surfaceCount: number;
        svgPathCount: number;
        mathCount: number;
        searchHits: number;
        overlayConnected: boolean;
        hiddenAbsent: boolean;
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
      mathCount: container.querySelectorAll('math').length,
      searchHits: hits.length,
      overlayConnected,
      hiddenAbsent: !container.textContent?.includes('SECRET_HIDDEN_SHAPE'),
    };
  },
};
