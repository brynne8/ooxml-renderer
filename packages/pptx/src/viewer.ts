/**
 * High-level PPTX viewer implementing @ooxml-renderer/viewer-kit BaseDocumentViewer.
 */

import { BaseDocumentViewer } from '@ooxml-renderer/viewer-kit';
import type { PptxPresentation } from './model';
import { parsePptx, type PptxParseOptions } from './parser';
import { renderPptxPresentation, type PptxRenderOptions, type PptxRenderResult } from './renderer';

export class PptxViewer extends BaseDocumentViewer {
  private presentationModel: PptxPresentation | null = null;

  get presentationData(): PptxPresentation | null {
    return this.presentationModel;
  }

  static async open(
    input: ArrayBuffer | Uint8Array | Blob,
    container: HTMLElement,
    options: PptxParseOptions & PptxRenderOptions = {},
  ): Promise<PptxViewer> {
    const viewer = new PptxViewer(container);
    await viewer.open(input, options);
    return viewer;
  }

  async open(
    input: ArrayBuffer | Uint8Array | Blob,
    options: PptxParseOptions & PptxRenderOptions = {},
  ): Promise<PptxRenderResult> {
    this.destroy();
    this.rendering = true;
    this.emit('renderstart', undefined);
    try {
      const presentation = await parsePptx(input, options);
      this.presentationModel = presentation;
      const res = await renderPptxPresentation(presentation, this.container, options);
      this.result = res;
      this.currentIndex = 0;
      for (const s of res.surfaces) {
        this.emit('surfacerendered', { index: s.index, element: s.element });
      }
      this.emit('surfacechange', { index: 0 });
      this.emit('rendercomplete', { surfaceCount: res.surfaces.length });
      return res;
    } catch (error) {
      this.emit('error', { error });
      throw error;
    } finally {
      this.rendering = false;
    }
  }
}
