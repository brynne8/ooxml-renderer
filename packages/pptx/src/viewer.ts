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
    return this.openDocument(input, options, parsePptx, renderPptxPresentation, (presentation) => {
      this.presentationModel = presentation;
    });
  }
}
