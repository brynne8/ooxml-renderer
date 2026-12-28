/**
 * High-level DOCX viewer implementing @ooxml-renderer/viewer-kit BaseDocumentViewer.
 */

import { BaseDocumentViewer } from '@ooxml-renderer/viewer-kit';
import type { DocxDocument } from './model';
import { parseDocx, type DocxParseOptions } from './parser';
import { renderDocxDocument, type DocxRenderOptions, type DocxRenderResult } from './renderer';

export class DocxViewer extends BaseDocumentViewer {
  private documentModel: DocxDocument | null = null;

  get documentData(): DocxDocument | null {
    return this.documentModel;
  }

  static async open(
    input: ArrayBuffer | Uint8Array | Blob,
    container: HTMLElement,
    options: DocxParseOptions & DocxRenderOptions = {},
  ): Promise<DocxViewer> {
    const viewer = new DocxViewer(container);
    await viewer.open(input, options);
    return viewer;
  }

  async open(
    input: ArrayBuffer | Uint8Array | Blob,
    options: DocxParseOptions & DocxRenderOptions = {},
  ): Promise<DocxRenderResult> {
    this.destroy();
    this.rendering = true;
    this.emit('renderstart', undefined);
    try {
      const doc = await parseDocx(input, options);
      this.documentModel = doc;
      const res = await renderDocxDocument(doc, this.container, options);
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
