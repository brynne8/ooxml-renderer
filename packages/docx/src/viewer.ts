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
    return this.openDocument(input, options, parseDocx, renderDocxDocument, (doc) => {
      this.documentModel = doc;
    });
  }
}
