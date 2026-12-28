/**
 * Shared viewer contract implemented by both @ooxml-renderer/docx and @ooxml-renderer/pptx.
 */

export type FitMode = 'contain' | 'none';
export type DocumentFormat = 'docx' | 'pptx';

export interface SurfaceHandle {
  /** Zero-based page (docx) or slide (pptx) index. */
  index: number;
  element: HTMLElement;
  widthPx: number;
  heightPx: number;
  paths: string[];
}

export interface SourceMap {
  elementsFor(path: string): HTMLElement[];
  pathFor(element: HTMLElement): string | null;
}

export interface OverlayAttachOptions {
  className?: string;
  placement?: 'right' | 'left' | 'over';
  offsetX?: number;
  offsetY?: number;
}

export interface OverlayHandle {
  element: HTMLElement;
  anchor: HTMLElement;
  update(): void;
  dispose(): void;
}

export interface OverlayLayer {
  attach(anchor: HTMLElement, content: HTMLElement, options?: OverlayAttachOptions): OverlayHandle;
  clear(): void;
  dispose(): void;
}

export interface TextBounds {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface TextIndexEntry {
  surfaceIndex: number;
  path: string;
  kind: string;
  text: string;
  bounds?: TextBounds;
}

export interface TextSearchOptions {
  matchCase?: boolean;
  wholeWord?: boolean;
  snippetRadius?: number;
}

export interface TextSearchResult {
  surfaceIndex: number;
  path: string;
  kind: string;
  text: string;
  matchStart: number;
  matchEnd: number;
  snippet: string;
  bounds?: TextBounds;
}

export interface FontFaceConfig {
  family: string;
  source: string | BufferSource;
  descriptors?: FontFaceDescriptors;
}

export interface RenderResultBase {
  format: DocumentFormat;
  surfaces: SurfaceHandle[];
  sourceMap: SourceMap;
  overlay: OverlayLayer;
  searchText(query: string | RegExp, options?: TextSearchOptions): TextSearchResult[];
  dispose(): void;
}

export interface DocumentViewerEventMap {
  renderstart: CustomEvent<void>;
  rendercomplete: CustomEvent<{ surfaceCount: number }>;
  surfacechange: CustomEvent<{ index: number }>;
  surfacerendered: CustomEvent<{ index: number; element: HTMLElement }>;
  error: CustomEvent<{ index?: number; error: unknown }>;
}
