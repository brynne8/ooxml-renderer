/**
 * Shared EventTarget-based viewer base class for both DocxViewer and PptxViewer.
 * Provides consistent lifecycle events, zoom/fit state, search highlights, and disposal.
 */

import type {
  DocumentViewerEventMap,
  FitMode,
  OverlayHandle,
  RenderResultBase,
  TextSearchOptions,
  TextSearchResult,
} from './types';

export interface SearchHighlightOptions {
  className?: string;
  borderColor?: string;
  backgroundColor?: string;
  borderRadius?: number;
  borderWidth?: number;
  padding?: number;
}

export class BaseDocumentViewer extends EventTarget {
  protected result: RenderResultBase | null = null;
  protected rendering = false;
  protected currentIndex = 0;
  protected zoom = 100;
  protected fit: FitMode = 'contain';
  private readonly highlights = new Set<OverlayHandle>();

  constructor(protected readonly container: HTMLElement) {
    super();
  }

  get isRendering(): boolean {
    return this.rendering;
  }

  get surfaceCount(): number {
    return this.result?.surfaces.length ?? 0;
  }

  get currentSurfaceIndex(): number {
    return this.currentIndex;
  }

  get zoomPercent(): number {
    return this.zoom;
  }

  get fitMode(): FitMode {
    return this.fit;
  }

  get activeResult(): RenderResultBase | null {
    return this.result;
  }

  on<K extends keyof DocumentViewerEventMap>(
    type: K,
    listener: (ev: DocumentViewerEventMap[K]) => void,
  ): this {
    this.addEventListener(type, listener as EventListener);
    return this;
  }

  off<K extends keyof DocumentViewerEventMap>(
    type: K,
    listener: (ev: DocumentViewerEventMap[K]) => void,
  ): this {
    this.removeEventListener(type, listener as EventListener);
    return this;
  }

  protected emit<K extends keyof DocumentViewerEventMap>(
    type: K,
    detail: DocumentViewerEventMap[K]['detail'],
  ): void {
    this.dispatchEvent(new CustomEvent(type, { detail }));
  }

  protected async openDocument<TModel, TOptions, TResult extends RenderResultBase>(
    input: ArrayBuffer | Uint8Array | Blob,
    options: TOptions,
    parse: (input: ArrayBuffer | Uint8Array | Blob, options: TOptions) => Promise<TModel>,
    render: (model: TModel, container: HTMLElement, options: TOptions) => Promise<TResult>,
    onModel?: (model: TModel) => void,
  ): Promise<TResult> {
    this.destroy();
    this.rendering = true;
    this.emit('renderstart', undefined);
    try {
      const model = await parse(input, options);
      onModel?.(model);
      const res = await render(model, this.container, options);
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

  searchText(query: string | RegExp, options?: TextSearchOptions): TextSearchResult[] {
    return this.result?.searchText(query, options) ?? [];
  }

  highlightSearchResult(
    match: TextSearchResult,
    options: SearchHighlightOptions = {},
  ): OverlayHandle | null {
    if (!this.result) return null;
    const anchor = this.result.sourceMap.elementsFor(match.path)[0];
    if (!anchor) return null;

    const badge = document.createElement('div');
    badge.className = options.className ?? 'ooxml-search-highlight';
    badge.style.width = '100%';
    badge.style.height = '100%';
    badge.style.boxSizing = 'border-box';
    badge.style.border = `${options.borderWidth ?? 2}px solid ${options.borderColor ?? '#2563eb'}`;
    badge.style.backgroundColor = options.backgroundColor ?? 'rgba(37, 99, 235, 0.16)';
    badge.style.borderRadius = `${options.borderRadius ?? 4}px`;

    const pad = options.padding ?? 2;
    const handle = this.result.overlay.attach(anchor, badge, {
      placement: 'over',
      offsetX: -pad,
      offsetY: -pad,
    });
    this.highlights.add(handle);
    return handle;
  }

  clearSearchHighlights(): void {
    for (const h of [...this.highlights]) h.dispose();
    this.highlights.clear();
  }

  goToSurface(index: number, options: ScrollIntoViewOptions = { behavior: 'smooth' }): void {
    const surface = this.result?.surfaces[index];
    if (!surface) return;
    this.currentIndex = index;
    surface.element.scrollIntoView?.(options);
    this.emit('surfacechange', { index });
  }

  setZoom(percent: number): void {
    this.zoom = Math.max(10, Math.min(400, percent));
    if (!this.result) return;
    const scale = this.zoom / 100;
    for (const s of this.result.surfaces) {
      s.element.style.transform = scale === 1 ? '' : `scale(${scale})`;
      s.element.style.transformOrigin = 'top center';
    }
  }

  setFitMode(mode: FitMode): void {
    this.fit = mode;
    if (!this.result) return;
    if (mode === 'none') {
      this.setZoom(this.zoom);
      return;
    }
    const available = this.container.clientWidth;
    if (available <= 0) return;
    for (const s of this.result.surfaces) {
      if (s.widthPx > available) {
        const scale = Math.max(0.1, available / s.widthPx);
        s.element.style.transform = `scale(${scale})`;
        s.element.style.transformOrigin = 'top center';
      } else {
        s.element.style.transform = '';
      }
    }
  }

  destroy(): void {
    this.clearSearchHighlights();
    this.result?.dispose();
    this.result = null;
    this.container.innerHTML = '';
  }

  [Symbol.dispose](): void {
    this.destroy();
  }
}
