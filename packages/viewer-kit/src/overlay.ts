/**
 * Positioned overlay layer shared by both DOCX pages and PPTX slides.
 */

import type { OverlayAttachOptions, OverlayHandle, OverlayLayer, SurfaceHandle } from './types';

class DomOverlayHandle implements OverlayHandle {
  readonly element: HTMLElement;

  constructor(
    private readonly layer: DomOverlayLayer,
    readonly anchor: HTMLElement,
    content: HTMLElement,
    private readonly options: OverlayAttachOptions,
  ) {
    this.element = document.createElement('div');
    this.element.className = `ooxml-overlay-item${options.className ? ` ${options.className}` : ''}`;
    this.element.style.position = 'absolute';
    this.element.style.pointerEvents = 'auto';
    this.element.appendChild(content);
    this.layer.overlayFor(anchor)?.appendChild(this.element);
  }

  update(): void {
    if (!this.anchor.isConnected) {
      this.dispose();
      return;
    }
    const overlay = this.layer.overlayFor(this.anchor);
    if (!overlay) {
      this.element.remove();
      return;
    }
    if (this.element.parentElement !== overlay) {
      overlay.appendChild(this.element);
    }
    const pos = this.layer.positionFor(this.anchor, this.options);
    if (!pos) return;
    this.element.style.left = `${pos.left}px`;
    this.element.style.top = `${pos.top}px`;
    if (this.options.placement === 'over') {
      this.element.style.width = `${pos.width}px`;
      this.element.style.height = `${pos.height}px`;
    }
  }

  dispose(): void {
    this.element.remove();
    this.layer.remove(this);
  }
}

export class DomOverlayLayer implements OverlayLayer {
  private readonly handles = new Set<DomOverlayHandle>();
  private readonly resizeObserver: ResizeObserver | null;
  private readonly mutationObserver: MutationObserver | null;
  private frameId: number | null = null;

  constructor(
    private readonly root: HTMLElement,
    private readonly surfaces: SurfaceHandle[],
  ) {
    this.resizeObserver =
      typeof ResizeObserver === 'function'
        ? new ResizeObserver(() => this.scheduleUpdate())
        : null;
    this.mutationObserver =
      typeof MutationObserver === 'function'
        ? new MutationObserver(() => this.scheduleUpdate())
        : null;

    for (const surface of surfaces) {
      this.ensureOverlay(surface.element);
      this.resizeObserver?.observe(surface.element);
    }
    this.mutationObserver?.observe(root, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ['style', 'class'],
    });
    if (typeof window !== 'undefined') {
      window.addEventListener('resize', this.onResize);
    }
  }

  attach(
    anchor: HTMLElement,
    content: HTMLElement,
    options: OverlayAttachOptions = {},
  ): OverlayHandle {
    const handle = new DomOverlayHandle(this, anchor, content, options);
    this.handles.add(handle);
    handle.update();
    return handle;
  }

  clear(): void {
    for (const handle of [...this.handles]) handle.dispose();
    this.handles.clear();
  }

  remove(handle: DomOverlayHandle): void {
    this.handles.delete(handle);
  }

  overlayFor(anchor: HTMLElement): HTMLElement | null {
    const surface = this.surfaces.find((s) => s.element.contains(anchor))?.element ?? null;
    return surface ? this.ensureOverlay(surface) : null;
  }

  positionFor(
    anchor: HTMLElement,
    options: OverlayAttachOptions,
  ): { left: number; top: number; width: number; height: number } | null {
    const surface = this.surfaces.find((s) => s.element.contains(anchor))?.element ?? null;
    if (!surface) return null;

    const surfaceRect = surface.getBoundingClientRect();
    const anchorRect = anchor.getBoundingClientRect();
    const scale = surface.offsetWidth > 0 ? surfaceRect.width / surface.offsetWidth : 1;
    const norm = scale || 1;
    const placement = options.placement ?? 'right';
    const offsetX = options.offsetX ?? (placement === 'over' ? 0 : 8);
    const offsetY = options.offsetY ?? 0;

    const rawLeft =
      placement === 'right'
        ? anchorRect.right - surfaceRect.left
        : anchorRect.left - surfaceRect.left;

    return {
      left: rawLeft / norm + offsetX,
      top: (anchorRect.top - surfaceRect.top) / norm + offsetY,
      width: anchorRect.width / norm,
      height: anchorRect.height / norm,
    };
  }

  dispose(): void {
    this.clear();
    this.resizeObserver?.disconnect();
    this.mutationObserver?.disconnect();
    if (typeof window !== 'undefined') {
      window.removeEventListener('resize', this.onResize);
    }
    if (this.frameId !== null && typeof cancelAnimationFrame === 'function') {
      cancelAnimationFrame(this.frameId);
      this.frameId = null;
    }
    for (const surface of this.surfaces) {
      surface.element.querySelector(':scope > .ooxml-overlay-layer')?.remove();
    }
  }

  private readonly onResize = (): void => {
    this.scheduleUpdate();
  };

  private scheduleUpdate(): void {
    if (this.frameId !== null || typeof requestAnimationFrame !== 'function') return;
    this.frameId = requestAnimationFrame(() => {
      this.frameId = null;
      for (const handle of this.handles) handle.update();
    });
  }

  private ensureOverlay(surface: HTMLElement): HTMLElement {
    const existing = surface.querySelector<HTMLElement>(':scope > .ooxml-overlay-layer');
    if (existing) return existing;
    const layer = document.createElement('div');
    layer.className = 'ooxml-overlay-layer';
    layer.style.position = 'absolute';
    layer.style.inset = '0';
    layer.style.pointerEvents = 'none';
    surface.appendChild(layer);
    return layer;
  }
}
