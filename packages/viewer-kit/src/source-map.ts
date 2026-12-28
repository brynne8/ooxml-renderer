/**
 * Bidirectional mapping between OOXML source paths and rendered DOM elements.
 */

import type { SourceMap } from './types';

export class DomSourceMap implements SourceMap {
  private readonly elementsByPath = new Map<string, HTMLElement[]>();

  constructor(private readonly root: HTMLElement) {
    this.refresh();
  }

  refresh(): void {
    this.elementsByPath.clear();
    const nodes = this.root.querySelectorAll<HTMLElement>('[data-renderer-path]');
    for (let i = 0; i < nodes.length; i++) {
      const el = nodes[i];
      const path = el.dataset.rendererPath;
      if (!path) continue;
      const list = this.elementsByPath.get(path);
      if (list) list.push(el);
      else this.elementsByPath.set(path, [el]);
    }
  }

  elementsFor(path: string): HTMLElement[] {
    const exact = this.elementsByPath.get(path);
    if (exact?.length) return [...exact];
    const bodyMatch = /^body\/\d+/.exec(path);
    if (bodyMatch && bodyMatch[0] !== path) {
      return [...(this.elementsByPath.get(bodyMatch[0]) ?? [])];
    }
    return [];
  }

  pathFor(element: HTMLElement): string | null {
    const closest = element.closest<HTMLElement>('[data-renderer-path]');
    if (!closest || !this.root.contains(closest)) return null;
    return closest.dataset.rendererPath ?? null;
  }
}
