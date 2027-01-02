/**
 * Shared render-result assembly for DOCX and PPTX renderers.
 */

import { DomOverlayLayer } from './overlay';
import { searchTextEntries } from './search';
import { DomSourceMap } from './source-map';
import type { RenderResultBase, SurfaceHandle, TextIndexEntry, TextSearchOptions, TextSearchResult } from './types';

export interface RenderResultAssemblyOptions {
  surfaces: SurfaceHandle[];
  wrapper: HTMLElement;
  textEntries: readonly TextIndexEntry[];
  dispose: () => void;
}

export function createRenderResultBase(
  options: RenderResultAssemblyOptions,
): Omit<RenderResultBase, 'format'> {
  const sourceMap = new DomSourceMap(options.wrapper);
  const overlay = new DomOverlayLayer(options.wrapper, options.surfaces);
  return {
    surfaces: options.surfaces,
    sourceMap,
    overlay,
    searchText(query: string | RegExp, searchOptions?: TextSearchOptions): TextSearchResult[] {
      return searchTextEntries(options.textEntries, query, searchOptions);
    },
    dispose() {
      overlay.dispose();
      options.dispose();
    },
  };
}
