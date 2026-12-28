/**
 * Format-independent model-layer text search over TextIndexEntry lists.
 */

import type { TextIndexEntry, TextSearchOptions, TextSearchResult } from './types';

function escapeRegExp(input: string): string {
  return input.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function buildPattern(query: string | RegExp, options: TextSearchOptions): RegExp {
  if (query instanceof RegExp) {
    const flags = query.flags.includes('g') ? query.flags : `${query.flags}g`;
    return new RegExp(query.source, flags);
  }
  const escaped = escapeRegExp(query);
  const source = options.wholeWord ? `\\b${escaped}\\b` : escaped;
  const flags = options.matchCase ? 'g' : 'gi';
  return new RegExp(source, flags);
}

function makeSnippet(text: string, start: number, end: number, radius: number): string {
  const from = Math.max(0, start - radius);
  const to = Math.min(text.length, end + radius);
  const prefix = from > 0 ? '…' : '';
  const suffix = to < text.length ? '…' : '';
  return `${prefix}${text.slice(from, to)}${suffix}`;
}

export function searchTextEntries(
  entries: readonly TextIndexEntry[],
  query: string | RegExp,
  options: TextSearchOptions = {},
): TextSearchResult[] {
  if (typeof query === 'string' && query.length === 0) return [];
  const pattern = buildPattern(query, options);
  const radius = options.snippetRadius ?? 40;
  const results: TextSearchResult[] = [];

  for (const entry of entries) {
    pattern.lastIndex = 0;
    let match: RegExpExecArray | null;
    while ((match = pattern.exec(entry.text)) !== null) {
      if (match[0].length === 0) {
        pattern.lastIndex += 1;
        continue;
      }
      const matchStart = match.index;
      const matchEnd = matchStart + match[0].length;
      results.push({
        surfaceIndex: entry.surfaceIndex,
        path: entry.path,
        kind: entry.kind,
        text: entry.text,
        matchStart,
        matchEnd,
        snippet: makeSnippet(entry.text, matchStart, matchEnd, radius),
        bounds: entry.bounds,
      });
    }
  }
  return results;
}
