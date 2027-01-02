/**
 * WordprocessingML DOM renderer implementing the shared @ooxml-renderer/viewer-kit contract.
 */

import { MediaUrlCache, type ExternalMediaPolicy } from '@ooxml-renderer/core';
import { cssFontFamilyStack, renderDrawingShapeSvg } from '@ooxml-renderer/drawingml';
import { renderOmmlToMathElement } from '@ooxml-renderer/omml';
import { computeWordLineHeightPx } from './gdi-line-height';
import { computeAutoParagraphMarginsPt, computeDocGridLineHeightPx } from './doc-grid';
import {
  decideBreakAction,
  keepWithNextRunStart,
  needsParityBlankPage,
  repeatingTableHeaderCount,
  requiredFirstPageParity,
  type PaginationBlockDescriptor,
} from './pagination-policy';
import {
  DomOverlayLayer,
  DomSourceMap,
  loadConfiguredFonts,
  searchTextEntries,
  type FontFaceConfig,
  type RenderResultBase,
  type SurfaceHandle,
  type TextIndexEntry,
  type TextSearchOptions,
} from '@ooxml-renderer/viewer-kit';
import type {
  DocxBlock,
  DocxDocument,
  DocxInline,
  DocxParagraph,
  DocxRunStyle,
  DocxSectionProps,
  DocxTable,
} from './model';
import { parseDocx, type DocxParseOptions } from './parser';

export interface DocxRenderOptions {
  externalMedia?: ExternalMediaPolicy;
  fontFaces?: readonly FontFaceConfig[];
  renderHeaders?: boolean;
  renderFooters?: boolean;
  renderFootnotes?: boolean;
  renderChanges?: boolean;
  signal?: AbortSignal;
}

export interface DocxRenderResult extends RenderResultBase {
  format: 'docx';
  document: DocxDocument;
}

function expandedFontStack(style: DocxRunStyle): string | undefined {
  if (!style.fontFamily && !style.eastAsiaFont) return undefined;
  const list = [style.fontFamily, style.eastAsiaFont].filter((f): f is string => Boolean(f));
  return list.length > 0 ? cssFontFamilyStack(list) : undefined;
}

function applyRunStyle(
  el: HTMLElement,
  style: DocxRunStyle,
  lineMultiple?: number,
  text?: string,
  skipLineHeight = false,
): void {
  const stack = expandedFontStack(style);
  if (stack) {
    el.style.fontFamily = stack;
  }
  if (style.fontSizePt) {
    el.style.fontSize = `${style.fontSizePt}pt`;
    if (!skipLineHeight) {
      const px = computeWordLineHeightPx({
        fontFamily: stack,
        eastAsiaFont: style.eastAsiaFont,
        fontSizePx: style.fontSizePt * (4 / 3),
        fontWeight: style.bold ? 'bold' : 'normal',
        fontStyle: style.italic ? 'italic' : 'normal',
        multiple: lineMultiple,
        text,
      });
      if (px !== null) el.style.lineHeight = `${px}px`;
    }
  }
  if (style.bold) el.style.fontWeight = 'bold';
  if (style.italic) el.style.fontStyle = 'italic';
  const dec: string[] = [];
  if (style.underline) dec.push('underline');
  if (style.strike) dec.push('line-through');
  if (dec.length) el.style.textDecoration = dec.join(' ');
  if (style.color) el.style.color = style.color;
  if (style.backgroundColor) el.style.backgroundColor = style.backgroundColor;
}

function collectInlineText(inlines: readonly DocxInline[]): string {
  const parts: string[] = [];
  for (const item of inlines) {
    if (item.kind === 'text') parts.push(item.text);
    else if (item.kind === 'hyperlink') parts.push(collectInlineText(item.children));
    else if (item.kind === 'tab') parts.push('\t');
    else if (item.kind === 'shape' && item.text) parts.push(item.text);
  }
  return parts.join('');
}

export function buildDocxTextIndex(doc: DocxDocument): TextIndexEntry[] {
  const entries: TextIndexEntry[] = [];
  const walkBlocks = (blocks: readonly DocxBlock[]): void => {
    for (const block of blocks) {
      if (block.kind === 'paragraph') {
        const text = collectInlineText(block.inlines);
        if (text.trim()) {
          entries.push({ surfaceIndex: 0, path: block.path, kind: 'paragraph', text });
        }
      } else if (block.kind === 'table') {
        for (const row of block.rows) {
          for (const cell of row.cells) {
            if (!cell.vMergeContinue) walkBlocks(cell.blocks);
          }
        }
      }
    }
  };
  walkBlocks(doc.blocks);
  return entries;
}

function renderInlineSync(
  item: DocxInline,
  mediaCache: MediaUrlCache,
  asyncTasks: Promise<void>[],
  options: DocxRenderOptions,
  pageNumber = 1,
  dotLeaderTab = false,
  runLineMultiple?: number,
  skipRunLineHeight = false,
): Node {
  switch (item.kind) {
    case 'text': {
      const tag =
        item.style.vertAlign === 'superscript'
          ? 'sup'
          : item.style.vertAlign === 'subscript'
            ? 'sub'
            : 'span';
      const span = document.createElement(tag);
      span.textContent = item.text;
      span.style.whiteSpace = 'pre-wrap';
      applyRunStyle(span, item.style, runLineMultiple, item.text, skipRunLineHeight);
      return span;
    }
    case 'field': {
      const span = document.createElement('span');
      span.className = 'ooxml-docx-field';
      span.dataset.field = item.fieldName;
      span.textContent = item.fieldName === 'PAGE' ? String(pageNumber) : item.fallbackText;
      span.style.whiteSpace = 'pre-wrap';
      applyRunStyle(span, item.style, runLineMultiple, span.textContent, skipRunLineHeight);
      return span;
    }
    case 'deleted': {
      if (!options.renderChanges) return document.createTextNode('');
      const del = document.createElement('del');
      del.textContent = item.text;
      del.style.whiteSpace = 'pre-wrap';
      applyRunStyle(del, item.style, runLineMultiple, item.text, skipRunLineHeight);
      del.style.color = '#dc2626';
      del.style.textDecoration = 'line-through';
      return del;
    }
    case 'footnoteRef': {
      const sup = document.createElement('sup');
      sup.className = 'ooxml-docx-footnote-ref';
      sup.dataset.footnoteId = item.id;
      sup.textContent = item.id;
      sup.style.fontSize = '0.72em';
      sup.style.color = '#2563eb';
      return sup;
    }
    case 'tab': {
      const span = document.createElement('span');
      if (dotLeaderTab) {
        span.className = 'ooxml-docx-tab-leader';
        span.style.display = 'inline-block';
        span.style.flex = '1 1 auto';
        span.style.borderBottom = '1px dotted currentColor';
        span.style.margin = '0 4px 0.25em 4px';
        span.style.minWidth = '16px';
        return span;
      }
      span.textContent = '\t';
      span.style.whiteSpace = 'pre';
      return span;
    }
    case 'break':
      return document.createElement('br');
    case 'hyperlink': {
      const a = document.createElement('a');
      a.href = item.href;
      if (item.href.startsWith('#')) {
        // Internal TOC / bookmark links inherit document text color without blue underline.
        a.style.color = 'inherit';
        a.style.textDecoration = 'none';
        if (dotLeaderTab) {
          a.style.display = 'flex';
          a.style.alignItems = 'baseline';
          a.style.width = '100%';
        }
      } else {
        a.rel = 'noopener noreferrer';
        a.target = '_blank';
      }
      for (const child of item.children) {
        a.appendChild(
          renderInlineSync(
            child,
            mediaCache,
            asyncTasks,
            options,
            pageNumber,
            dotLeaderTab,
            runLineMultiple,
            skipRunLineHeight,
          ),
        );
      }
      return a;
    }
    case 'image': {
      const img = document.createElement('img');
      img.style.display = 'block';
      img.style.width = '100%';
      img.style.height = '100%';
      img.style.objectFit = 'fill';
      if (item.alt) img.alt = item.alt;

      // Apply OOXML a:srcRect cropping using scaled image inside an overflow:hidden frame
      // (matching Word's exact crop behavior rather than leaving transparent inset margins).
      const hasCrop =
        item.srcRect &&
        (item.srcRect.l !== 0 ||
          item.srcRect.t !== 0 ||
          item.srcRect.r !== 0 ||
          item.srcRect.b !== 0);

      // Only wrap in a crop frame when a:srcRect actually clips the image;
      // unwrapped <img> avoids extra inline-block strut height in paragraphs.
      if (!hasCrop) {
        img.style.display = 'inline-block';
        img.style.width = `${item.widthPx}px`;
        img.style.height = `${item.heightPx}px`;
        img.style.verticalAlign = 'bottom';
        const txParts: string[] = [];
        if (item.rotationDeg) txParts.push(`rotate(${item.rotationDeg}deg)`);
        if (item.flipH || item.flipV) {
          txParts.push(`scale(${item.flipH ? -1 : 1}, ${item.flipV ? -1 : 1})`);
        }
        if (txParts.length > 0) {
          img.style.transform = txParts.join(' ');
          img.style.transformOrigin = 'center center';
        }
        if (item.floating && (item.wrapMode === 'square' || item.wrapMode === 'tight')) {
          img.style.float = (item.posXPx ?? 0) > 150 ? 'right' : 'left';
          img.style.margin = (item.posXPx ?? 0) > 150 ? '0 0 8px 12px' : '0 12px 8px 0';
        } else if (item.floating && (item.posXPx !== undefined || item.posYPx !== undefined)) {
          img.style.position = 'absolute';
          img.style.left = `${item.posXPx ?? 0}px`;
          img.style.top = `${item.posYPx ?? 0}px`;
          img.style.zIndex = item.behindDoc ? '0' : '2';
          img.style.pointerEvents = 'none';
        }
        if (item.externalUrl) {
          const allowed = mediaCache.resolveExternal(item.externalUrl, {
            externalMedia: options.externalMedia,
          });
          if (!allowed) return document.createTextNode('');
          img.src = allowed;
        } else if (item.packagePath) {
          asyncTasks.push(
            mediaCache
              .resolvePackageMedia(item.packagePath, {
                signal: options.signal,
                externalMedia: options.externalMedia,
              })
              .then(async (url) => {
                if (url && !options.signal?.aborted) {
                  img.src = url;
                  if (typeof img.decode === 'function') {
                    try {
                      await img.decode();
                    } catch {}
                  }
                }
              }),
          );
        }
        return img;
      }

      const frame = document.createElement('span');
      frame.className = 'ooxml-docx-image-frame';
      frame.style.display = 'inline-block';
      frame.style.lineHeight = '0';
      frame.style.verticalAlign = 'bottom';
      frame.style.overflow = 'hidden';
      frame.style.position = 'relative';
      frame.style.width = `${item.widthPx}px`;
      frame.style.height = `${item.heightPx}px`;

      if (hasCrop && item.srcRect) {
        const visW = Math.max(0.01, 1 - item.srcRect.l - item.srcRect.r);
        const visH = Math.max(0.01, 1 - item.srcRect.t - item.srcRect.b);
        img.style.position = 'absolute';
        img.style.width = `${(1 / visW) * 100}%`;
        img.style.height = `${(1 / visH) * 100}%`;
        img.style.left = `${(-item.srcRect.l / visW) * 100}%`;
        img.style.top = `${(-item.srcRect.t / visH) * 100}%`;
      }

      const txParts: string[] = [];
      if (item.rotationDeg) txParts.push(`rotate(${item.rotationDeg}deg)`);
      if (item.flipH || item.flipV) {
        txParts.push(`scale(${item.flipH ? -1 : 1}, ${item.flipV ? -1 : 1})`);
      }
      if (txParts.length > 0) {
        frame.style.transform = txParts.join(' ');
        frame.style.transformOrigin = 'center center';
      }

      if (item.floating && (item.wrapMode === 'square' || item.wrapMode === 'tight')) {
        frame.style.float = (item.posXPx ?? 0) > 150 ? 'right' : 'left';
        frame.style.margin = (item.posXPx ?? 0) > 150 ? '0 0 8px 12px' : '0 12px 8px 0';
      } else if (item.floating && (item.posXPx !== undefined || item.posYPx !== undefined)) {
        frame.style.position = 'absolute';
        frame.style.left = `${item.posXPx ?? 0}px`;
        frame.style.top = `${item.posYPx ?? 0}px`;
        frame.style.zIndex = item.behindDoc ? '0' : '2';
        frame.style.pointerEvents = 'none';
      }
      if (item.externalUrl) {
        const allowed = mediaCache.resolveExternal(item.externalUrl, {
          externalMedia: options.externalMedia,
        });
        if (!allowed) return document.createTextNode('');
        img.src = allowed;
      } else if (item.packagePath) {
        asyncTasks.push(
          mediaCache
            .resolvePackageMedia(item.packagePath, {
              signal: options.signal,
              externalMedia: options.externalMedia,
            })
            .then(async (url) => {
              if (url && !options.signal?.aborted) {
                img.src = url;
                if (typeof img.decode === 'function') {
                  try {
                    await img.decode();
                  } catch {}
                }
              }
            }),
        );
      }
      frame.appendChild(img);
      return frame;
    }
    case 'shape': {
      const wrapper = document.createElement('span');
      wrapper.style.display = 'inline-block';
      wrapper.style.position = item.floating ? 'absolute' : 'relative';
      if (item.floating) {
        wrapper.style.left = `${item.posXPx ?? 0}px`;
        wrapper.style.top = `${item.posYPx ?? 0}px`;
        wrapper.style.zIndex = '3';
      }
      wrapper.style.width = `${item.widthPx}px`;
      wrapper.style.height = `${item.heightPx}px`;
      const svg = renderDrawingShapeSvg({
        id: `docx-sp-${item.preset}-${Math.round(item.widthPx)}x${Math.round(item.heightPx)}`,
        preset: item.preset,
        widthPx: item.widthPx,
        heightPx: item.heightPx,
        adjustments: item.adjustments,
        customPaths: item.customPaths,
        fill: item.fill,
        stroke: item.stroke,
        shadow: item.shadow,
      });
      wrapper.appendChild(svg);
      if (item.text) {
        const label = document.createElement('span');
        label.textContent = item.text;
        label.style.position = 'absolute';
        label.style.inset = '0';
        label.style.display = 'flex';
        label.style.alignItems = 'center';
        label.style.justifyContent = 'center';
        wrapper.appendChild(label);
      }
      return wrapper;
    }
    case 'math':
      return renderOmmlToMathElement(item.parsed.node);
  }
}

function renderParagraph(
  p: DocxParagraph,
  mediaCache: MediaUrlCache,
  asyncTasks: Promise<void>[],
  options: DocxRenderOptions,
  section?: DocxSectionProps,
  pageNumber = 1,
): HTMLElement {
  const el = document.createElement('p');
  el.dataset.rendererPath = p.path;
  el.style.margin = '0';
  if (
    p.inlines.some(
      (it) =>
        (it.kind === 'image' &&
          it.floating &&
          it.wrapMode !== 'square' &&
          it.wrapMode !== 'tight') ||
        (it.kind === 'shape' && it.floating),
    )
  ) {
    el.style.position = 'relative';
  }
  if (p.pPr.alignment) el.style.textAlign = p.pPr.alignment;
  // Before-spacing uses paddingTop (additive between siblings, matching Word).
  // After-spacing uses marginBottom so Word's discarded trailing space at page
  // bottoms can be zeroed via :last-child without inflating overflow measurements.
  if (p.pPr.spaceBeforePt !== undefined) el.style.paddingTop = `${p.pPr.spaceBeforePt}pt`;
  if (p.pPr.spaceAfterPt !== undefined) el.style.marginBottom = `${p.pPr.spaceAfterPt}pt`;
  if (p.pPr.beforeAutospacing || p.pPr.afterAutospacing) {
    const firstRunFontSize = p.inlines.find((it) => it.kind === 'text')?.style.fontSizePt;
    const auto = computeAutoParagraphMarginsPt({
      beforeAutospacing: p.pPr.beforeAutospacing,
      afterAutospacing: p.pPr.afterAutospacing,
      fontSizePt: firstRunFontSize ?? p.rPr.fontSizePt,
    });
    // Word's HTML-style auto spacing uses collapsible margins, replacing explicit padding.
    if (auto.marginTopPt !== undefined) {
      el.style.paddingTop = '';
      el.style.marginTop = `${auto.marginTopPt}pt`;
    }
    if (auto.marginBottomPt !== undefined) {
      el.style.paddingBottom = '';
      el.style.marginBottom = `${auto.marginBottomPt}pt`;
    }
  }
  const pText = collectInlineText(p.inlines);
  const pFontStack = expandedFontStack(p.rPr);
  const firstRunStyle = p.inlines.find((it) => it.kind === 'text')?.style;
  const effectiveFontSizePt = p.rPr.fontSizePt ?? firstRunStyle?.fontSizePt;
  const effectiveRule = p.pPr.lineRule ?? 'auto';
  const snapToGrid = p.pPr.snapToGrid ?? true;
  const hasActiveDocGrid = Boolean(
    section?.docGrid &&
      snapToGrid &&
      (section.docGrid.type === 'lines' ||
        section.docGrid.type === 'linesAndChars' ||
        section.docGrid.type === 'snapToChars'),
  );
  let hasResolvedLineHeight = false;
  let runLineMultiple: number | undefined;
  let skipRunLineHeight = false;

  if (p.pPr.lineHeight !== undefined) {
    if (typeof p.pPr.lineHeight === 'number') {
      runLineMultiple = p.pPr.lineHeight;
      if (effectiveFontSizePt) {
        // Pass unmultiplied single-line height into computeDocGridLineHeightPx so
        // docGrid never double-multiplies the paragraph's line multiple.
        const singlePx = computeWordLineHeightPx({
          fontFamily: pFontStack,
          eastAsiaFont: p.rPr.eastAsiaFont,
          fontSizePx: effectiveFontSizePt * (4 / 3),
          fontWeight: p.rPr.bold ? 'bold' : 'normal',
          fontStyle: p.rPr.italic ? 'italic' : 'normal',
          multiple: 1,
          text: pText,
        });
        const naturalSinglePx = singlePx ?? effectiveFontSizePt * (4 / 3) * 1.2;
        const scaledPx =
          singlePx !== null
            ? computeWordLineHeightPx({
                fontFamily: pFontStack,
                eastAsiaFont: p.rPr.eastAsiaFont,
                fontSizePx: effectiveFontSizePt * (4 / 3),
                fontWeight: p.rPr.bold ? 'bold' : 'normal',
                fontStyle: p.rPr.italic ? 'italic' : 'normal',
                multiple: p.pPr.lineHeight,
                text: pText,
              })
            : null;
        const snapped = computeDocGridLineHeightPx({
          docGrid: section?.docGrid,
          snapToGrid,
          lineRule: effectiveRule,
          multiple: p.pPr.lineHeight,
          hasOwnLineRule: p.pPr.hasOwnLineRule ?? false,
          naturalLineHeightPx: naturalSinglePx,
          text: pText,
        });
        const finalPx = snapped ?? scaledPx;
        el.style.lineHeight = finalPx !== null ? `${finalPx}px` : String(p.pPr.lineHeight);
        hasResolvedLineHeight = true;
      } else {
        el.style.lineHeight = String(p.pPr.lineHeight);
        hasResolvedLineHeight = true;
      }
    } else if (effectiveRule === 'atLeast' && p.pPr.lineTwip !== undefined) {
      const minPt = p.pPr.lineTwip / 20;
      const minPx = minPt * (4 / 3);
      if (hasActiveDocGrid && section?.docGrid) {
        const pitchPt = section.docGrid.linePitchTwip / 20;
        el.style.lineHeight = `${Math.max(minPt, pitchPt)}pt`;
      } else {
        const naturalPx = effectiveFontSizePt
          ? (computeWordLineHeightPx({
              fontFamily: pFontStack,
              eastAsiaFont: p.rPr.eastAsiaFont,
              fontSizePx: effectiveFontSizePt * (4 / 3),
              fontWeight: p.rPr.bold ? 'bold' : 'normal',
              fontStyle: p.rPr.italic ? 'italic' : 'normal',
              text: pText,
            }) ?? effectiveFontSizePt * (4 / 3) * 1.2)
          : minPx;
        el.style.lineHeight = `${Math.max(naturalPx, minPx)}px`;
      }
      hasResolvedLineHeight = true;
      skipRunLineHeight = true;
    } else {
      // Exact line height overrides both docGrid and run metrics.
      el.style.lineHeight = String(p.pPr.lineHeight);
      hasResolvedLineHeight = true;
      skipRunLineHeight = true;
    }
  } else if (section?.docGrid && effectiveFontSizePt) {
    const natural =
      computeWordLineHeightPx({
        fontFamily: pFontStack,
        eastAsiaFont: p.rPr.eastAsiaFont,
        fontSizePx: effectiveFontSizePt * (4 / 3),
        fontWeight: p.rPr.bold ? 'bold' : 'normal',
        fontStyle: p.rPr.italic ? 'italic' : 'normal',
        text: pText,
      }) ?? effectiveFontSizePt * (4 / 3) * 1.2;
    const snapped = computeDocGridLineHeightPx({
      docGrid: section.docGrid,
      snapToGrid,
      lineRule: 'auto',
      multiple: 1,
      hasOwnLineRule: false,
      naturalLineHeightPx: natural,
      text: pText,
    });
    if (snapped !== null) {
      el.style.lineHeight = `${snapped}px`;
      hasResolvedLineHeight = true;
    }
  }
  if (p.pPr.indentLeftPx !== undefined) el.style.marginLeft = `${p.pPr.indentLeftPx}px`;
  if (p.pPr.indentRightPx !== undefined) el.style.marginRight = `${p.pPr.indentRightPx}px`;
  if (p.pPr.firstLineIndentPx !== undefined) el.style.textIndent = `${p.pPr.firstLineIndentPx}px`;
  if (p.pPr.shadingColor) el.style.backgroundColor = p.pPr.shadingColor;
  if (p.pPr.borderBottom) el.style.borderBottom = p.pPr.borderBottom;
  applyRunStyle(el, p.rPr, runLineMultiple, pText, hasResolvedLineHeight);

  if (p.listMarker) {
    const marker = document.createElement('span');
    marker.className = 'ooxml-docx-list-marker';
    marker.dataset.marker = p.listMarker.text;
    marker.textContent =
      p.listMarker.suffix === 'nothing'
        ? p.listMarker.text
        : p.listMarker.suffix === 'space'
          ? `${p.listMarker.text} `
          : `${p.listMarker.text}\u00a0\u00a0`;
    if (p.listMarker.fontFamily) marker.style.fontFamily = p.listMarker.fontFamily;
    marker.style.display = 'inline-block';
    if (p.listMarker.hangingPx !== undefined) {
      marker.style.minWidth = `${p.listMarker.hangingPx}px`;
      if (p.pPr.firstLineIndentPx === undefined) {
        el.style.textIndent = `-${p.listMarker.hangingPx}px`;
      }
    }
    if (p.listMarker.indentLeftPx !== undefined && p.pPr.indentLeftPx === undefined) {
      el.style.marginLeft = `${p.listMarker.indentLeftPx}px`;
    }
    el.appendChild(marker);
  }

  for (const inline of p.inlines) {
    el.appendChild(
      renderInlineSync(
        inline,
        mediaCache,
        asyncTasks,
        options,
        pageNumber,
        Boolean(p.pPr.hasDotLeaderTab),
        runLineMultiple,
        skipRunLineHeight,
      ),
    );
  }
  if (p.pPr.hasDotLeaderTab && !p.inlines.some((it) => it.kind === 'hyperlink')) {
    el.style.display = 'flex';
    el.style.alignItems = 'baseline';
  }
  if (p.inlines.length === 0 && !p.listMarker) {
    el.innerHTML = '&nbsp;';
  }
  return el;
}

function renderTable(
  tbl: DocxTable,
  mediaCache: MediaUrlCache,
  asyncTasks: Promise<void>[],
  options: DocxRenderOptions,
): HTMLElement {
  const el = document.createElement('table');
  el.dataset.rendererPath = tbl.path;
  el.style.borderCollapse = 'collapse';
  el.style.tableLayout = 'fixed';
  el.style.breakInside = 'avoid';
  if (tbl.widthPx) el.style.width = `${tbl.widthPx}px`;
  else el.style.width = '100%';

  if (tbl.colWidthsPx.length > 0) {
    const colgroup = document.createElement('colgroup');
    for (const w of tbl.colWidthsPx) {
      const col = document.createElement('col');
      col.style.width = `${w}px`;
      colgroup.appendChild(col);
    }
    el.appendChild(colgroup);
  }

  const tbody = document.createElement('tbody');
  for (const row of tbl.rows) {
    const tr = document.createElement('tr');
    if (row.heightPx && row.heightPx > 0) tr.style.height = `${row.heightPx}px`;
    for (const cell of row.cells) {
      if (cell.vMergeContinue) continue;
      const td = document.createElement('td');
      td.dataset.rendererPath = cell.path;
      // Default OOXML Normal Table cell margins: top/bottom 0, left/right 108 twips (7.2px).
      td.style.padding = '0 7.2px';
      td.style.verticalAlign = 'top';
      if (cell.colSpan > 1) td.colSpan = cell.colSpan;
      if (cell.rowSpan > 1) td.rowSpan = cell.rowSpan;
      if (cell.widthPx) td.style.width = `${cell.widthPx}px`;
      if (cell.shadingColor) td.style.backgroundColor = cell.shadingColor;
      if (cell.rPrOverride) applyRunStyle(td, cell.rPrOverride);
      if (cell.borders?.top) td.style.borderTop = `${cell.borders.top.widthPx}px ${cell.borders.top.style} ${cell.borders.top.color}`;
      if (cell.borders?.right) td.style.borderRight = `${cell.borders.right.widthPx}px ${cell.borders.right.style} ${cell.borders.right.color}`;
      if (cell.borders?.bottom) td.style.borderBottom = `${cell.borders.bottom.widthPx}px ${cell.borders.bottom.style} ${cell.borders.bottom.color}`;
      if (cell.borders?.left) td.style.borderLeft = `${cell.borders.left.widthPx}px ${cell.borders.left.style} ${cell.borders.left.color}`;
      let prevPara: DocxParagraph | null = null;
      let prevParaEl: HTMLElement | null = null;
      for (const blk of cell.blocks) {
        if (blk.kind === 'paragraph') {
          const pEl = renderParagraph(blk, mediaCache, asyncTasks, options);
          if (blk.pPr.spaceAfterPt === undefined || blk.pPr.spaceAfterPt === 4) {
            pEl.style.marginBottom = '0';
          }
          if (
            prevPara &&
            prevParaEl &&
            blk.pPr.contextualSpacing &&
            prevPara.styleId &&
            prevPara.styleId === blk.styleId
          ) {
            prevParaEl.style.marginBottom = '0';
            pEl.style.paddingTop = '0';
          }
          td.appendChild(pEl);
          prevPara = blk;
          prevParaEl = pEl;
        } else if (blk.kind === 'table') {
          td.appendChild(renderTable(blk, mediaCache, asyncTasks, options));
          prevPara = null;
          prevParaEl = null;
        }
      }
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
  el.appendChild(tbody);
  return el;
}

interface PageSlice {
  blocks: DocxBlock[];
  section: DocxSectionProps;
  isSectionStart?: boolean;
}

function collectFootnoteIds(blocks: readonly DocxBlock[]): string[] {
  const ids: string[] = [];
  const visitInlines = (inlines: readonly DocxInline[]): void => {
    for (const item of inlines) {
      if (item.kind === 'footnoteRef') ids.push(item.id);
      else if (item.kind === 'hyperlink') visitInlines(item.children);
    }
  };
  const visitBlocks = (list: readonly DocxBlock[]): void => {
    for (const blk of list) {
      if (blk.kind === 'paragraph') visitInlines(blk.inlines);
      else if (blk.kind === 'table') {
        for (const r of blk.rows) {
          for (const c of r.cells) if (!c.vMergeContinue) visitBlocks(c.blocks);
        }
      }
    }
  };
  visitBlocks(blocks);
  return Array.from(new Set(ids));
}

function splitBlocksIntoPages(
  blocks: readonly DocxBlock[],
  defaultSection: DocxSectionProps,
  usePageBreakHints: boolean,
): PageSlice[] {
  const pages: PageSlice[] = [{ blocks: [], section: defaultSection, isSectionStart: true }];
  for (const blk of blocks) {
    if (blk.kind === 'sectionBreak') {
      // An inline <w:sectPr> ends the preceding section: stamp its geometry onto all
      // pages belonging to that section (not just the last slice before the break).
      for (let i = pages.length - 1; i >= 0; i--) {
        pages[i].section = blk.section;
        if (pages[i].isSectionStart) break;
      }
      pages.push({ blocks: [], section: defaultSection, isSectionStart: true });
      continue;
    }
    if (blk.kind === 'pageBreak') {
      pages.push({ blocks: [], section: defaultSection });
      continue;
    }
    const cur = pages[pages.length - 1];
    const breakBefore =
      blk.kind === 'paragraph' &&
      (blk.pPr.pageBreakBefore || (usePageBreakHints && blk.pPr.lastRenderedPageBreakBefore));
    if (breakBefore && cur.blocks.length > 0) {
      pages.push({ blocks: [], section: defaultSection });
    }
    if (
      blk.kind === 'paragraph' &&
      blk.inlines.some((item) => item.kind === 'break' && item.breakType === 'page')
    ) {
      // Split the paragraph right at each <w:br w:type="page"/> boundary so text AFTER
      // the break starts on the next page instead of stranding before the break, and
      // break-only paragraphs don't emit blank pages.
      let segment: DocxInline[] = [];
      let segIndex = 0;
      const flushSegment = (): void => {
        if (segment.length > 0) {
          pages[pages.length - 1].blocks.push({
            ...blk,
            path: segIndex === 0 ? blk.path : `${blk.path}#seg${segIndex}`,
            listMarker: segIndex === 0 ? blk.listMarker : undefined,
            inlines: segment,
          });
          segIndex += 1;
          segment = [];
        }
      };
      for (const inline of blk.inlines) {
        if (inline.kind === 'break' && inline.breakType === 'page') {
          flushSegment();
          if (pages[pages.length - 1].blocks.length > 0) {
            pages.push({ blocks: [], section: defaultSection });
          }
        } else {
          segment.push(inline);
        }
      }
      flushSegment();
      continue;
    }
    pages[pages.length - 1].blocks.push(blk);
  }
  return pages.filter((p, idx) => idx === 0 || p.blocks.length > 0);
}

function countPageBreakHints(blocks: readonly DocxBlock[]): number {
  let count = 0;
  for (const blk of blocks) {
    if (
      blk.kind === 'paragraph' &&
      blk.pPr.lastRenderedPageBreakBefore &&
      !blk.pPr.pageBreakBefore
    ) {
      count += 1;
    } else if (blk.kind === 'table') {
      for (const row of blk.rows) {
        for (const cell of row.cells) {
          count += countPageBreakHints(cell.blocks);
        }
      }
    }
  }
  return count;
}

async function renderDocxDocumentInternal(
  doc: DocxDocument,
  container: HTMLElement,
  options: DocxRenderOptions,
  usePageBreakHints: boolean,
): Promise<DocxRenderResult> {
  await loadConfiguredFonts(options.fontFaces);
  container.innerHTML = '';

  const mediaCache = new MediaUrlCache(doc.pkg);
  const asyncTasks: Promise<void>[] = [];
  const textEntries = buildDocxTextIndex(doc);

  const wrapper = document.createElement('div');
  wrapper.className = 'ooxml-docx-wrapper';
  wrapper.style.display = 'flex';
  wrapper.style.flexDirection = 'column';
  wrapper.style.gap = '16px';
  wrapper.style.alignItems = 'center';

  // Scoped spacing rules matching Word's pagination behaviour:
  // discard before-spacing on continuation page starts, and discard after-spacing at page bottoms.
  const styleEl = document.createElement('style');
  styleEl.textContent =
    '.ooxml-docx-page-body[data-page-start] > p:first-child { padding-top: 0pt !important; }\n' +
    '.ooxml-docx-page-body > :last-child { margin-bottom: 0pt !important; }';
  wrapper.appendChild(styleEl);

  const pageSlices = splitBlocksIntoPages(doc.blocks, doc.section, usePageBreakHints);
  const surfaces: SurfaceHandle[] = [];

  const createPageShell = (sec: DocxSectionProps, pageIndex: number, isParityBlank = false): HTMLElement => {
    const pageEl = document.createElement('section');
    pageEl.className = 'ooxml-docx-page';
    pageEl.dataset.pageIndex = String(pageIndex);
    if (isParityBlank) pageEl.dataset.parityBlank = 'true';
    pageEl.style.position = 'relative';
    pageEl.style.boxSizing = 'border-box';
    pageEl.style.width = `${sec.pageSize.widthPx}px`;
    pageEl.style.minHeight = `${sec.pageSize.heightPx}px`;
    pageEl.style.padding = `${sec.margins.topPx}px ${sec.margins.rightPx}px ${sec.margins.bottomPx}px ${sec.margins.leftPx}px`;
    pageEl.style.background = doc.backgroundColor ?? '#ffffff';
    pageEl.style.boxShadow = '0 1px 4px rgba(0, 0, 0, 0.16)';
    return pageEl;
  };

  const attachHeaderFooter = (pageEl: HTMLElement, sec: DocxSectionProps, pageNumber: number): void => {
    if (options.renderHeaders !== false && sec.headerRelId) {
      const header = doc.headers.get(sec.headerRelId);
      if (header) {
        const hdrEl = document.createElement('header');
        hdrEl.className = 'ooxml-docx-header';
        hdrEl.style.position = 'absolute';
        hdrEl.style.top = `${sec.margins.headerPx}px`;
        hdrEl.style.left = `${sec.margins.leftPx}px`;
        hdrEl.style.right = `${sec.margins.rightPx}px`;
        for (const blk of header.blocks) {
          if (blk.kind === 'paragraph') {
            hdrEl.appendChild(renderParagraph(blk, mediaCache, asyncTasks, options, sec, pageNumber));
          }
        }
        pageEl.appendChild(hdrEl);
      }
    }
    if (options.renderFooters !== false && sec.footerRelId) {
      const footer = doc.footers.get(sec.footerRelId);
      if (footer) {
        const ftrEl = document.createElement('footer');
        ftrEl.className = 'ooxml-docx-footer';
        ftrEl.style.position = 'absolute';
        ftrEl.style.bottom = `${sec.margins.footerPx}px`;
        ftrEl.style.left = `${sec.margins.leftPx}px`;
        ftrEl.style.right = `${sec.margins.rightPx}px`;
        for (const blk of footer.blocks) {
          if (blk.kind === 'paragraph') {
            ftrEl.appendChild(renderParagraph(blk, mediaCache, asyncTasks, options, sec, pageNumber));
          }
        }
        pageEl.appendChild(ftrEl);
      }
    }
  };

  // Attach wrapper early so real browsers can measure block heights for automatic pagination.
  container.appendChild(wrapper);

  const measureBodyHeight = (bodyEl: HTMLElement): number =>
    bodyEl.getBoundingClientRect().height || bodyEl.offsetHeight || 0;

  for (const slice of pageSlices) {
    const sec = slice.section;
    const reqParity = requiredFirstPageParity({
      sectionType: sec.type,
      pageNumberStart: sec.pageNumberStart,
    });
    if (
      slice.isSectionStart &&
      surfaces.length > 0 &&
      needsParityBlankPage(surfaces.length + 1, reqParity)
    ) {
      const blankIdx = surfaces.length;
      const blankEl = createPageShell(sec, blankIdx, true);
      wrapper.appendChild(blankEl);
      surfaces.push({
        index: blankIdx,
        element: blankEl,
        widthPx: sec.pageSize.widthPx,
        heightPx: sec.pageSize.heightPx,
        paths: [],
      });
    }

    const contentMaxHeight = Math.max(
      120,
      sec.pageSize.heightPx - sec.margins.topPx - sec.margins.bottomPx,
    );

    const openNewPage = (isContinuation = false): {
      pageEl: HTMLElement;
      bodyEl: HTMLElement;
      paths: string[];
      descriptors: PaginationBlockDescriptor[];
      elements: HTMLElement[];
    } => {
      const pageEl = createPageShell(sec, surfaces.length);
      const bodyEl = document.createElement('div');
      bodyEl.className = 'ooxml-docx-page-body';
      if (isContinuation) {
        bodyEl.dataset.pageStart = 'true';
      }
      if (sec.cols && sec.cols.num > 1) {
        const hasWideTable = slice.blocks.some((b) => b.kind === 'table');
        if (!hasWideTable) {
          bodyEl.style.columnCount = String(sec.cols.num);
          bodyEl.style.columnGap = `${sec.cols.spacePx}px`;
          bodyEl.style.columnFill = 'auto';
        }
      }
      pageEl.appendChild(bodyEl);
      wrapper.appendChild(pageEl);
      const state = {
        pageEl,
        bodyEl,
        paths: [] as string[],
        descriptors: [] as PaginationBlockDescriptor[],
        elements: [] as HTMLElement[],
      };
      return state;
    };

    const finalizePage = (
      state: ReturnType<typeof openNewPage>,
      pageBlocks: DocxBlock[],
    ): void => {
      if (options.renderFootnotes !== false && doc.footnotes.size > 0) {
        const fnIds = collectFootnoteIds(pageBlocks);
        if (fnIds.length > 0) {
          const fnArea = document.createElement('aside');
          fnArea.className = 'ooxml-docx-footnotes';
          fnArea.style.marginTop = '24px';
          fnArea.style.paddingTop = '8px';
          fnArea.style.borderTop = '1px solid #94a3b8';
          fnArea.style.fontSize = '0.85em';
          for (const id of fnIds) {
            const fn = doc.footnotes.get(id);
            if (!fn) continue;
            const itemEl = document.createElement('div');
            itemEl.dataset.footnoteId = id;
            for (const blk of fn.blocks) {
              if (blk.kind === 'paragraph') {
                itemEl.appendChild(renderParagraph(blk, mediaCache, asyncTasks, options, sec));
              }
            }
            fnArea.appendChild(itemEl);
          }
          state.bodyEl.appendChild(fnArea);
        }
      }
      const pageNum = surfaces.length + 1;
      attachHeaderFooter(state.pageEl, sec, pageNum);
      surfaces.push({
        index: surfaces.length,
        element: state.pageEl,
        widthPx: sec.pageSize.widthPx,
        heightPx: sec.pageSize.heightPx,
        paths: state.paths,
      });
    };

    let current = openNewPage(!slice.isSectionStart);
    let currentBlocks: DocxBlock[] = [];
    let canMeasure = false;

    const applyContextualSpacing = (el: HTMLElement, blk: DocxBlock): void => {
      if (blk.kind !== 'paragraph' || !blk.pPr.contextualSpacing || !blk.styleId) return;
      const prevIdx = currentBlocks.length - 1;
      const prevBlk = currentBlocks[prevIdx];
      const prevEl = current.elements[prevIdx];
      if (prevBlk?.kind === 'paragraph' && prevEl && prevBlk.styleId === blk.styleId) {
        prevEl.style.marginBottom = '0';
        el.style.paddingTop = '0';
      }
    };

    const pushRendered = (
      blk: DocxBlock,
      el: HTMLElement,
      desc: PaginationBlockDescriptor,
    ): void => {
      applyContextualSpacing(el, blk);
      current.bodyEl.appendChild(el);
      current.elements.push(el);
      current.descriptors.push(desc);
      current.paths.push(blk.path);
      currentBlocks.push(blk);
    };

    for (const blk of slice.blocks) {
      if (blk.kind !== 'paragraph' && blk.kind !== 'table') continue;

      const el =
        blk.kind === 'paragraph'
          ? renderParagraph(blk, mediaCache, asyncTasks, options, sec)
          : renderTable(blk, mediaCache, asyncTasks, options);
      const desc: PaginationBlockDescriptor = {
        isTable: blk.kind === 'table',
        keepWithNext: blk.kind === 'paragraph' ? blk.pPr.keepWithNext : false,
        pageBreakBefore: blk.kind === 'paragraph' ? blk.pPr.pageBreakBefore : false,
      };

      const prevIdx = currentBlocks.length - 1;
      const prevBlk = currentBlocks[prevIdx];
      const prevEl = current.elements[prevIdx];
      const savedPrevMarginBottom = prevEl?.style.marginBottom ?? '';
      const savedElPaddingTop = el.style.paddingTop;
      const appliedContextual =
        blk.kind === 'paragraph' &&
        Boolean(blk.pPr.contextualSpacing && blk.styleId) &&
        prevBlk?.kind === 'paragraph' &&
        Boolean(prevEl && prevBlk.styleId === blk.styleId);
      if (appliedContextual && prevEl) {
        prevEl.style.marginBottom = '0';
        el.style.paddingTop = '0';
      }

      current.bodyEl.appendChild(el);
      const height = measureBodyHeight(current.bodyEl);
      if (height > 0) canMeasure = true;

      if (canMeasure && current.elements.length > 0 && height > contentMaxHeight + 0.5) {
        if (appliedContextual && prevEl) {
          prevEl.style.marginBottom = savedPrevMarginBottom;
          el.style.paddingTop = savedElPaddingTop;
        }
        // Word never spawns a blank overflow page just to carry an empty/whitespace-only
        // spacer paragraph that follows real content.
        const isWhitespaceOnly =
          blk.kind === 'paragraph' &&
          !blk.listMarker &&
          blk.inlines.every((it) => it.kind === 'text' && it.text.trim().length === 0);
        if (isWhitespaceOnly) {
          current.bodyEl.removeChild(el);
          continue;
        }
        const decision = decideBreakAction({
          overflow: 'full',
          block: desc,
          isFirstPageElement: false,
        });

        // Split oversized tables row-by-row when possible, repeating leading <w:tblHeader> rows.
        if (blk.kind === 'table' && blk.rows.length > 1) {
          const headerCount = repeatingTableHeaderCount(blk.rows);
          current.bodyEl.removeChild(el);
          const allTrs = Array.from(el.querySelectorAll(':scope > tbody > tr'));
          const headerTrs = allTrs.slice(0, headerCount);
          const dataTrs = allTrs.slice(headerCount);

          let splitIdx = 0;
          const partialTbl = el.cloneNode(false) as HTMLTableElement;
          const colgroup = el.querySelector(':scope > colgroup');
          if (colgroup) partialTbl.appendChild(colgroup.cloneNode(true));
          const partialBody = document.createElement('tbody');
          for (const hTr of headerTrs) partialBody.appendChild(hTr.cloneNode(true));
          partialTbl.appendChild(partialBody);
          current.bodyEl.appendChild(partialTbl);

          for (let r = 0; r < dataTrs.length; r++) {
            partialBody.appendChild(dataTrs[r].cloneNode(true));
            if (measureBodyHeight(current.bodyEl) > contentMaxHeight + 0.5) {
              partialBody.removeChild(partialBody.lastChild!);
              break;
            }
            splitIdx = r + 1;
          }

          if (splitIdx > 0 && splitIdx < dataTrs.length) {
            current.elements.push(partialTbl);
            current.descriptors.push({ ...desc, tableHasBreak: true, tableHasSplitPrefix: true });
            current.paths.push(blk.path);
            currentBlocks.push(blk);

            finalizePage(current, currentBlocks);
            current = openNewPage(true);
            currentBlocks = [];

            const contTbl = el.cloneNode(false) as HTMLTableElement;
            if (colgroup) contTbl.appendChild(colgroup.cloneNode(true));
            const contBody = document.createElement('tbody');
            for (const hTr of headerTrs) contBody.appendChild(hTr.cloneNode(true));
            for (let r = splitIdx; r < dataTrs.length; r++) {
              contBody.appendChild(dataTrs[r].cloneNode(true));
            }
            contTbl.appendChild(contBody);
            pushRendered(blk, contTbl, desc);
            continue;
          }
          current.bodyEl.removeChild(partialTbl);
          current.bodyEl.appendChild(el);
        }

        if (decision.action === 'break') {
          current.bodyEl.removeChild(el);
          // Pull consecutive preceding keepWithNext paragraphs (headings) onto the next page.
          const runStart = keepWithNextRunStart(current.descriptors, current.descriptors.length);
          const carryElements = runStart > 0 ? current.elements.splice(runStart) : [];
          const carryDescs = runStart > 0 ? current.descriptors.splice(runStart) : [];
          const carryPaths = runStart > 0 ? current.paths.splice(runStart) : [];
          const carryBlocks = runStart > 0 ? currentBlocks.splice(runStart) : [];
          for (const carried of carryElements) carried.remove();

          finalizePage(current, currentBlocks);
          current = openNewPage(true);
          currentBlocks = [];

          carryElements.forEach((cEl, i) => {
            applyContextualSpacing(cEl, carryBlocks[i]);
            current.bodyEl.appendChild(cEl);
            current.elements.push(cEl);
            current.descriptors.push(carryDescs[i]);
            current.paths.push(carryPaths[i]);
            currentBlocks.push(carryBlocks[i]);
          });
          pushRendered(blk, el, desc);
          continue;
        }
      }

      current.elements.push(el);
      current.descriptors.push(desc);
      current.paths.push(blk.path);
      currentBlocks.push(blk);
    }

    if (current.elements.length > 0 || surfaces.length === 0) {
      finalizePage(current, currentBlocks);
    } else {
      current.pageEl.remove();
    }
  }

  await Promise.allSettled(asyncTasks);

  // Backfill NUMPAGES fields now that total page count is known.
  const totalPages = String(surfaces.length);
  wrapper.querySelectorAll<HTMLElement>('.ooxml-docx-field[data-field="NUMPAGES"]').forEach((el) => {
    el.textContent = totalPages;
  });

  const sourceMap = new DomSourceMap(wrapper);
  const overlay = new DomOverlayLayer(wrapper, surfaces);

  return {
    format: 'docx',
    document: doc,
    surfaces,
    sourceMap,
    overlay,
    searchText(query: string | RegExp, searchOptions?: TextSearchOptions) {
      return searchTextEntries(textEntries, query, searchOptions);
    },
    dispose() {
      overlay.dispose();
      mediaCache.dispose();
    },
  };
}

export async function renderDocxDocument(
  doc: DocxDocument,
  container: HTMLElement,
  options: DocxRenderOptions = {},
): Promise<DocxRenderResult> {
  const hints = countPageBreakHints(doc.blocks);
  const natural = await renderDocxDocumentInternal(doc, container, options, false);
  if (hints === 0 || natural.surfaces.length === hints + 1) return natural;
  natural.dispose();
  return renderDocxDocumentInternal(doc, container, options, true);
}

export async function renderDocx(
  input: ArrayBuffer | Uint8Array | Blob,
  container: HTMLElement,
  options: DocxParseOptions & DocxRenderOptions = {},
): Promise<DocxRenderResult> {
  const doc = await parseDocx(input, options);
  return renderDocxDocument(doc, container, options);
}
